"""Audit slide dependencies, or transplant same-lineage content without reviving an old opening."""

import argparse
import hashlib
import json
import posixpath
from copy import copy, deepcopy
from pathlib import Path
from urllib.parse import unquote
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree as E

R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def xml(z, n):
    return E.fromstring(z.read(n))


def serial(el):
    return E.tostring(el, encoding="UTF-8", xml_declaration=True, standalone=True)


def canon(el):
    return b"" if el is None else E.tostring(el, method="c14n")


def relfile(n):
    folder, file = posixpath.split(n)
    return posixpath.join(folder, "_rels", file + ".rels")


def resolve(n, target):
    target = unquote(target.split("#")[0])
    return (
        target[1:]
        if target.startswith("/")
        else posixpath.normpath(posixpath.join(posixpath.dirname(n), target))
    )


def slide_parts(z):
    part = "ppt/presentation.xml"
    root = xml(z, part)
    r = {p.get("Id"): p for p in xml(z, relfile(part))}
    return [
        resolve(part, r[i.get("{" + R + "}id")].get("Target"))
        for i in root.find("{*}sldIdLst")
    ]


def closure(z, first):
    visited = set()
    todo = [first]
    names = set(z.namelist())
    while todo:
        n = todo.pop()
        if n in visited:
            continue
        visited.add(n)
        rr = relfile(n)
        if rr not in names:
            continue
        visited.add(rr)
        for edge in xml(z, rr):
            if edge.get("TargetMode") == "External":
                continue
            other = resolve(n, edge.get("Target"))
            # Other slide content reached through hyperlinks or notes backlinks has its own audit.
            if edge.get("Type").endswith("/slide") and other != first:
                continue
            todo.append(other)
    return visited


def digest(z, part):
    h = hashlib.sha256()
    for n in sorted(closure(z, part)):
        h.update(n.encode() + b"\0" + hashlib.sha256(z.read(n)).digest())
    return h.hexdigest()


def info(z, n):
    x = xml(z, n)
    texts = [t.text or "" for t in x.findall(".//{*}t")]
    props = x.findall(".//{*}cNvPr")
    return {
        "part": n,
        "dependency_sha256": digest(z, n),
        "text_runs": len(texts),
        "shape_names": [p.get("name") for p in props],
        "text": texts,
    }


def audit(base, candidate, allowed):
    with ZipFile(base) as a, ZipFile(candidate) as b:
        la, lb = slide_parts(a), slide_parts(b)
        if len(la) != len(lb):
            raise ValueError("Slide count changed")
        if any(i < 1 or i > len(la) for i in allowed):
            raise ValueError("Allowed page outside deck")
        if canon(xml(a, "ppt/presentation.xml").find("{*}sldSz")) != canon(
            xml(b, "ppt/presentation.xml").find("{*}sldSz")
        ):
            raise ValueError("Slide size changed")
        diff = [
            i for i, (x, y) in enumerate(zip(la, lb), 1) if digest(a, x) != digest(b, y)
        ]
        if set(diff) - allowed:
            raise ValueError(f"Protected pages changed: {sorted(set(diff) - allowed)}")
        print(
            json.dumps(
                {
                    "changed_pages": diff,
                    "verified_protected_pages": len(la) - len(allowed),
                }
            )
        )


def graft(base, donor, page, start, out):
    if not out.parent.is_dir():
        raise ValueError("Create the output directory first")
    with ZipFile(base) as b, ZipFile(donor) as d:
        bp, dp = slide_parts(b), slide_parts(d)
        if not 1 <= page <= min(len(bp), len(dp)):
            raise ValueError("Page outside deck")
        n = bp[page - 1]
        m = dp[page - 1]
        if n != m:
            raise ValueError("Different slide lineage")
        if canon(xml(b, "ppt/presentation.xml").find("{*}sldSz")) != canon(
            xml(d, "ppt/presentation.xml").find("{*}sldSz")
        ):
            raise ValueError("Incompatible canvases")
        x, y = xml(b, n), xml(d, m)
        bt = x.find(".//{*}spTree")
        dt = y.find(".//{*}spTree")
        shapes = lambda tree: [
            s
            for s in tree
            if s.tag.split("}")[-1] in ["sp", "pic", "grpSp", "cxnSp", "graphicFrame"]
        ]
        l, r = shapes(bt), shapes(dt)
        key = lambda s: (
            s.find(".//{*}cNvPr").get("id"),
            s.find(".//{*}cNvPr").get("name"),
        )
        if list(map(key, l)) != list(map(key, r)):
            raise ValueError("Shape names or IDs differ; use native import and inspect")
        hits = [i for i, s in enumerate(l) if key(s)[1] == start]
        if len(hits) != 1:
            raise ValueError("Specify one unique first body shape, see inspect")
        if canon(x.find("{*}timing")) != canon(y.find("{*}timing")):
            raise ValueError("Timelines differ; resolve motion ownership first")
        br, dr = xml(b, relfile(n)), xml(d, relfile(m))
        donor_rels = {s.get("Id"): s for s in dr}
        for typ in ["slideLayout"]:
            target = lambda rels, part: resolve(
                part,
                next(k for k in rels if k.get("Type").endswith("/" + typ)).get(
                    "Target"
                ),
            )
            if digest(b, target(br, n)) != digest(d, target(dr, m)):
                raise ValueError("Layout/master resources differ")
        assets = {}
        table = {}
        existing = {s.get("Id") for s in br}
        for old, new in zip(l[hits[0] :], r[hits[0] :]):
            body = deepcopy(new)
            for elem in body.iter():
                for attr, rid in list(elem.attrib.items()):
                    if not attr.startswith("{" + R + "}"):
                        continue
                    edge = donor_rels[rid]
                    if (
                        not edge.get("Type").endswith("/image")
                        or edge.get("TargetMode") == "External"
                    ):
                        raise ValueError(
                            "Non-local picture reference; use native import"
                        )
                    if rid not in table:
                        source = resolve(m, edge.get("Target"))
                        data = d.read(source)
                        content = xml(d, "[Content_Types].xml")
                        base_types = xml(b, "[Content_Types].xml")
                        ext = Path(source).suffix.lower()

                        def mime(ct):
                            return next(
                                (
                                    e.get("ContentType")
                                    for e in ct
                                    if e.get("Extension", "").lower() == ext[1:]
                                ),
                                None,
                            )

                        if not mime(content) or mime(content) != mime(base_types):
                            raise ValueError("Picture content type needs registration")
                        filename = (
                            "cinema-" + hashlib.sha256(data).hexdigest()[:24] + ext
                        )
                        path = "ppt/media/" + filename
                        if path in b.namelist():
                            if b.read(path) != data:
                                raise ValueError("Media collision")
                        else:
                            assets[path] = data
                        j = len(table) + 1
                        while "rIdCinema" + str(j) in existing:
                            j += 1
                        new_id = "rIdCinema" + str(j)
                        existing.add(new_id)
                        table[rid] = new_id
                        cloned = deepcopy(edge)
                        cloned.set("Id", new_id)
                        cloned.set("Target", "../media/" + filename)
                        br.append(cloned)
                    elem.set(attr, table[rid])
            bt.replace(old, body)
        changes = {n: serial(x), relfile(n): serial(br)}
        with ZipFile(out, "x", ZIP_DEFLATED) as dest:
            for f in b.infolist():
                dest.writestr(copy(f), changes.get(f.filename, b.read(f.filename)))
            for k, v in assets.items():
                dest.writestr(k, v)
    audit(base, out, {page})


if __name__ == "__main__":
    p = argparse.ArgumentParser(description=__doc__)
    sub = p.add_subparsers(dest="cmd", required=True)
    i = sub.add_parser("inspect")
    i.add_argument("deck", type=Path)
    i.add_argument("--page", type=int, required=True)
    a = sub.add_parser("audit")
    a.add_argument("base", type=Path)
    a.add_argument("candidate", type=Path)
    a.add_argument("--allow", type=int, nargs="*", default=[])
    g = sub.add_parser("graft")
    for key in ["base", "donor", "out"]:
        g.add_argument(key, type=Path)
    g.add_argument("--page", type=int, required=True)
    g.add_argument("--start", required=True)
    args = p.parse_args()
    if args.cmd == "graft":
        graft(args.base, args.donor, args.page, args.start, args.out)
    elif args.cmd == "audit":
        audit(args.base, args.candidate, set(args.allow))
    else:
        with ZipFile(args.deck) as z:
            parts = slide_parts(z)
            if not 1 <= args.page <= len(parts):
                p.error("Page outside deck")
            print(
                json.dumps(info(z, parts[args.page - 1]), ensure_ascii=False, indent=2)
            )

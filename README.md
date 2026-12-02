# 山河入画 · 历史纪录片演示设计

把历史材料讲清楚，也把画面做好看。这是一份中文 Agent Skill，适合可编辑的历史、人文与课堂 PowerPoint。它从《隆中对》九页的制作与返工中提炼出方法，并附上用原创山景重新制作的五页放映样张。

**先看最终版如何做出历史厚重感。** [《隆中对》最终版复盘](references/final-deck.md) 拆解九页画面和三段真实转场。做同类课件时，先看鎏金主视觉、可投影的证据页和一次完整章节入场。

**先试动效。** 在本机下载并打开 [交互视觉手册](examples/视觉手册.html)，切换三段 PowerPoint 实际放映视频。再打开 [五页可编辑样张](examples/山河入画.pptx)，从头放映或在“动画窗格”查看对象。HTML 自带插画与视频，离线可看。

## 让 agent 使用

1. 把整个 `cinematic-history-slides` 文件夹复制到朋友项目的 `.agents/skills/`。解压后确认 `SKILL.md` 就在这个文件夹里。
2. 在支持项目 Skill 的 Codex 中打开这个项目。已有会话里若还看不到技能，新开一个会话。其他支持 Agent Skills 的工具可按各自的技能目录安装。
3. 把底稿、素材、参考片段和需保留的页面告诉 agent。下列两种任务可直接调用。

> 用 $cinematic-history-slides 做一份关于大运河的六页课堂汇报。先从我的材料里找出每页要回答的问题，试排史料最多的一页，让我看看地图、引文和结论从哪里读起。

> 用 $cinematic-history-slides 改这份 PPT 的最后一页。参考视频最后两秒做山水字窗。保留此前页面，用实际放映检查合拢时山脊的位置和最后几帧的速度。

## 从代码开始

推荐 Python 3.11 或更高版本，依赖见 [requirements.txt](requirements.txt)。先准备一个有使用权的字体文件；正文用实际将上台的字体。下面从本文件所在目录运行。单纯放映样张无需安装 Python。

```bash
python -m pip install -r requirements.txt
python scripts/studio.py 我的动效样张.pptx --font "/path/to/bold-font.ttf" --number 8 --axis horizontal
python scripts/compose.py examples/brief.json 我的信息页.pptx --measure-font "/path/to/body-font.ttf" --palette-file assets/palettes/gilded.json
```

用自己的字体路径替换示例路径。也可以用 `--image` 替换山景、用 `--sun X Y` 设太阳的位置。FFmpeg 用于抽参考帧；Windows 桌面 PowerPoint 用于原生导出验证。更多参数、版式字段和同源换页方法见 [代码用法](references/tools.md)。

## 按需要阅读

| 要解决的问题 | 去哪里看 |
|---|---|
| 鎏金照在哪里，数字片头怎么接到正文？ | [最终版复盘](references/final-deck.md) |
| agent 该先做什么，用户只改一处时从哪步开始？ | [工作流程](SKILL.md) |
| 为什么三顾茅庐会像海报？为什么第五页换对了，末页却退回旧版？ | [九页制作复盘](references/casebook.md) |
| 怎样排地图、处理引文与地名？ | [地图与文字](references/evidence.md) |
| 怎样读分合方向、光束和镂空片尾的节奏？ | [动效手册](references/motion.md) |
| 如何验证一份交给同学的成品？ | [审美与放映验收](references/verification.md) |
| 哪些文件适合随项目分发？ | [素材与许可说明](NOTICE.md) |

首次练习可只做山景片尾。把结束词换成自己的主题，保留背景坐标，然后观察同一处山脊怎样穿过不同字窗。做第二版时只改合拢时长，比较自己更愿意停在哪一帧。

## 许可证

原创代码、文档和示范素材按 [MIT 许可证](LICENSE) 提供。第三方字形的许可见 [素材与分发说明](NOTICE.md)。

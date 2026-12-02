# 代码用法

所有命令从解压后的 skill 根目录运行。优先看 examples/山河入画.pptx 和离线手册，直接观看不需要 Python。创建新文件前先准备输出目录。图像工具读入本地资产，不需要账户或 API 密钥。

## 1　观察参考视频

```shell
python scripts/filmstrip.py reference.mp4 contact.jpg --start 5 --end 8 --count 12
```

FFmpeg 可放在 PATH 或用 --ffmpeg 指定可执行文件。结束采样时刻须在视频内部。先定位实际转场，再加密采样；截全片平均十二帧容易错过最后半秒。

## 2　从素材和内容起稿

同类历史新稿先按 [最终版复盘](final-deck.md) 配局部暖光、古铜暗部和宣纸正文。studio 是动效零件的运行例，compose 是内容版式的起点。要接入已有片头时保留其图像、顺序和触发。新片头可用 motion 的 split_number 和 animate 组件在版面上实现。

```shell
python -m pip install -r requirements.txt
python scripts/studio.py motion-study.pptx --font "/path/to/your-bold-font.ttf"
python scripts/compose.py examples/brief.json content-study.pptx --measure-font "/path/to/body-font.ttf" --palette-file assets/palettes/gilded.json
```

studio 生成五页原生动效样张。--image 可传入自己的场景；--sun 0.72 0.25 用于裁切后的光源。--axis vertical 表示竖向切分，左右进入；horizontal 表示横切，上下进入。--number 和 --word 替换展章数字及字窗词。常规文字使用 --title 和 --body 指定**字体族名**；--font 指定数字和字窗用的**单字体 TTF/OTF 文件**。只对局部矢量字形转曲。字窗工具按单个字形排列，适合数字、拉丁大写或独立汉字；复杂连写文字需要排版引擎。

compose 读取 UTF-8 JSON。共享项为 fonts、palette 和 pages；图像路径相对于 JSON 所在目录。每页有 layout、title、可选 lead、ending、body_pt、items。每项使用 title 和 text。可复制 examples/brief.json 并替换文字；初始化版式后，agent 应按真实字量重新分配版心，复核所有点击次序。文字超出时程序会指出页码与对象。实际字体若不同，最终仍须放映核验。可选的 [暖褐宣纸色卡](../assets/palettes/gilded.json) 覆盖原有正文配色字段。它改变纸色、地图底、正文和强调色。图像里的鎏金光、古铜明暗与地图图例需随实际素材调整。

新页面默认连续自动入场。需要停下来讲解时，在单页 JSON 增加 clicks 数组。例如人物页用 [390, 750, 1110] 将三阶段分成三次单击，组内标题与说明仍相继出现。数值对应 compose.py 为该版式设定的初始毫秒时间；调整构图与节奏后同步更新。已有 PPT 中保留原来的点击分组。

| layout | 适用页面 | 另外提供 |
|---|---|---|
| portrait | 人物会面、三阶段叙事 | image，3 条 items |
| judgment | 一张地图解释三个判断 | map，3 条 items |
| blueprint | 横向总图和四个行动模块 | map，4 条 items；条文过长时重新分配地图高度 |
| frieze | 四幕横向长卷 | 4 条 items，每条有自己的 image 和纪年标题 |
| spine | 四段纵轴事件与意义 | 同上，把每个事件和意义写进对应条目 |
| turning | 中央历史转折与周围分析 | image，3 条 items，第三条在图下 |
| reflection | 意象场景与四条启示 | image，4 条 items，慎用很长的四角正文 |

map 必须声明 projection 为 EPSG:3857、bounds 为 [西, 南, 东, 北] 经纬度，以及 places。位置项给 name、lon、lat，offset 可调标签偏移（pt）。可选 image 为裁好边界的真实底图；没有底图时生成明确的地点定位练习。routes 为坐标折线数组，每项包含 coordinates 和可选 color；路线可用 arrow: true 添加终点箭头、dashed: true 添加虚线、width 设置点宽；图例须与线义对应。所有字段的例子见 brief.json 和 atlas.py。

## 3　对原图轻量调色

```shell
python scripts/grade.py scene.jpg warm.png --look bronze --strength .5 --protect .32 .36 .14 .13
```

可选 paper、bronze、mineral、cinnabar。--protect 可重复，用原图比例指定受保护区域的中心与半径，适合肤色、关键道具。工具只调整图片；切换深浅主题时还要同步检查 PPT 的正文、地名、阴影、边线、重点色、片头底图与图例。

## 4　锁版与合成

```shell
python scripts/deck_guard.py inspect master.pptx --page 5
python scripts/deck_guard.py graft master.pptx donor.pptx final.pptx --page 5 --start "落版·宣纸"
python scripts/deck_guard.py audit master.pptx final.pptx --allow 5
```

--start 是检查结果中**唯一的第一个正文对象名**。其之前的对象、页底、备注、转场、时间轴归底稿；从它开始的顶层对象归供稿。脚本只处理同源、同尺寸、同对象 ID／名称、同时间轴与兼容版式的文件。新图片独立嵌入；只支持供稿正文引用本地图片。不同母版、图表、媒体或动画已经重编时，改用 PowerPoint 原生移植或专门的关系迁移，再核对图像和动画。先说明是哪种不兼容，不要编造“全部必须重做”的限制。

## 5　渲染并检查

```powershell
./scripts/render.ps1 ./motion-study.pptx ./proof -VideoPage 5 -Hold 7
```

脚本依赖 Windows 桌面版 PowerPoint，输出目录须为空；导出整组 PNG 和可选单页 1080p/60 fps 视频。剪成短预览取合拢前后，点击讲解页另用实际点击验证。其他平台可以生成 PPTX 并用当地 PowerPoint 手动放映；静态渲染不能代替动效测试。

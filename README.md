# 图片转可编辑 PPT

把截图中的标题、流程箭头、表格和图表还原为可以在 PowerPoint 里分别修改的对象。这个 Codex Skill 适合拿到一张汇报截图后，需要改数字、调整流程，或换成团队的演示模板时使用。

[下载两页可编辑示例](examples/demo.pptx?raw=true) · [查看布局 JSON](examples/spec.json) · [查看核对清单](examples/content.json) · [Skill 入口](SKILL.md)

| 原生图表与表格 | 可单独移动的流程节点与箭头 |
| --- | --- |
| [![分拣用时对比](examples/slide-01.png)](examples/slide-01.png) | [![三步分拣流程](examples/slide-02.png)](examples/slide-02.png) |

预览由桌面版 PowerPoint 渲染，数据为虚构示例。打开示例，可在第一页右击柱状图选择「编辑数据」，也可以在第二页直接修改流程文字。两页共含 22 个文本框、9 个其他图形、1 张表格、1 个图表，内容层没有位图。

## 在 Codex 中使用

需要 Node.js 18+、npm、Python 3.10+ 和能查看图片的 Codex。PowerPoint 自动渲染和套用母版需要 Windows、PowerShell 和桌面版 Microsoft PowerPoint。基础生成与结构检查只用 Node.js 依赖和 Python 标准库。

在希望使用这个 Skill 的项目根目录运行下列命令。Windows PowerShell 若无法执行 `npm`，可使用 `npm.cmd`。

```sh
git clone https://github.com/3152830571-pixel/image-to-editable-ppt.git .agents/skills/image-to-editable-ppt
cd .agents/skills/image-to-editable-ppt
npm ci --ignore-scripts --no-audit --no-fund
```

重新打开项目，在新对话中附上图片。下面两种请求都可以直接使用。

> 用 $image-to-editable-ppt 按顺序复刻这两张截图，一图一页。文字、表格和流程箭头需要可编辑。请逐页渲染并核对，标出看不清的数字。

> 用 $image-to-editable-ppt 保留截图中的文字和数据，采用我提供的参考 PPT 第 2 页的母版和标题样式，输出到新的版本目录。

## 复现演示

在仓库根目录运行。无需提供个人图片或 API 密钥。

```sh
python scripts/run_pipeline.py --spec examples/spec.json --content examples/content.json --out outputs/demo-v1 --no-render
```

在已安装 PowerPoint 的 Windows 环境下，可用以下命令同时生成预览并检查文本边界。

```powershell
python scripts/run_pipeline.py --spec examples/spec.json --content examples/content.json --out outputs/demo-v2
```

每次指定新的输出目录。`editable.pptx` 是可编辑结果，`source/` 保存源文件快照，`checks.json` 记录对象数量和核对结果。完整渲染会另外生成 `preview/` 下的逐页 PNG 与报告。

## 从图片到幻灯片

1. **读图**　`prepare.mjs` 按输入顺序记录像素尺寸和 SHA-256。Codex 查看图片，独立填写文字和表格清单，再规划布局。命令行脚本本身不做 OCR。
2. **重建**　PptxGenJS 按英寸坐标生成原生对象。照片、标志等局部素材按比例放置。数据无法核实时保留局部图像或标记待确认。
3. **迁移**　可指定 `--reference template.pptx --reference-slide 2`。脚本用选定页的版式创建新页并保留母版，原文件只读。页内标识需另行处理，当前每次使用一个版式。
4. **核对**　Python 读取 PPTX 内的 OOXML，按放映顺序核对文本框、单元格、对象数量和边界。渲染时还会核对预览哈希和文字溢出。图表数值、遮挡、字体替换和视觉相似度需对照原图复核。

参见 [数据格式与母版流程](references/spec.md)。开发测试可在安装依赖后运行 `python -m unittest discover -s tests -v`。

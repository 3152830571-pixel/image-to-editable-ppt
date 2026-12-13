# 转录与布局格式

文件使用 UTF-8 JSON。最小示例如下。完整示例见 [内容清单](../examples/content.json) 和 [布局与样式](../examples/spec.json)。

## 内容清单

```json
{
  "pages": [
    {
      "expectedText": ["实验分组", "样本量为 24"],
      "tables": [],
      "counts": {"text": 2, "shape": 1}
    }
  ]
}
```

每个独立文本框对应一个字符串，同一文字出现两次就写两次。核对忽略空白与文本框顺序，页序、标点和重复次数仍须一致。`tables` 按对象顺序列出二维单元格矩阵，如 `[[["组别","数量"],["A","24"]]]`。单元格和图表内部标签不再放进 `expectedText`。可选的 `counts` 记录预期对象数量。图表坐标和数据需另对照原图。

## 布局

```json
{
  "width": 13.333333,
  "height": 7.5,
  "font": "Microsoft YaHei",
  "styles": {"heading": {"fontSize": 30, "bold": true, "color": "143449"}},
  "slides": [{
    "background": "FFFFFF",
    "objects": [
      {"type":"shape", "geometry":"line", "name":"分隔线",
       "options":{"x":0.7,"y":1.6,"w":11.9,"h":0,"line":{"color":"008676","width":2}}},
      {"type":"text", "text":"实验分组", "style":"heading",
       "options":{"x":0.7,"y":0.5,"w":11.9,"h":0.8}},
      {"type":"text", "text":"样本量为 24",
       "options":{"x":0.7,"y":2,"w":11.9,"h":0.6,"fontSize":20}}
    ]
  }]
}
```

`x,y` 为左上角，`w,h` 为宽高，单位英寸。字号与线宽用磅，颜色用六位 RGB。以 1920×1080 对应 13⅓×7.5 英寸为例，像素坐标除以 144 即可。若原图与页面比例不同，用两轴缩放系数的较小值并补留白，避免拉伸。共享样式与 `options` 浅合并，局部值优先。

| 对象 | 填写方法 |
| --- | --- |
| `text` | 用 `text` 保存文字或 PptxGenJS 富文本数组。`options` 可设 `fontFace`、`align`、`bold`、`color` 等。 |
| `shape` | `geometry` 可取 `rect`、`ellipse`、`line` 等。箭头在 `options.line` 中设 `endArrowType` 为 `triangle`。 |
| `table` | `rows` 为矩形数组。普通单元格写字符串，带样式的写 `{"text":"A","options":{"bold":true}}`。`colW` 按列，`rowH` 按行或用单个数。避免合并单元格，禁用自动分页。 |
| `chart` | 写 `chartType`、`dataReliable: true` 与 `data`，如 `[{"name":"件数","labels":["甲","乙"],"values":[12,7]}]`。只填有依据的数值。 |
| `image` | `path` 指向布局文件目录内的局部 PNG/JPEG，按比例居中放入矩形。不要嵌入整张内容图。 |

## 参考母版

先检查可信的参考 PPTX。使用与本机策略兼容的 PowerShell。参考文件只读打开，选择新预览目录。

```powershell
python scripts/inspect_pptx.py reference.pptx --out task/reference.json
pwsh -NoProfile -File scripts/render_powerpoint.ps1 -Pptx reference.pptx -OutDir task/reference-preview -Slides 2
```

按 `slideSizeInches.cx`、`cy` 设定页面。按放映顺序查 `slides`，沿 `slideLayout` 和 `slideMaster` 查看 `layers`。核对预览中的主题色、背景图片和标志。被选版式的页内对象、页内背景覆盖和讲稿不会自动成为新页面内容。必要的页内标志需单独准备素材。组合过程会使用系统剪贴板。

```sh
python scripts/run_pipeline.py --spec task/source/spec.json --content task/source/content.json --out task/v1 --reference reference.pptx --reference-slide 2
```

默认所有输出页共享一个版式。若需要多种版式，可分组构建并分别确认，或手工在布局中重建。参考模板可能携带文档属性和其他母版，外发前检查。重放时使用 `v1/source` 中的文件和原参考 PPTX，换用新目录。

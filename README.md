# PPT 骨架提取 · ppt-skeleton

从已有的 PowerPoint 中提取可编辑版式，再用新的文案复用它。适合保留技术方案、流程图、对比页或汇报材料的布局。

**Extract editable PowerPoint templates and a JSON slide tree from an existing presentation.**

| 输入与输出 | 用途 |
| --- | --- |
| `example.pptx` | 输入未加密的原始演示文稿 |
| `example_骨架.pptx` | 保留原页尺寸、分组、连线和表格，用简短标签标明要填写的内容 |
| `example_结构树.json` | 记录对象层级、位置、代表性样式、可替换字段及连接关系 |

## 作为 Skill 使用

将本仓库放入支持 `SKILL.md` 的工具所使用的技能目录，保留文件夹名 `ppt-skeleton`。向工具提供 PPTX 后，可以这样提问。

> 使用 $ppt-skeleton 提取这份 PPT 的版式骨架和结构树。保留固定栏目与图标，把正文和内容图片换成占位符。

> 使用 $ppt-skeleton 和上次的结构树，将新文案填写到同一份原稿的对应位置。检查流程箭头、表格和文字溢出。

[技能说明](SKILL.md) 包含视觉检查和语义标注步骤。直接运行脚本时，角色由规则估计，也可以提供人工标注。脚本只在本地处理文件，无需模型密钥。

## 直接运行 Python

以下命令在仓库根目录执行。已在 Python 3.12 环境验证。请把 `example.pptx` 换成自己的文件，每次指定新的输出目录。

```bash
git clone https://github.com/LiMaPKU/ppt-skeleton.git
cd ppt-skeleton
python -m pip install -r requirements.txt
python scripts/skeleton.py extract example.pptx --out output
```

只需要 JSON 时加 `--tree-only`。需要逐项标注角色时，先运行检查命令。

```bash
python scripts/skeleton.py inspect example.pptx --out scan
```

根据 `scan/inventory.json` 中实际出现的对象 ID 编写 `roles.json`。例如，若首页标题的 ID 是 `p1.s2`，可以给它指定一个易读的字段名。

```json
{
  "p1.s2": {"role": "结论式标题", "label": "主标题", "slot": "p1.headline"}
}
```

```bash
python scripts/skeleton.py extract example.pptx --roles roles.json --out labeled
```

将以下新文案存为 UTF-8 编码的 `values.json`。

```json
{
  "p1.headline": "新版测试覆盖了三种典型场景"
}
```

使用原始 PPTX 和上一步生成的结构树回填。未填写的字段仍显示占位标签。

```bash
python scripts/skeleton.py extract example.pptx --roles "labeled/example_结构树.json" --values values.json --out filled
```

## 复用时要检查什么

- **连接线**。结构树的 `children` 表示包含关系，`edges` 表示连接关系。缺失的端点会标为 `inferred` 或 `unknown`，便于人工复核。详见[结构与标注约定](references/schema.md)。
- **图片和图表**。默认转换成同位置的可编辑灰框。通过 `keep` 保留指定对象，或加 `--keep-media` 保留所有媒体及原生图表。整页截图无法直接还原内部图层。
- **文字**。沿用各段首个有效文字样式，多色强调可能变化。替换长文案后请检查换行和遮挡。占位标签是普通可编辑形状中的文字。
- **数据保留**。默认清除普通讲者备注中的文字，可用 `--keep-notes` 保留。临时清单包含原文，母版、批注、背景、附件和隐藏内容也可能带有原始信息。共享前请复核文件。

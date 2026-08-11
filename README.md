# DocGen Kit

**一键生成商业提案和路演 PPT——把 3 天的文档工作压缩到 30 分钟。**

---

## 这是什么

一个 Python 工具包，封装了 python-docx 和 python-pptx 的常用操作。输入几行参数，输出排版完整的 Word 提案 + PowerPoint 路演。

不是"文档模板"，是一个**可编程的文档引擎**——你可以用代码批量生成标题、段落、表格、图表、卡片，统一字体和配色，每次输出的文档风格完全一致。

## 为什么你需要它

- **招投标** — 每个项目都要写方案，格式一样内容不同。一行命令生成一份。
- **外贸/电商** — 产品报价单、规格书、营销方案，批量生成。
- **工程/建筑** — 验收报告、施工方案，模板统一，不重不漏。
- **任何需要频繁产出文档的岗位** — 把格式交给代码，把内容留给自己。

## 30 秒看懂

```bash
git clone https://github.com/YGSW20/docgen-kit.git
cd docgen-kit
pip install python-docx python-pptx
python examples/demo.py
```

运行后打开 `examples/output/`，你会看到：

| 文件 | 内容 |
|------|------|
| `demo_proposal.docx` | 一份完整的 4 章项目提案——封面、背景分析、技术方案、实施计划、费用估算、预期收益 |
| `demo_pitch.pptx` | 一套 6 页路演 PPT——封面、问题、方案、路线图、收益、结尾 |

你可以自定义项目名和公司名：

```bash
python examples/demo.py --project "跨境物流平台" --company "速达国际"
```

## 代码长什么样

```python
from docgen_kit import DocxBuilder

doc = DocxBuilder()
doc.h1("一、项目背景")
doc.body("这里写正文...")
doc.table(
    ["序号", "模块", "说明"],
    [["1", "数据中台", "多源汇聚"], ["2", "智能审批", "AI辅助"]],
)
doc.page_break()
doc.h1("二、技术方案")
doc.save("方案书.docx")
```

不需要手调页边距、字体、表格样式——全是默认配置好的。

## 安装

```bash
pip install python-docx python-pptx
```

纯 Python，零额外依赖。

## 项目结构

```
docgen-kit/
├── docgen_kit/
│   ├── __init__.py          # 包入口
│   ├── docx_builder.py      # Word 文档构建器
│   └── pptx_builder.py      # PPT 构建器
├── examples/
│   ├── demo.py              # 一键演示脚本
│   └── output/              # 生成的示例文档
├── README.md
└── .gitignore
```

## 已经过验证的场景

这个工具包的底层代码在上海奥贡文化传媒有限公司的生产环境中使用——把方案策划的产出周期从 **2-3 天压缩到 30 分钟**，已在团队内推广。

## FAQ

**能生成中文吗？**
默认字体微软雅黑，全中文支持，表格对齐、段落间距都针对中文排版优化过。

**能改样式吗？**
所有方法都有可选参数——颜色、字号、加粗、对齐方式，传入即可覆盖默认值。

**能处理已有文档吗？**
```python
doc = DocxBuilder.from_existing("existing.docx")
doc.h1("追加新章节")
doc.save("existing.docx")
```

---

MIT License · [GitHub](https://github.com/YGSW20/docgen-kit)

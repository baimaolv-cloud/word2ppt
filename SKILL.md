---
name: word2ppt
description: "将Word文档(.docx)智能转换为多种风格、可指定页数的PPT演示文稿。触发场景：用户要求将Word转PPT、docx转pptx、将文档制作成幻灯片、生成演示文稿、'把这份报告做成PPT'等。"
---

# Word2PPT - Word 文档智能转换 PowerPoint 技能

## 概述

本技能将 `.docx` Word 文档自动转换为精美 PowerPoint 演示文稿（`.pptx`），支持**多风格模板选择**和**页数灵活控制**，适用于快速将报告、论文、方案等文档转化为演示材料。

## 触发条件

当用户提出以下意图时，立即使用此技能：
- 将/把 Word 文档转为/做成/生成 PPT/PPTX/幻灯片
- 关键词：word转ppt、docx转pptx、文档转演示文稿、生成幻灯片
- 指定风格需求：商务风、学术风、简约风、科技感、创意风等
- 指定页数需求：控制在N页以内、精简为N页、扩展为N页

---

## 工作流

### 第一步：确认输入文件与参数

从用户请求中提取以下信息：

| 参数 | 说明 | 默认值 |
|------|------|--------|
| **源文件路径** | .docx 文件的绝对路径 | *必填* |
| **目标风格** | PPT 视觉风格（见下方风格库） | `business` 商务蓝 |
| **目标页数** | 期望的幻灯片页数 | `auto` 自动根据内容计算 |
| **输出路径** | 生成的 .pptx 保存路径 | 与源文件同目录，同名.pptx |

如果用户未提供完整信息，主动询问缺失的必填项。

### 第二步：解析 Word 文档内容

使用 python-docx 库解析文档结构：

```
读取流程：
  1. 打开 docx 文件 → Document()
  2. 提取标题层级 (Heading 1/2/3)
  3. 提取正文段落内容
  4. 提取表格数据（如有）
  5. 提取图片（如有）
  6. 构建内容树状结构
```

**关键逻辑：**
- Heading 1 → 对应 PPT 章节标题页或章节分隔页
- Heading 2 → 对应具体内容页标题
- 正文段落 → 内容页主体文字
- 表格 → 转换为表格幻灯片或嵌入图表
- 图片 → 插入对应图片页

### 第三步：根据目标页数进行内容规划

根据用户指定的页数对内容进行**智能裁剪/合并/扩展**：

#### 3.1 页数 < 实际内容页数（压缩模式）
- 合并同级小节为一页
- 只保留每段的核心句（首句或含关键词的句子）
- 表格和图片优先保留，次要正文精简
- 使用要点列表替代长段落

#### 3.2 页数 > 实际内容页数（扩展模式）
- 每个 Heading 单独一页
- 长段落拆分为多页，每页一个子主题
- 增加目录页、过渡页、总结页
- 为关键数据增加可视化图表页
- 引用原文中的金句作为引言页

#### 3.3 页数 = auto（自适应）
- 按 Heading 数量 + 重要内容点数量自动计算
- 公式：`预估页数 = H1数×1 + H2数×0.8 + (重要段落数÷3) + 2(封面+结尾)`

### 第四步：应用视觉风格生成 PPT

使用 python-pptx 库按选定风格渲染每一页。

#### 🎨 风格库

| 风格ID | 名称 | 主色调 | 适用场景 |
|--------|------|--------|----------|
| `business` | 商务蓝 | #1a5276 深蓝 + #2980b9 亮蓝 | 工作汇报、项目方案 |
| `academic` | 学术风 | #2c3e50 深灰 + #27ae60 绿 | 论文答辩、学术分享 |
| `minimal` | 极简白 | #ffffff 白 + #333333 黑灰 + 一色点缀 | 创意提案、极简美学 |
| `tech` | 科技感 | #0a192f 深空蓝 + #64ffda 青绿 | 技术发布、产品路演 |
| `creative` | 创意渐变 | 多色渐变背景 + 大字排版 | 营销活动、品牌展示 |
| `warm` | 温暖橙 | #e67e22 橙 + #f39c12 金 | 教育培训、团队建设 |

#### 每页结构规范

```
┌──────────────────────────────────┐
│  [页眉区域] Logo / 页码           │
├──────────────────────────────────┤
│                                  │
│  [主标题区] - 风格化大字          │
│                                  │
│  ─────────────────────           │
│                                  │
│  [内容区域] - 根据类型:            │
│    • 要点列表 / 段落文字          │
│    • 数据表格                    │
│    • 图片展示                    │
│    • 图表(柱状图/饼图/折线图)     │
│                                  │
├──────────────────────────────────┤
│  [页脚] 版权/日期/公司名           │
└──────────────────────────────────┘
```

#### 渲染规则（通用）

1. **封面页**：文档标题 + 作者信息 + 日期 + 风格化背景
2. **目录页**：自动生成所有章节标题列表（当页数 > 5 时包含）
3. **章节页**：每个一级标题前加过渡页（仅 business/tech 风格）
4. **内容页**：
   - 标题字号 ≥ 28pt，正文字号 16-20pt
   - 每页文字不超过 6 行要点 或 50 字正文
   - 关键数字用颜色高亮
   - 保持页面留白率 > 30%
5. **结束页**：Thank You / Q&A + 联系方式占位

### 第五步：保存并验证

```python
# 保存文件
presentation.save(output_path)

# 验证：检查文件大小和页数
import os
file_size = os.path.getsize(output_path)
slide_count = len(presentation.slides)
assert slide_count <= target_pages * 1.2  # 允许 ±20% 浮动
print(f"✅ 已生成 {slide_count} 页 PPT，文件大小: {file_size/1024:.1f} KB")
```

### 第六步：向用户汇报结果

展示：
- ✅ 输出文件路径
- 📊 实际生成的页数 vs 目标页数
- 📋 内容概览（各页标题列表）
- 🎨 应用的风格
- ⚠️ 如有内容被裁剪或调整，说明原因

---

## Python 参考实现

### 核心依赖安装

```bash
pip install python-docx python-pptx Pillow
```

### 关键代码片段

#### 解析 Word 内容

```python
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

def parse_docx(file_path):
    """解析 docx 返回结构化内容"""
    doc = Document(file_path)
    content_tree = []
    
    for para in doc.paragraphs:
        style_name = para.style.name if para.style else "Normal"
        text = para.text.strip()
        if not text:
            continue
            
        node = {
            "text": text,
            "style": style_name,
            "level": 0  # 0=body, 1=H1, 2=H2, 3=H3
        }
        
        if style_name.startswith("Heading"):
            node["level"] = int(style_name[-1]) if style_name[-1].isdigit() else 1
            
        content_tree.append(node)
    
    # 处理表格
    tables_data = []
    for table in doc.tables:
        table_content = []
        for row in table.rows:
            row_data = [cell.text.strip() for cell in row.cells]
            table_content.append(row_data)
        tables_data.append(table_content)
    
    return {
        "paragraphs": content_tree,
        "tables": tables_data
    }
```

#### 创建 PPT 幻灯片

```python
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RgbColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

# 风格配色定义
STYLES = {
    "business": {
        "bg_color": RgbColor(255, 255, 255),
        "title_color": RgbColor(26, 82, 118),       # #1a5276
        "text_color": RgbColor(44, 62, 80),          # #2c3e50
        "accent_color": RgbColor(41, 128, 185),      # #2980b9
        "header_bar_color": RgbColor(26, 82, 118),
        "font_family": "Microsoft YaHei",
    },
    # ... 其他风格类似定义
}

def create_slide(prs, layout_type="content", style="business"):
    """创建指定风格的幻灯片"""
    s = STYLES[style]
    
    if layout_type == "title":
        slide_layout = prs.slide_layouts[6]  # Blank
    else:
        slide_layout = prs.slide_layouts[6]
    
    slide = prs.slides.add_slide(slide_layout)
    return slide, s

def add_title_text(slide, text, style_config, top=Inches(0.5)):
    """添加风格化的标题"""
    txBox = slide.shapes.add_textbox(
        left=Inches(0.7), top=top, width=Inches(11.5), height=Inches(1)
    )
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(32)
    p.font.bold = True
    p.font.color.rgb = style_config["title_color"]
    p.font.name = style_config.get("font_family", "Microsoft YaHei")
    return txBox

def add_body_text(slide, lines, style_config, top=Inches(1.6)):
    """添加正文内容（要点列表）"""
    txBox = slide.shapes.add_textbox(
        left=Inches(0.7), top=top, width=Inches(11.5), height=Inches(5)
    )
    tf = txBox.text_frame
    tf.word_wrap = True
    
    for i, line in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = f"• {line}"
        p.font.size = Pt(18)
        p.font.color.rgb = style_config["text_color"]
        p.space_after = Pt(12)
        p.level = 0
    return txBox
```

#### 内容页数适配算法

```python
def plan_pages(content_tree, target_pages, tables_count):
    """
    根据目标和内容规划每页分配
    返回: [{type, title, content_items}, ...]
    """
    headings = [n for n in content_tree if n["level"] >= 1]
    body_paragraphs = [n for n in content_tree if n["level"] == 0]
    
    if target_pages == "auto":
        base = len([n for n in content_tree if n["level"] == 1]) or 1
        target_pages = max(5, base * 2 + len(body_paragraphs) // 3 + 2)
    
    pages_plan = []
    pages_plan.append({"type": "cover"})  # 封面
    
    if target_pages > 5:
        pages_plan.append({"type": "toc"})  # 目录
    
    # 分配内容到各页...
    # （此处省略详细分配逻辑，核心是按 heading 分组 + 段落均分）
    
    pages_plan.append({"type": "end"})  # 结束页
    
    return adjust_to_target(pages_plan, target_pages)

def adjust_to_target(plan, target):
    """调整到接近目标页数"""
    current = len(plan)
    if current <= target * 1.2 and current >= target * 0.8:
        return plan
    # 合并或拆分策略...
    return plan
```

---

## 错误处理与边界情况

| 场景 | 处理策略 |
|------|----------|
| 文件不存在 | 明确提示用户检查路径，给出示例格式 |
| 非 .docx 格式 | 提示支持格式，建议先转换 |
| 文件内容为空 | 提示无法生成有意义的 PPT |
| 目标页数为 1 | 仅生成封面+摘要合并页 |
| 目标页数 > 100 | 提示合理范围建议 5-50 页 |
| 文件过大 (>50MB) | 提示可能耗时较长，询问是否继续 |
| 含加密/受保护文档 | 提示需要先解除保护 |
| 含复杂公式/图表 | 尽量转换为文本描述或图片 |

---

## 输出示例

### 用户输入
> 把 `/Users/mac/Documents/项目报告.docx` 转成 PPT，商务风格，10 页左右。

### 执行过程
1. 解析文档：发现 3 个章节，12 个二级标题，5 张表格
2. 页数规划：目标 10 页 → 封面(1) + 目录(1) + 3 个章节内容页(6) + 结束(1) = 接近 10 页
3. 应用 business 风格渲染

### 输出结果
```
✅ PPT 生成完成！
📁 文件位置: /Users/mac/Documents/项目报告.pptx
📊 共 11 页（目标 10 页，偏差 +10%）
🎨 风格: 商务蓝 (Business Blue)

页面预览:
  [1] 封面 - XX项目季度报告
  [2] 目录
  [3] 项目概述
  [4] 进度情况 - Q1里程碑
  [5] 进度情况 - Q2里程碑  
  [6] 财务分析 - 预算执行表
  [7] 财务分析 - 成本趋势
  [8] 风险评估
  [9] 下一步计划
  [10] 团队分工
  [11] Thank You / Q&A
```

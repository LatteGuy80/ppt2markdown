# Step 1: PPT 内容提取技术规范

## 概述

Step 1 通过 `python-pptx` 库直接解析 PPTX 文件结构，精确提取文本、图片、表格等元素，生成初始版 Markdown。本步骤保证**内容完整性**，不做结构判断。

## 提取元素清单

| 元素类型 | 提取方式 | Markdown 表现 |
|---------|---------|--------------|
| 文本框 (TEXT_BOX) | 逐段落提取文字 | 纯文本段落 |
| 自选形状 (AUTO_SHAPE) | 提取形状内文本 | 纯文本段落 |
| 图片 (PICTURE) | 导出原始图片文件 | `![alt](img/xxx.png)` + 尺寸注释 |
| 表格 (TABLE) | 逐单元格提取 | 标准 Markdown 表格 |
| 图表 (chart) | 暂不提取数据，作为图片处理 | 同图片 |
| SmartArt | 递归展开提取文本/图片 | 视情况而定 |
| 组合形状 (Group Shape) | **递归展开内部所有形状** | 展开后按类型分别处理 |
| 幻灯片备注 (Notes) | 提取备注页文本 | `??? note "备注"` 折叠块 |
| 形状图形（无文本） | 暂不处理 | 忽略 |

## 图片处理规范

### 命名规则
```
slide{页码}_img{序号}.{扩展名}
```
- 页码：从 1 开始的整数
- 序号：该页内图片顺序号，从 1 开始
- 扩展名：根据原始图片格式（.jpg, .png, .gif 等）

示例：`slide3_img2.png`

### 尺寸信息保留

每张图片以 HTML 注释形式保留元信息：

```markdown
![第3页图片2](img/slide3_img2.png)
<!-- 原始尺寸: 800x600px; 显示尺寸: 400x300px; 疑似图标 -->
```

字段说明：
- **原始尺寸**: 图片文件本身的像素尺寸（从图片文件读取）
- **显示尺寸**: 图片在 PPT 页面中的显示大小（像素，96 DPI 换算）
- **疑似图标**: 当图片尺寸小于幻灯片 8% 时标记（Step 2 会复核）

### 路径规范
- 图片统一存放在输出目录下的 `img/` 子目录
- Markdown 中使用**相对路径**：`img/文件名`
- 文件名含特殊字符时使用 URL 编码

## 文本提取规范

### 提取顺序
按形状在幻灯片中的**视觉位置**排序输出：
1. 先按 `top`（垂直位置）从上到下
2. 同一行内按 `left`（水平位置）从左到右

### 段落处理
- 每个文本框内的段落用空行分隔
- 保留原始文本内容，不做格式化
- 空文本框跳过

### 特殊文本处理
- **超链接**：保留文字，链接信息以注释标记
- **艺术字**：作为普通文本提取
- **公式**：若为图片则按图片处理，若为文本则保留原始字符

## 表格处理规范

- 提取为二维数组后转换为标准 Markdown 表格
- 第一行作为表头
- 合并单元格暂按拆分后的各单元格内容处理
- 空单元格保留为空

## Group Shape（组合形状）处理

### 问题背景

PPT 中的组合形状（Group Shape）是多个形状的集合。`python-pptx` 中，组合形状内的子形状**不会出现在 `slide.shapes` 顶层**，必须通过 `shape.shapes` 访问。如果只遍历顶层形状，会导致组合内的文本、图片等内容全部丢失。

### 解决方案：递归展平

使用 `flatten_shapes()` 函数递归展开所有嵌套的 Group Shape：

```python
def flatten_shapes(shapes, offset_top=0, offset_left=0):
    result = []
    for shape in shapes:
        abs_top = shape.top + offset_top
        abs_left = shape.left + offset_left
        
        if shape.shape_type == 6:  # GROUP
            sub_shapes = flatten_shapes(shape.shapes, abs_top, abs_left)
            result.extend(sub_shapes)
        else:
            result.append((shape, abs_top, abs_left))
    return result
```

### 位置计算

Group Shape 内的子形状的 `top` 和 `left` 是**相对于 Group 自身**的坐标，不是相对于幻灯片的。需要递归累加偏移量，计算出每个子形状的**绝对位置**，才能正确排序。

### 常见的 Group Shape 场景

| 场景 | 说明 |
|-----|------|
| 多个元素组合 | 为了方便移动/对齐，将多个文本框+图片组合 |
| SmartArt | SmartArt 图形内部的文本和形状通常以 Group 形式存在 |
| 卡片/模块 | 设计精美的内容卡片，内部包含多个文本和图标 |

## 备注提取规范

### 提取方式

使用 `slide.has_notes_slide` 和 `slide.notes_slide.notes_text_frame.text` 提取。

### Markdown 格式

使用 Python-Markdown 的 admonition 语法（Material for MkDocs 风格）：

```markdown
??? note "备注"
    备注内容第一行
    备注内容第二行
    ...
```

### 位置

备注放在每页内容的最后，在分页线 `---` 之前。

## 自检验证（Self-Check）

Step 1 提取完成后，运行 `self_check.py` 进行完整性验证：

```bash
python scripts/self_check.py <input.pptx> <output_dir>
```

### 验证项

| 检查项 | 说明 | 判定标准 |
|-------|------|---------|
| 页数匹配 | Markdown 页数 vs PPT 页数 | 必须完全一致 |
| 图片数量 | Markdown 图片引用数 vs PPT 图片数 | 必须完全一致 |
| 表格数量 | Markdown 表格数 vs PPT 表格数 | 必须完全一致 |
| 备注数量 | Markdown 备注数 vs PPT 备注页数 | 必须完全一致 |

### 自检结果等级

- **完全通过**：所有检查项通过，无警告
- **基本通过**：所有关键项通过，但有警告项（如空白页）
- **不通过**：存在关键项不匹配，需排查修复

### 自检报告示例

```
============================================================
PPT 提取自检报告
============================================================
[1/4] 文件存在性检查...
[2/4] PPT 原始内容统计 (递归遍历)...
[3/4] Markdown 提取结果统计...
[4/4] 完整性对比验证...
  通过项 (4):
    ✓ 页数匹配: 8 页
    ✓ 图片数量匹配: 16 张
    ✓ 表格数量匹配: 2 个
    ✓ 备注数量匹配: 3 页
  ✓ 所有关键指标通过检查!
============================================================
自检结果: 完全通过
```

## 输出文件结构

```
{输出目录}/
├── {PPT文件名}.md    # 主 Markdown 文件
└── img/               # 图片资源目录
    ├── slide1_img1.png
    ├── slide1_img2.jpg
    ├── slide2_img1.png
    └── ...
```

## Markdown 分页格式

每页 PPT 对应一个二级标题区块：

```markdown
## 第 1 页

[该页文本内容...]

![第1页图片1](img/slide1_img1.png)
<!-- 原始尺寸: 1920x1080px; 显示尺寸: 800x450px -->

[表格内容...]

---
```

## 依赖库

- **python-pptx**: PPTX 文件解析
- **Pillow**: 图片尺寸读取

安装命令：
```bash
pip install python-pptx Pillow
```

## 已知限制

1. 无法提取 PPT 中嵌入的 OLE 对象
2. 图表数据无法直接提取（需 Step 2 视觉识别）
3. 复杂 SmartArt 结构可能丢失层级关系
4. 动画、视频、音频等多媒体内容不处理
5. 文本格式（加粗、颜色、字体大小）在 Step 1 中不保留（Step 2 视觉识别补充）

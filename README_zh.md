# PowerPoint 分段进度条

中文 | [English](README.md)

一个 VBA 宏，为 PowerPoint 添加 [Shibui Beamer](https://github.com/AmmarMian/Shibui-beamer) 风格的分段进度条。

## 效果预览

```
[████████][████░░░░]  [░░░░░░░░]  3 / 8
 ↑ 章节1   ↑ 章节2    ↑ 章节3
 已完成    进行中       未开始
```

- **已完成章节**：淡化强调色填充
- **当前章节**：强调色按进度部分填充
- **未来章节**：仅显示灰色背景

## 快速开始

### 1. 启用宏

PowerPoint → 文件 → 选项 → 信任中心 → 信任中心设置 → 宏设置 → 启用所有宏

### 2. 导入 VBA 代码

1. 按 `Alt + F11` 打开 VBA 编辑器
2. 文件 → 导入文件 → 选择 `SegmentedProgressBar.bas`
3. 保存为 `.pptm` 格式

### 3. 标记章节

1. 在 PowerPoint 中选择一张幻灯片
2. 按 `Alt + F8` → 运行 `MarkSectionPage`
3. 选择 **是**（章节起始页）或 **否**（章节末尾页）
4. 输入章节编号（如 `1`）
5. 对所有章节边界重复此操作

标记示例：
```
第4页：SECTION_START:1
第5页：SECTION_END:1
第6页：SECTION_START:2
第7页：SECTION_END:2
```

### 4. 生成进度条

1. 按 `Alt + F8` → 运行 `UpdateAllProgressBars`
2. 进度条将出现在所有被章节覆盖的幻灯片上

## 可用宏

| 宏名称 | 功能 |
|--------|------|
| `UpdateAllProgressBars` | 生成/更新所有幻灯片的进度条 |
| `MarkSectionPage` | 将当前幻灯片标记为章节起始页或末尾页 |
| `ClearAllProgressBars` | 清除所有进度条 |

## 工作原理

### 章节标记

标记以 HTML 注释形式存储在幻灯片备注中：

```
&lt;!-- SECTION_START:1 --&gt;
&lt;!-- SECTION_END:1 --&gt;
```

每个 `START:N` 必须有对应的 `END:N`。生成进度条时会自动验证标记是否成对。

### 渲染逻辑

```
对于每个被章节覆盖的幻灯片：
  1. 确定该幻灯片属于哪个章节
  2. 计算在当前章节内的进度（0.0 到 1.0）
  3. 分段宽度 = (该章节页数 / 总页数) × 可用宽度
  4. 绘制：
     - 已完成章节 → 淡化色填充（满宽）
     - 当前章节 → 强调色填充（按进度比例）
     - 未来章节 → 仅灰色背景
  5. 页码 = 累计位置 / 总页数
```

### 哪些页面会显示进度条

只有被章节标记范围覆盖的幻灯片才会显示进度条。范围外的幻灯片不受影响。

## 自定义配置

修改 `SegmentedProgressBar.bas` 顶部的常量：

```vba
' 位置配置（单位：磅）
Private Const BAR_BOTTOM_MARGIN As Single = 20   ' 距离底部距离
Private Const BAR_HEIGHT As Single = 6           ' 进度条高度
Private Const BAR_LEFT_MARGIN As Single = 50     ' 左外边距
Private Const BAR_RIGHT_MARGIN As Single = 100   ' 右外边距（给页码留空间）
Private Const SEGMENT_GAP As Single = 3          ' 分段间隙

' 强调色（RGB）- 当前章节填充
Private Const COLOR_ACCENT_R As Integer = 160
Private Const COLOR_ACCENT_G As Integer = 0
Private Const COLOR_ACCENT_B As Integer = 0

' 淡化色（RGB）- 已完成章节
Private Const COLOR_DIMMED_R As Integer = 180
Private Const COLOR_DIMMED_G As Integer = 140
Private Const COLOR_DIMMED_B As Integer = 140

' 灰色（RGB）- 背景
Private Const COLOR_GRAY_R As Integer = 204
Private Const COLOR_GRAY_G As Integer = 204
Private Const COLOR_GRAY_B As Integer = 204
```

## 故障排除

| 问题 | 解决方案 |
|------|----------|
| 宏无法运行 | 检查信任中心设置，确保保存为 `.pptm` 格式 |
| 进度条不显示 | 确保幻灯片在章节标记范围内 |
| 章节标记未识别 | 检查备注中的格式是否正确：`<!-- SECTION_START:N -->` |
| 页码显示错误 | 添加或删除幻灯片后重新运行 `UpdateAllProgressBars` |
| 进度条位置不对 | 调整 `BAR_BOTTOM_MARGIN` 和 `BAR_LEFT_MARGIN` |

## 灵感来源

[Shibui Beamer Theme](https://github.com/AmmarMian/Shibui-beamer)，作者 Ammar Mian — 一个极简主义的 LaTeX Beamer 主题，体现了日式美学"渋い"（Shibui）的理念：简单、含蓄、不张扬的美。

## 许可证

MIT

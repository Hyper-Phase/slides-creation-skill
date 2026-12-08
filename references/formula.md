---
name: formula
description: 学术页公式怎么放 —— 用 PowerPoint 原生公式对象（OMML），不要用 Unicode 拼
---

# 公式页：原生公式对象（OMML）

## 一句话

**公式是"对象"，不是"文字"。** 看到 `Q_{train}`、`P_d/η_d` 这种靠空格和 Unicode 凑出来的上下标，一律改掉。

## 三种做法的取舍

| 做法 | 观感 | 可编辑 | 校验 | 结论 |
|---|---|---|---|---|
| Unicode 拼 + 空格当缩进 | 一眼假：`Q train + Q inf ≤ u (N − N res)` | 能改 | 能截图 | **禁用** |
| `<Math latex=... />`（slidep 组件） | 真 LaTeX 排版，最好看 | 不能（是图片） | **截图空白**，只有 PowerPoint 能显示 | 慎用 |
| OMML 原生公式对象 | PowerPoint 自己排版（Cambria Math） | 双击即可改 | 需 PowerPoint 导出校验 | **首选** |

## OMML 结构（放进 shape 的 `<a:p>` 里）

```xml
<a:p><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
  <mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">
    <a14:m xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
      <m:oMathPara><m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr>
        <m:oMath>…公式内容…</m:oMath>
      </m:oMathPara>
    </a14:m>
  </mc:Choice>
  <mc:Fallback><a:r><a:rPr lang="en-US" sz="1650"/><a:t>不支持公式的阅读器看到的纯文本</a:t></a:r></mc:Fallback>
</mc:AlternateContent></a:p>
```

## 排版规矩

- 变量斜体（`Q` `P` `E` `t` `a`）；**描述性下标正体**：`<m:rPr><m:sty m:val="p"/></m:rPr>`（`train` `grid` `load` `c` `d` `th`）。
- 分式 `<m:f>`、求和 `<m:nary>`、括号 `<m:d>` —— 用结构，不要用字符凑。
- **运算符只写字符本身**（`+` `=` `−` `≤`），不要手打空格；数学排版自己会给间距，手打反而过宽。
- 字号：px 值 × 0.75 才是 `sz`（22px → `sz="1650"`）。颜色用 `<a:rPr><a:solidFill>`，深底卡要换成浅色，否则同色压同色看不见。
- 同一排多张卡里的公式，**顶端对齐**再接卡片排版；原来是双行文本的卡，换单行公式后 shape 起点会高 18px 左右，需要调 `a:off y`。

## 三个必踩的坑

1. **命名空间声明位置**：`m:` 前缀必须声明在 `a14:m`（或 `mc:Choice`）上。只声明在子元素 `m:oMath` 上，PowerPoint 会报"文件或目录损坏"(0x80070570)。
2. **不要重写整个 shape**：只替换已有文本框的 `<a:p>`。自拼 `p:sp` 的填充/描边极易被 PowerPoint 解析成一个大色块。
3. **验证只能用 PowerPoint**：OMML 是文本渲染，截图工具通常不画。用 COM 导出：

```powershell
$app = New-Object -ComObject PowerPoint.Application   # Visible 必须传 -1，不能传 $true
$pres = $app.Presentations.Open($file, -1, $false, -1)
$pres.Slides.Item(8).Export($png, 'PNG', 1920, 1080)
$pres.Close(); $app.Quit()
```

另外 `CommandBars.ExecuteMso("EquationInsert")` 在非交互会话里一定失败，别指望靠它生成样本。

## 与 DSL 工作流共存

如果 deck 由 DSL 生成，公式必须做成**后处理**：DSL 里保留纯文本（当定位锚 + Fallback），写完页再跑注入脚本。顺序反了公式就没了，务必在项目笔记里写清构建顺序。

**踩过的坑：`slidep upsert-dsl` 会重建整个 pptx**（其余页按 DSL 快照重渲染），所以只要动过任何一页，之前注入的 OMML 就全部被抹掉。规矩是：**所有 upsert 做完，最后统一跑一次注入脚本**；脚本按页标题定位，不要写死 `slideN.xml` 文件名。

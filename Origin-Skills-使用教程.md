# 用 Codex 和自己的数据绘制 Origin 图

把数据表和作图要求交给 Windows 上的 Codex，`origin-editable-figures` 会调用本机 Origin，生成带绘图工作表的原生 `.opju`。有参考图时可以一起给。需要把多张小图排进同一页 PowerPoint，再用 `origin-ppt-assembly`。

## 复制提示词自动安装

在 Windows 上打开 Codex 的本地项目，把下面整个代码框复制到对话框并发送。Codex 会安装两项技能并配置 Python 环境。绘图需要可用的桌面版 Origin 或 OriginPro，组图还需要桌面 PowerPoint。首次激活或登录按相应软件的提示完成。 [Codex 技能安装说明](https://learn.chatgpt.com/docs/build-skills) · [Origin 外部 Python 说明](https://docs.originlab.com/externalpython/originext/)

```text
请直接在这台 Windows 电脑安装 origin-editable-figures 和 origin-ppt-assembly，并配置 Python 绘图环境。我授权你下载下述公开仓库、安装依赖和写入这两项技能的安装目录。

1. 把 https://github.com/zyleeyang/origin-editable-figures 的 main 下载到临时目录。主技能取仓库根目录的 SKILL.md、agents、references、scripts、examples 和 requirements.txt。PPT 组图技能取 origin-ppt-assembly 子目录。
2. 安装成两个并排的目录 origin-editable-figures 和 origin-ppt-assembly。首次安装放到 %USERPROFILE%\.agents\skills。用户目录写入受限时，用当前项目的 .agents\skills。需要更新同名旧版时，先备份再更新对应目录。
3. 查找 64 位 Python 3.12，可用 py -3.12 或已安装解释器的绝对路径。缺少时，由你通过 WinGet 或 python.org 的官方 Windows 发行版为当前用户安装。在与 skills 同级的位置建立或复用 origin-skills-venv。用这个环境的 python.exe，根据主技能目录的 requirements.txt 安装依赖，并安装 pywin32。
4. 核对两份 SKILL.md 和依赖的安装结果，检查本机是否能使用 Origin 和 PowerPoint。完成后告诉我技能和 Python 解释器的路径。若必须由我批准系统权限、安装桌面软件或完成首次激活，只指出需要我做的具体一步，然后继续已获授权的安装。
```

安装完成后，在本地项目中新开 Codex 会话。装在项目目录时，在同一项目里放数据和作图。装在用户目录时，可在其他本地项目使用。作图时可以指定安装时创建的 `origin-skills-venv`。

## 从自己的数据生成 `.opju`

把 CSV 或 Excel 放进 Codex 当前项目。Excel 有多个工作表时，写明要用哪一张。用表里的实际列名说明横轴、纵轴、分组和单位。需要误差线时，也提供对应的误差列或计算方法。

如果只想按自己的数据画图，可以把下面这段复制到 Codex，把文件名和列名改成自己的。

```text
用 $origin-editable-figures 读取 data.xlsx 里的 Data 工作表。
请使用安装时创建的 origin-skills-venv。
用 Time_s 作横轴、Intensity 作纵轴，按 Treatment 分组画散点图。
输出 figures.opju，保留项目内的绘图工作表，图中的点、坐标轴和图例要能在 Origin 里编辑。
```

如果要模仿论文或旧图的样式，把参考图和数据一起给 Codex。可以在提示词中加一句「参照 `reference.png` 的轴范围、配色和版式，用我的表格数值绘图」。复现多面板图时，写清每个面板对应的数据列。绘图完成后，直接在 Origin 中打开输出的 `.opju`。

## 把多张图排成可编辑的 PPT

对已有的 `.opju`，告诉 Codex 要用哪些图页、顺序、每行放几张，以及哪些文字要放在 PowerPoint 里。可以继续在同一会话中这样写。

```text
用 $origin-ppt-assembly 把 figures.opju 中指定的图页按我给的顺序排进一页 PPT，每行两张。
将图形保留为可双击进入 Origin 的嵌入对象。面板编号、轴标题、刻度数字和图例文字用 PowerPoint 原生文本框。
每个面板单独成组，让我可以整组移动，也能单独改字。
```

组图时保持 Windows 桌面已登录且未锁定，以便 Origin 和 PowerPoint 执行原生复制粘贴。Codex 作图和组图使用本机软件，可在提示词中写明输出目录及文件名。

## 复现 Nature 论文的图

案例是 Amrute 等人的 *Single-cell variant-to-enhancer-to-gene map for coronary artery disease*。先用 Fig. 1e 和 Extended Data Fig. 7b 做一个包含两张图页的 Origin 工程，再用四个扩展数据面板演示如何在同一页 PPT 上对照原图与复刻图。 [Nature 原文](https://www.nature.com/articles/s41586-026-11275-z)

1. **准备论文和补充表。** 把论文 PDF `s41586-026-11275-z.pdf` 和补充表压缩包 `41586_2026_11275_MOESM3_ESM.zip` 放进 Codex 当前项目文件夹。压缩包里的数据以 `Supplementary_Table_表号_...` 命名。PDF 用于查面板、图注、配色、坐标轴和版式。
2. **找到每个面板的数据。** 按下面的映射从 CSV 或 TSV 读取列。富集图按原图选取和排列条目，保留原始列及作图用的换算列。

   | 面板 | 补充表 | 怎么画 |
   | --- | --- | --- |
   | Fig. 1e | Table 3 | 筛选 `multiome_powerlaw_v3`。按 `SMC`、`Myeloid`、`Fibroblast`、`Endothelium` 的顺序，用 `n_enh_gene_links` 画四根柱。 |
   | Extended Data Fig. 7b | Table 40 | 保留 316 条记录的原始次序，用首列的排名 0–315 作横轴、`correlations` 作纵轴。散点按 `pvals` 对应的 `−log₁₀(P)` 着色，色标上限设为 300，表中为零的 P 值只在着色时映射为 300。 |
   | Extended Data Fig. 7a | Tables 37、38、39 | 分别画 GWAS、转录因子和 Reactome 通路的富集点图。Table 38 用 `Combined Score`，Tables 37 和 39 用 `−log₁₀(Adjusted P-value)`。 |
   | Extended Data Fig. 6e | Table 31 | 选原图中的五个 GO Cellular Component 条目，用 `−log₁₀(Adjusted P-value)` 画横向柱形图。 |
   | Extended Data Fig. 8a | Table 42 | 按 `gene` 配对八个基因的 `relative`。用 `group` 为 `TSS` 的值作横坐标，`Enhancer` 的值作纵坐标。标注基因名称，加入 `y = x` 参考线。 |
   | Extended Data Fig. 2g | Table 3 | 选择 `multiome_powerlaw_v3` 和 `scATAC_powerlaw_v3` 各 27 个 cluster 的数据。对照原图九项指标，排成 3×3 小图，用小提琴轮廓和原始散点比较两组分布。 |

3. **在 Origin 重绘。** 用 `$origin-editable-figures` 把复刻面板做成独立图页。每张图绑定相应的项目内工作表，记录表号、筛选和换算。对照 PDF 核对排序、轴范围、标签和配色，保存后重开 `.opju` 核对图页与数据绑定。
4. **做成一页左右对照。** 从 PDF 裁出 Extended Data Fig. 7a、6e、8a、2g 作为左栏。用 `$origin-ppt-assembly` 把同序的复刻图放在右栏。右侧图形用可双击打开的 Origin 嵌入对象，图题、轴标题、刻度数字、分类标签、图例文字和数据标注用 PowerPoint 原生文本框。每个复刻面板单独成组。

放好 PDF 和 ZIP 后，可以把这一段直接发给 Codex。

```text
请用 $origin-editable-figures 和 $origin-ppt-assembly 复现本地的 Nature 论文 s41586-026-11275-z.pdf。补充数据在 41586_2026_11275_MOESM3_ESM.zip。请使用安装好的 origin-skills-venv。

先重绘 Fig. 1e 和 Extended Data Fig. 7b，输出 Amrute_Fig1e_ED7b.opju。Fig. 1e 用 Table 3 中 multiome_powerlaw_v3 的 n_enh_gene_links，按 SMC、Myeloid、Fibroblast、Endothelium 的顺序画四根柱。Extended Data Fig. 7b 用 Table 40 的排名 0–315 和 correlations，按 −log₁₀(pvals) 着色。色标上限为 300，P=0 只在着色时取 300。

再按原图顺序重绘 Extended Data Fig. 7a、6e、8a、2g。7a 用 Tables 37–39，Table 38 取 Combined Score，另两张取 −log₁₀(Adjusted P-value)。6e 用 Table 31，取原图五个条目的 −log₁₀(Adjusted P-value)。8a 用 Table 42 按 gene 配对 relative，以 TSS 为 X、Enhancer 为 Y，加入 y=x 参考线。2g 用 Table 3，以 multiome_powerlaw_v3 和 scATAC_powerlaw_v3 比较原图九项指标，保留各组原始散点。

输出 Amrute_comparison_origin.opju，图页内的图都绑定项目里的数据表。做一页 Amrute_original_vs_Origin_EditableText.pptx，左侧用 PDF 中的四张原图，右侧放同序的原生 Origin 复刻图。右侧文字全部用 PPT 文本框，每块图和对应文字单独成组。

把文件写到当前项目的 outputs/nature-reproduction。对照 PDF 确认数据字段、轴和标签，打开交付版 Origin 和 PPT 检查对应图页与可编辑对象。完成后给我文件链接。
```

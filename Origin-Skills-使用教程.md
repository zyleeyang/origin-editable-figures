# 用 Codex 和自己的数据绘制 Origin 图

把数据表和作图要求交给 Windows 上的 Codex，`origin-editable-figures` 会调用本机 Origin，生成带绘图工作表的原生 `.opju`。有参考图时可以一起给。需要把多张小图排进同一页 PowerPoint，再用 `origin-ppt-assembly`。

## 第一次安装

1. 在 Windows 上安装并激活桌面版 Origin 或 OriginPro，打开一次，确认能新建工程。需要 `.pptx` 时也安装并打开一次桌面版 Microsoft PowerPoint。
2. 安装 64 位 Python，推荐 3.12。在 PowerShell 安装 `originpro` 和读表依赖。仅在需要 PPT 组图时安装第二行的 `pywin32`。

   ```powershell
   py -3.12 -m pip install originpro pandas openpyxl
   py -3.12 -m pip install pywin32
   ```

   如果系统没有 `py` 启动器，可以先用 `python --version` 确认已安装的解释器，再将命令中的 `py -3.12` 换成 `python`。 [Origin 外部 Python 安装说明](https://docs.originlab.com/externalpython/originext/)

3. 在 [GitHub 仓库](https://github.com/zyleeyang/origin-editable-figures) 点击 **Code → Download ZIP** 并解压。把解压出的仓库目录改名为 `origin-editable-figures`，再把里面的 `origin-ppt-assembly` 文件夹移到旁边。将需要的技能文件夹放到 `C:\Users\你的用户名\.agents\skills\`。使用两项技能时，让它们并排放在同一级目录，各自保留 `SKILL.md`、`scripts` 和 `references`。如果只在一个项目里使用，也可放到项目的 `.agents\skills\` 中。 [Codex 技能安装说明](https://learn.chatgpt.com/docs/build-skills)
4. 在 Codex 打开数据所在的本地文件夹并新开会话。在对话框里输入作图要求，用 `$origin-editable-figures` 指定该技能。

## 从自己的数据生成 `.opju`

把 CSV 或 Excel 放进 Codex 当前项目。Excel 有多个工作表时，写明要用哪一张。用表里的实际列名说明横轴、纵轴、分组和单位。需要误差线时，也提供对应的误差列或计算方法。

如果只想按自己的数据画图，可以把下面这段复制到 Codex，把文件名和列名改成自己的。

```text
用 $origin-editable-figures 读取 data.xlsx 里的 Data 工作表。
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

# 参数与执行接口

## 运行条件

- `inspect_pptx.py`、`unlock_grouping.py` 和使用清单内几何的 `compile_layout.py` 仅用 Python 标准库。`--measure-origin` 还需本机 Origin、`originpro` 及相邻的 `origin-editable-figures` 技能。
- [修改和排版接口](revise-and-layout.md)介绍如何更新现有组图、补偿点线尺寸和避让文字。处理富文本和现有 PPTX 需要 Python 包 `lxml`。
- `build_text_layer.mjs` 使用本地 Node 和 `@oai/artifact-tool` 生成 PPTX 文字层，可由 `load_workspace_dependencies` 定位运行时。也可用桌面 PowerPoint COM，按清单的画布尺寸和文字坐标建立一页原生文本框，保留 `panel:<id>:text:...` 对象名，保存为 `--base-deck` 的输入文件。
- `embed_native_origin.py` 需要可用的 `originpro` 和 Windows `pywin32`。可使用当前已有的包路径或本任务依赖目录，不修改捆绑运行时。`prepare_ole_files.py` 仅用于独立窗口导出与预览，不用于构造 OLE。
- PowerPoint 渲染和原生 Origin 核验需要桌面 COM。`Origin.Application` 是独立实例，不能换成连接用户实例的 `ApplicationSI`。沙箱无法启动桌面 COM 时用当前平台提供的权限机制；不要反复杀进程或修复注册表。
- 绘制和准备 OPJU 使用可用的 Origin 技能。脚本不安装 Origin，也不凭空从 PNG 重建科研数据。

## 清单例子

下面数值是几何和样式接口例子，`prepared/A.opju` 需替换为本次实际准备的原生图。初版每份清单是一页，位置和大小为 pt。

```json
{
  "schema_version": 1,
  "canvas_pt": [540, 360],
  "font_family": "Arial",
  "font_pt": 10,
  "panels": [{
    "id": "A",
    "prepared_opju": "prepared/A.opju",
    "graph_name": "PlotA",
    "source_page_pt": [360, 288],
    "source_plot_rect_pt": [36, 18, 288, 216],
    "plot_rect_pt": [70, 60, 216, 162],
    "size_encodes_data": false,
    "style_final_pt": {"marker_diameter": 3, "curve_width": 0.8, "axis_width": 0.6},
    "axes": {
      "x": {"limits": [0, 10], "scale": "linear", "ppt_ticks": [{"value": 0, "label": "0"}, {"value": 5, "label": "5"}, {"value": 10, "label": "10"}]},
      "y": {"limits": [0, 10], "scale": "linear", "ppt_ticks": [{"value": 0, "label": "0"}, {"value": 10, "label": "10"}]}
    },
    "texts": [{
      "id": "title", "text": "(a)", "font_pt": 18,
      "anchor": {"space": "plot_fraction", "xy": [0, 0]},
      "offset_pt": [-18, -28], "size_pt": [36, 24]
    }]
  }]
}
```

可选项：

- 顶层 `publication_width_mm`：若整个 PPT 图将再次等比缩放到这个宽度，脚本额外补偿点线。缺省按当前 PPT 画布物理宽度计算，不假定投稿尺寸。
- `font_pt` 表示 PPT 画布字号，`font_final_pt` 表示缩到出版宽度后的字号。单个文本或刻度轴显式给出的字号优先于顶层默认值；同一级同时给出两者时取 `font_final_pt`。例中正文为 10 pt，面板编号为画布上的 18 pt。
- `style_final_pt` 只写本次要改的属性：`marker_diameter`、`curve_width`、`axis_width`、`errorbar_width`、`tick_length`。各 Origin 对象的具体属性和单位需按当前版本核对。计算结果是目标，必须另外实际应用和核验。
- `size_encodes_data=true` 时，脚本拒绝恒定 `marker_diameter`。需要整体缩放数据映射时单独处理映射的比例参数。
- `axes` 支持 `linear`、`log10` 与 `reversed:true`，上下限仍按从小到大填写。`ppt_ticks` 是明确主刻度位置和显示文本，不能由截图估值。`keep_numeric_ticks` 时不生成这些 PPT 数字。
- 顶层或面板级 `tick_policy` 可设 `all_ppt`（缺省）或 `keep_numeric_ticks`。该设置控制 PPT 数字生成；Origin 数字是否隐藏仍需在原生图准备阶段实际设置。
- `texts[].anchor.space` 为 `plot_fraction` 时，`[0,0]` 是绘图区左上、`[1,1]` 是右下；为 `data` 时以真实 X/Y 数据坐标映射。`offset_pt` 是文字框左上相对锚点的位移，`size_pt` 是框的宽高。
- 文本可用 `font_pt`、`font_final_pt`、`alignment`、`rotation_deg`、`italic`、`bold`、`color`。可用 runs 生成局部上下标、斜体、颜色和希腊字母，复杂公式另按原生方式处理。
- 顶层 `texts` 可放全图标题或共享说明，用 `box_pt` 指定整页坐标。

## 从准备好的 OPJU 读取几何

普通单层图用 `--measure-origin` 编译时，只需提供 `prepared_opju`、`graph_name` 和目标 `plot_rect_pt` 等排版参数。脚本在独立实例中正常加载 OPJU，按各自方向的页面分辨率、图层当前单位换算为 pt，把 `source_page_pt` 和 `source_plot_rect_pt` 写入编译结果。同一 OPJU 内的多个图页合并读取一次。清单里已有的这两项以本次实测为准。

已有实测值可省略开关，直接使用上例的两个源几何字段。多层或特殊图先明确对齐的绘图区，再提供人工测量值。调整点线后如果页或图层尺寸发生变化，应按最终 OPJU 再编译。

## 缩放与对齐

`s = 目标绘图区宽 / Origin 绘图区宽`，高度必须给出相同比例。

`q = 最终出版宽度 / PPT 画布物理宽度`，缺省 1。

`Origin 点/线目标 = 最终点/线目标 / (s × q)`。Origin 图层自身缩放因子不是 1 时，还要实测并处理该因子。

`OLE 左 = 目标绘图区左 - s × Origin 绘图区左`，上边同理。OLE 尺寸等于 Origin 全页尺寸乘 s。因此不能把“目标绘图区宽”直接当作 OLE 宽。

## 执行顺序

在本次项目新输出目录中，用实际路径替换下面的参数。现有输出会停止，修订用新文件名。

```text
python inspect_pptx.py reference.pptx --output reference_inventory.json
python compile_layout.py manifest.json --measure-origin --origin-dependency-path <originpro_parent> --output compiled.json
node build_text_layer.mjs compiled.json text_layer.pptx <bundled_node_modules> <bundled_python>
python embed_native_origin.py compiled.json --base-deck text_layer.pptx --output assembled.pptx --origin-dependency-path <originpro_parent> --dependency-path <pywin32_parent>
python unlock_grouping.py assembled.pptx --check
```

上述命令适用于样式已落实到 OPJU 的图。需要自动补偿时在编译后运行 `apply_styles.py`，后续命令把 compiled.json 换成新生成的 styled.json。先准备 OPJU 的页与绘图区，再编译布局。按 `compiled.json` 的 `origin_style_pt` 把所需点线设置应用到源图副本，重开核对后再嵌入。

`prepare_ole_files.py` 将指定图页另存为 OGGU，包含源工作表；重开核对图页、图层、plot 数量与非空数据绑定，导出完整页 PNG。它不代替输入 OPJU 数值核对，也不自动识别全部外部数据依赖。

预览显式使用 `expgraph tr.Margin:=2`（Page），并核对重开后的页面物理尺寸。不要仅设置 `system.copypage.closeness=4` 就认定导出没有裁边：图页存储的导出设置仍可能决定另一种范围。

`embed_native_origin.py` 在独立 Origin 实例中打开准备好的 OPJU，显示实例，激活图页，设置 `page.savewks=1`，清除内存副本的旧导出边距偏移，调用 `g.copy_page('OLE')`。PowerPoint 通过 `Shapes.PasteSpecial(10)` 粘贴并核对 Type=7 和 Origin95.Graph。脚本读取 OLE 的原始宽、高，逐项与 `source_page_pt` 比较，各方向容许 0.25 pt 或 0.1% 中较大者。两项通过后才按目标尺寸摆放，实测值写入嵌入记录。

面板组占用组内原来最靠前对象的层次，组内图形与文字顺序保持一致，原本在面板上方的共享图例和标题仍在上方。保存后只修改幻灯片形状 XML 完成分组并清理意外的 `noGrp`，保留原生 OLE 部件。

脚本等到本次复制更新了 Windows 剪贴板才粘贴。剪贴板没有更新或 PowerPoint 暂时取不到 OLE 格式时，重新激活当前图页并再复制一次。仍失败时会给出图页名，便于在桌面剪贴板可用后重跑。

修改形状 XML 时保留 `mc:Choice Requires` 等属性引用的命名空间声明，尤其是只在属性值中出现的 VML 前缀；ElementTree 默认会丢弃这类声明，导致 PowerPoint 拒绝打开。分组后必须在原生 PowerPoint 重开并激活验证，不能只检查 ZIP/XML 可解析。

复制范围必须实测：本机 Origin 2026 中 `system.copypage.closeness=2` 复制出 566.875 × 481.625 pt，与图页 566.88 × 481.68 pt 一致；值 1 和 4 则得到 354 × 326.25 pt 的裁边范围。它与旧版 LabTalk 文档的枚举说明不同。脚本默认本机实测值 2，可用 `--page-copy-closeness` 指定；跨版本须先核对原生 OLE 范围和预览，不能仅凭文档值断言全页。一直保留该设置到原生粘贴完成，再恢复独立实例中的旧值。

已证实的失败方法：将 OGGU 文件字节当作 OLE Contents，配上参考 CLSID 和控制流。该文件能在 PPT 显示、保存且报告 Type=7，但双击会使 Origin 崩溃。原生 OLE 具有原生 Contents 和 OlePres 缓存，Contents 本身也不同于独立 OGGU。旧 `embed_from_oggu.py` 已禁用；不得恢复或仅补缓存绕过。

原生复制与激活验收使用独立进程。`originpro`/OriginExt 退出会影响当前进程 COM，不能在 `op.exit()` 后继续使用此前 PowerPoint 代理来证明重开成功。`Origin.ApplicationSI` 也不保证连接到 PPT 的 OLE 编辑器，不能用它去改未知实例。实际回写验收可在唯一命名的测试图中通过原生编辑器修改线宽，执行“更新 <测试文件>”，关闭该编辑窗口返回，保存并再次打开；必要时提取保存后的原生 Contents 读取数值。测试改变不进入交付版。

插入后用本地 PPTX 工具检查包结构、声明的画布与字体，核对最终文件的 OLE 及其关系，再在 PowerPoint 中重开。只改文字时复查变更页，并与原稿比对各面板对应的嵌入部件。

## 组合限制清理与验收

`build_text_layer.mjs` 在原始导出后通过 `rich_text.py` 调用 `unlock_grouping.py` 的包处理函数，将普通文本框的 `noGrp=true` 清为 false 后再输出文字层；第四个参数传已安装 `lxml` 的 Python 可执行文件路径。`embed_native_origin.py` 在写出最终面板时再次清理，兼容旧文字层。原始导出阶段文件留在私有构建目录用于诊断。

已有排版只清理副本，不重建整份演示文稿：

```text
python unlock_grouping.py original.pptx --output unlocked.pptx
python unlock_grouping.py unlocked.pptx --check
```

检查模式发现普通对象仍有 `noGrp=true` 时返回非零状态。脚本按实际 XML 对象定位属性，只替换其布尔值，保留 XML 命名空间、图片、嵌入 OLE、关系及其他对象属性；默认跳过占位符和母版/版式。若用户明确需要保护某些对象，另行限定范围，不能无差别解除保护。

2026-09-14 的故障样例中，第一页 178 处、第二页 906 处 `noGrp=1` 使原生 PowerPoint 重新组合报“所选形状禁用组合”。清除这些属性后，取消组合、重新组合以及保存重开均通过。新建或修复分组后在测试副本上复查相应操作。只改组合属性时可逐字节核对其他包部件，并比较前后渲染。

## 适用边界

自动计算普通矩形二维单层图的布局与文字位置，插入准备好的 OPJU。现有组图在新副本中按明确名称映射替换原生对象或调整独立顶层组。特殊图层和未识别的手工对象需按图处理。

原生图生成、复杂富文本、统计注释和特殊轴按任务适配。没有实际激活 OLE 并改动后返回的验证，不声称已经测过该编辑回写链路。

## 接口依据

- 2026-09-11 实测：原生 Copy Page → PasteSpecial 可激活并回写；旧手工包装的 OGGU 激活会崩溃。PPT 结构验收不能代替这个行为验证。
- [Origin 保存图窗口](https://docs.originlab.com/labtalk/ref/save-cmd/)：`save -ix` 按扩展名保存指定窗口。
- [Origin CopyPage](https://docs.originlab.com/com/classes/application/copypage/)：格式 4 为 OLE，作为原生复制路径的接口依据。
- [Origin 复制范围选项](https://docs.originlab.com/labtalk/ref/system-copypage-obj/)：旧文档标为 closeness=4，本机 2026 的实测行为不同，见上述范围对照。
- [Origin 嵌入编辑与返回](https://docs.originlab.com/origin-help/paste-embed-ole/)。
- [PowerPoint PasteSpecial](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.shapes.pastespecial) 与 [ppPasteOLEObject=10](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.pppastedatatype)。

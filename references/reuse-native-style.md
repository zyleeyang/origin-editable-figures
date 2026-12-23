# 提取参考图与局部改图

以下命令在本技能 scripts 目录演示。使用能导入 originpro、pandas、numpy 的 Windows Python。按项目保存使用者已认可的参数文件，建议用项目下的 `styles/图名.json`。跨项目照用用户点名的版本，不让一次改色改变其他项目。

## 从 OPJU 取样

```powershell
python -B origin_style.py capture --source ref.opju --graph PlotA --groups Control Case --output style.json
python -B origin_style.py apply --source target.opju --graph Graph1 --profile style.json --groups Case Control --output styled.opju
```

指定图页短名，图层从 1 开始，缺省第一层。只对该层取样或修改。按本图实际 plot 顺序提供唯一组名，目标图顺序可以不同。无组名的多曲线图要求来源数据集名和顺序相符。使用者指定的组名要与工作表核对。参考图和目标图的图型要兼容。

- 提取原生轴线宽、刻度线长度、刻度字体编号与字号、轴标题和图例字体、外框、普通曲线的颜色、点型、点径、线宽及透明度。字体编号按本机 Origin 字体表解释。轴范围、行区间和绑定信息用于核对。套样式保留目标图的范围、文字、原值和统计坐标。
- 直接设色的曲线按名称写入 `groups.colors`。若一个散点图用 RGB 数据列着色，复用工作表中已核实的组名与色值，写入同一映射。新图用 `group_colors(profile, groups)` 按行取色并经 `op.ocolor` 转为 RGB 列。不同的组不能共用遗漏时的默认颜色。旧图保留数据驱动的着色。
- 矩阵图和特殊图型按可读范围核对矩阵值、色板名称及色阶边界。取样时记录可读属性，套样式时跳过特殊图型的数据曲线。不把整个色阶替换成单色。
- 带数据映射的点径、线宽或透明度，用 `--protect marker_diameter` 或 `--protect 2.curve_width` 等显式保护。不能确定映射时只指定确认要改的属性。模板含冲突项时先裁成局部修改。

## 局部修改

只改某条线时，清单只给要改的项。以下是 patch.json 的示例，含三个独立改动，曲线从 1 开始。

```json
{
  "plots": {"1": {"marker_diameter": 3, "color": "#287893"}, "2": {"curve_width": 0.8}},
  "axes": {"x": {"label.pt": 10, "thickness": 0.8}},
  "labels": {"xb": {"fsize": 11}}
}
```

```powershell
python -B origin_style.py apply --source target.opju --graph Graph1 --patch patch.json --output adjusted.opju
```

脚本另存新 OPJU，重新打开后对照修改项、原生数据绑定、未指定属性、工作表及各矩阵，写入同目录的 `<输出文件名>.opju.verification.json`。检查返回值和记录，失败的副本不能当作成品。Origin 对部分宽度会取整，记录中的 actual 是重读值。最后按任务查看实际导出图。联动组图可用排版技能的 `apply_styles.py`，它根据最终尺寸应用点线并更新嵌入清单。

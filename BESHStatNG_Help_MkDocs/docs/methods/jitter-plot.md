# Jitter Plot

[Slovenský návod](jitter-plot-sk.md)

Open **Graphics → Jitter Plot** to compare raw observations on one measurement scale. Excel creates an editable **XY Scatter** chart with circular markers. Each retained row contributes one point per selected group.

## Inputs and options

In **Excel-DNA**, choose the input ranges and headings on the **Data** tab in the **Input** frame. **Group by Column** uses the Measurements box for the whole rectangle. **Group by ID** also enables the Group IDs box above Measurements. The **Output** frame offers **New worksheet** (the default), **New workbook**, and **Selected range**. For Selected range, use the adjacent range picker to choose the first output cell. The **Options** tab contains the plot settings and **Tables only**. **Compute**, **Reset**, and **Help** are available below either tab.

- **Group by Column**. Select one column for a single sample or a rectangular block for several independent samples. Columns are read left to right. Blanks and unusable values are excluded independently, so each column can have a different sample size.
- **Group by ID**. Select one measurement column and one ID column. Both must start and end on the same physical rows of the same sheet. A pair with a missing or unusable ID or measurement is excluded. Group order follows the first usable pair. Text and numeric IDs remain distinct, and letter case matters.
- **Headings**. Automatic is the default. In wide input a nonblank text cell in the first row is a heading for its column, including text that looks like a number. A numeric cell in that position is plotted. In long input the first measurement cell determines whether the first pair is a heading. Choose **First row contains headings** or **No headings** to override inference. Unnamed groups use the Excel column letter.
- **Layout**. **Jitter** spreads a sample across evenly spaced offsets using a deterministic shuffle. **Centered stacks** spreads exact ties in input order. Unique values stay centered. Stack spacing is common to all groups, so small stacks are shorter.
- **Orientation**. Vertical places groups along the bottom. Horizontal places groups on the left. The other axis always shows the original measurement.
- **Spread**. Enter a value from 0 to 0.45 in units of group spacing. The default is 0.25. At zero the result is a strip plot. Artificial spacing carries no measurement information. Dense points and exact coincidences can still overlap. Try smaller markers or a wider or taller chart.
- **Appearance**. Defaults are the Tableau 10 palette, a 5 pt marker, measurement gridlines, and the method name as the title. Sample sizes are optional. Windows starts at 720 × 440 pt. Office starts with a 720 × 440 preview and supports resize and restore. Reset restores the defaults.

Jitter uses Fisher–Yates with the Park–Miller generator, initialized at 104729 plus the zero-based group ordinal, wrapped into its valid seed range. The shuffle depends on group position and size. Centered stacks assigns successive offsets spaced by twice the spread divided by the largest stack size minus one. When all measurements are unique within their groups, all centered-stack offsets are zero.

## Worked examples

1. Download [centered-stacks.csv](../assets/data/jitter-plot/centered-stacks.csv) and put it at **A1**. Select **A1:A8**, use **Group by Column**, **Centered stacks**, **Horizontal**, and spread **0.30**. The four measured 10s appear at group coordinates 0.7, 0.9, 1.1 and 1.3. The two 20s are at 0.9 and 1.1, and 30 is at 1.0. Vertical orientation swaps the axes. For frequency data, enter one row per event, as in this file. [Karina Adcock’s tutorial](https://www.youtube.com/watch?v=kHqCjCZTEQA&t=286s) shows the scatter chart and [centering](https://www.youtube.com/watch?v=kHqCjCZTEQA&t=484s).
2. Download [grouped-long.csv](../assets/data/jitter-plot/grouped-long.csv) and put it at **A1**. Select **A1:A8** as IDs and **B1:B8** as measurements. Select **Group by ID**, **Jitter**, and **Vertical**. The groups are Z (1, 3), A (10, 12, 14), and M (−4, 0) in that order. The [grouped-wide.csv](../assets/data/jitter-plot/grouped-wide.csv) example at **A1:C4** gives the same plot with Group by Column.

## Read and edit the output

The group table lists the group ID, name and retained sample size. The point table gives the original source cell, original value, shift and editable **Chart X** and **Chart Y** coordinates. Points within each group retain source order. The linked ranges contain only that group's observations. Use Excel's **Select Data → Edit** to see a series' X and Y range. Edit one chart coordinate cell to move one marker, then restore its value to recover the original position. Rerun after changing source observations, IDs or options to recompute groups and offsets.

Excel-DNA uses linked group captions when they fit and Excel supports them. If Excel uses the keyed legend, the axis shows integer group IDs. Match each ID to the name in the legend or the group table. A completed output needs no confirmation, including when it uses the keyed legend or you choose Tables only. Office uses these IDs on the editable worksheet chart. Review the linked ranges and drawing size before writing it. Choose **Tables only** when you need the audit.

## Resize, save or export a chart

In Office, use the retained chart controls to change the width or height or restore the default size. The picture puts group names on the axis or includes a numbered key. If the picture does not fit, increase the width or height. You can also run the analysis with fewer groups. The result tables remain available, and you can still inspect an eligible editable worksheet chart. Inspect the destination again after resizing. A worksheet picture requires separate consent when available.

Download the Office picture as SVG, PNG or raster PDF. In Excel-DNA, select the worksheet chart and use [Chart Exporting](../export-chart.md). To preserve the editable chart, save the workbook with its linked point table. Drag the chart border to move the chart on the sheet. To delete only the chart, select its border and press Delete. Keep the point table if you want to retain the editable coordinates and original values.

See also [Violin Plot](violin-plot.md) for a density view of grouped data.

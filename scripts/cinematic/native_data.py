"""在保留原始数值的同时修改原生图表和三线表。"""
from __future__ import annotations

from copy import deepcopy

from common import NS, child, tag


def three_rule_table(shape):
    table = shape.find(".//a:tbl", NS)
    if table is None:
        raise ValueError("三线表选择器必须指向原生表格。")
    props = table.find("a:tblPr", NS)
    if props is not None:
        style = props.find("a:tableStyleId", NS)
        if style is not None:
            props.remove(style)
        for flag in ("firstRow", "lastRow", "firstCol", "lastCol", "bandRow", "bandCol"):
            props.set(flag, "0")
    sides = ("lnL", "lnR", "lnT", "lnB")
    borders = {tag("a:" + side) for side in (*sides, "lnTlToBr", "lnBlToTr")}
    rows = table.findall("a:tr", NS)
    for index, row in enumerate(rows):
        for cell in row.findall("a:tc", NS):
            props = cell.find("a:tcPr", NS)
            if props is None:
                props = child(cell, "a:tcPr")
            for line in list(props):
                if line.tag in borders:
                    props.remove(line)
            for order, side in enumerate(sides):
                line = child(props, "a:" + side)
                props.insert(order, line)
                outer = (index == 0 and side == "lnT") or (index == len(rows) - 1 and side == "lnB")
                # 表头底边由相邻两格共用，分别声明可避免打开后被下方单元格的无边框覆盖。
                header_rule = (index == 0 and side == "lnB") or (index == 1 and side == "lnT")
                if outer or header_rule:
                    line.set("w", "12700" if outer else "6350")
                    child(child(line, "a:solidFill"), "a:srgbClr", val="0F2942")
                else:
                    child(line, "a:noFill")


def value(node, name):
    return node.find("c:" + name, NS).attrib["val"]


def split_axes(plot, secondary):
    if not isinstance(secondary, list) or not secondary or any(type(i) is not int for i in secondary):
        raise ValueError("secondary 须为从 0 开始的系列下标列表。")
    if len(set(secondary)) != len(secondary):
        raise ValueError("secondary 的系列下标须唯一。")
    chart_groups = [node for node in plot if node.find("c:ser", NS) is not None]
    axes = [node for node in plot if node.tag in {tag("c:catAx"), tag("c:valAx"), tag("c:dateAx")}]
    if len(axes) == 4 and len(chart_groups) == 2:
        ordered = sorted({int(value(ser, "order")) for group in chart_groups
                          for ser in group.findall("c:ser", NS)})
        secondary_axes = {value(axis, "axId") for axis in axes
                          if axis.tag == tag("c:valAx") and value(axis, "axPos") == "r"}
        assigned = {ordered.index(int(value(ser, "order"))) for group in chart_groups
                    if any(ref.get("val") in secondary_axes for ref in group.findall("c:axId", NS))
                    for ser in group.findall("c:ser", NS)}
        if len(secondary_axes) == 1 and assigned == set(secondary):
            return
        raise ValueError("现有双轴系列与 secondary 的指定不一致。")
    cat, val = plot.find("c:catAx", NS), plot.find("c:valAx", NS)
    if len(chart_groups) != 1 or len(axes) != 2 or cat is None or val is None:
        raise ValueError("双 Y 轴需要单一分类轴与单一数值轴的折线图、面积图或纵向柱形图。")
    main = chart_groups[0]
    supported = main.tag in {tag("c:lineChart"), tag("c:areaChart")} or (
        main.tag == tag("c:barChart") and value(main, "barDir") == "col")
    series = main.findall("c:ser", NS)
    if not supported or len(secondary) >= len(series) or any(not 0 <= i < len(series) for i in secondary):
        raise ValueError("双 Y 轴须选择至少一个次轴系列，并留下至少一个主轴系列。")
    twin = deepcopy(main)
    for i, (old, new) in enumerate(zip(series, twin.findall("c:ser", NS))):
        if i in secondary:
            main.remove(old)
        else:
            twin.remove(new)
    maximum = max(int(value(axis, "axId")) for axis in axes)
    new_ids = {value(axis, "axId"): str(maximum + i) for i, axis in enumerate((cat, val), 1)}
    for ref in twin.findall("c:axId", NS):
        ref.set("val", new_ids[ref.attrib["val"]])
    main.addnext(twin)
    after = val
    for axis in (cat, val):
        copy = deepcopy(axis)
        for prop in ("axId", "crossAx"):
            copy.find("c:" + prop, NS).set("val", new_ids[value(axis, prop)])
        deleted = copy.find("c:delete", NS)
        if deleted is None:
            deleted = child(copy, "c:delete")
            copy.find("c:axPos", NS).addprevious(deleted)
        deleted.set("val", "1" if axis is cat else "0")
        if axis is val:
            copy.find("c:axPos", NS).set("val", "r")
            cross_at = copy.find("c:crossesAt", NS)
            if cross_at is not None:
                copy.remove(cross_at)
            crosses = copy.find("c:crosses", NS)
            if crosses is None:
                crosses = child(copy, "c:crosses")
                copy.find("c:crossAx", NS).addnext(crosses)
            crosses.set("val", "max")
        for gridlines in [node for node in copy if node.tag in {tag("c:majorGridlines"), tag("c:minorGridlines")}]:
            copy.remove(gridlines)
        after.addnext(copy)
        after = copy


def modify_chart(chart_part, options):
    chart = chart_part._element.find("c:chart", NS)
    if "secondary" in options:
        split_axes(chart.find("c:plotArea", NS), options["secondary"])
    legend = chart.find("c:legend", NS)
    if options.get("hide_legend") and legend is not None:
        chart.remove(legend)

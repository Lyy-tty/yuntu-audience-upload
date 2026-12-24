"""Record observed Yuntu states without identifiers from the source. Export Excel."""
import argparse
import datetime as dt
import json
import re
from pathlib import Path
from prepare import batches, check, load, public, run, save, show

UPLOAD = ("未上传", "同名待核", "提交待核", "已上传", "上传失败", "已复用")
CALC = ("未核实", "待计算", "计算中", "已完成", "已生效", "计算失败")
PORTRAIT = ("未发起", "提交待核", "生成中", "查看画像", "覆盖不足", "不符合条件", "生成失败")
EMPTY = dict(upload=UPLOAD[0], calc=CALC[0], portrait=PORTRAIT[0], audience_id="",
             coverage=None, note="", started=False, updated="")
CONFIRMED = ("已上传", "已复用")


def current(book, key):
    return book.get(key, [EMPTY])[-1]


def record(args, book):
    old = current(book, args.batch)
    state = old.copy()
    for option in ("upload", "calc", "portrait", "audience_id", "note", "coverage"):
        value = getattr(args, option)
        if value is not None:
            state[option] = value
    if args.coverage is not None:
        v = args.coverage
        check(v in ("隐藏", "未显示") or re.fullmatch(r"[0-9]{1,14}", v), "覆盖人数仅记录明确数字、隐藏或未显示。")
        if v.isdigit():
            state["coverage"] = int(v)
    if args.started:
        check(state["portrait"] in ("生成中", "查看画像", "生成失败"), "需有平台响应才能记为本次发起。")
        state["started"] = True
    up, calc, portrait, aid = (state[k] for k in ("upload", "calc", "portrait", "audience_id"))
    check(not state["note"] or public(state["note"]), "备注过长或疑似含个人标识，请脱敏。")
    check(not aid or re.fullmatch(r"[0-9a-zA-Z_-]{1,100}", aid), "只填平台人群包 ID。")
    check(not old["audience_id"] or old["audience_id"] == aid, "该包已有不同 ID，先核对批次。")
    check(not aid or all(k == args.batch or current(book, k)["audience_id"] != aid for k in book),
          "此人群 ID 已归属其他本地批次。")
    check(old["upload"] not in CONFIRMED or up == old["upload"], "已确认的上传记录不能重复提交或改为新增。")
    if up in CONFIRMED:
        check(aid, "请先核实人群 ID，暂未核实用提交待核。")
    else:
        check(calc == "未核实" and portrait == "未发起" and state["coverage"] is None,
              "先核实上传或复用结果再填计算、画像与覆盖。")
    if portrait != "未发起":
        check(calc in ("已完成", "已生效"), "计算未完成，暂不填画像结果。")
    if portrait in ("提交待核", "生成中", "查看画像", "生成失败"):
        check(calc == "已生效", "发起画像前应确认已生效。")
    check(not state["started"] or portrait in ("生成中", "查看画像", "生成失败"), "本次已发起画像，请核对状态。")
    if up in ("同名待核", "上传失败") or calc == "计算失败" or portrait in ("不符合条件", "生成失败"):
        check(state["note"], "请记录脱敏后的原因。")
    state["updated"] = dt.datetime.now().astimezone().isoformat(timespec="seconds")
    book.setdefault(args.batch, []).append(state)


def stats(items, book):
    states = [current(book, key) for key in items]
    def count(k, v):
        return sum(s[k] == v for s in states)
    success = count("upload", "已上传")
    failed = count("upload", "上传失败")
    uncertain = count("upload", "提交待核")
    return {"本地包数": len(items), "总上传包数": success + failed + uncertain,
            "上传成功数": success, "上传失败数": failed, "提交待核数": uncertain,
            "复用数": count("upload", "已复用"), "计算失败数": count("calc", "计算失败"),
            "已发起画像数": count("started", True), "覆盖不足数": count("portrait", "覆盖不足"),
            "待跟进包数": sum(s["upload"] in ("未上传", "同名待核", "提交待核") or
                         (s["upload"] in CONFIRMED and s["calc"] != "计算失败" and
                          s["portrait"] in ("未发起", "提交待核")) for s in states)}


def table(ws, headers, widths, rows):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "B2"
    ws.sheet_properties.tabColor = "146B72"
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    for index, row in enumerate([headers, *rows], 1):
        ws.row_dimensions[index].height = 32 if index == 1 else 46
        for j, value in enumerate(row, 1):
            cell = ws.cell(index, j, value)
            if isinstance(value, str):
                cell.data_type = "s"  # untrusted categories are literal even when prefixed with "="
            elif type(value) is int:
                cell.number_format = "#,##0"
            color = "163D54" if index == 1 else ("EFF6F8" if index % 2 == 0 else "FFFFFF")
            if index > 1 and value in ("上传失败", "计算失败", "生成失败", "待核", "同名待核", "提交待核"):
                color = "FFE1D4"
            elif index > 1 and value in ("已生效", "查看画像", "已上传"):
                color = "DAF3EA"
            cell.fill = PatternFill("solid", fgColor=color)
            cell.font = Font(name="Microsoft YaHei", size=10, bold=index == 1,
                             color="FFFFFF" if index == 1 else "163D54")
            cell.alignment = Alignment(vertical="center", horizontal="right" if type(value) is int else "left", wrap_text=True)
    ws.auto_filter.ref = ws.dimensions


def report(path, info, book, totals):
    import openpyxl
    check(path.suffix.lower() == ".xlsx" and not path.exists(), "请指定新的 .xlsx 清单路径，不能覆盖已有文件。")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "任务概览"
    rows = [("品牌或账号", info["brand"]), ("数据周期", info["period"]),
            ("去重策略", "同分类去重" if info["dedup"] else "保留重复行，另列唯一数"),
            ("统计时间", dt.datetime.now().astimezone().isoformat(timespec="seconds")),
            *totals.items(), ("空或待核分类数", sum(bool(g["reason"]) for g in info["groups"])),
            ("周期外排除行数", info["excluded"]),
            ("上传口径", "按本批不同包统计，含提交待核。已复用单列。上传成功按平台受理并核实 ID 统计，计算失败另列。"),
            ("画像口径", "已发起仅计本次确认触发的包。生成中仍需等待平台产出。隐藏或未显示的覆盖人数不记零。"),
            ("分类口径", "原始量为周期内非空数据行，含日期待核行。有效量为已确认格式的唯一标识数，待核行单列。分包明细仅首批列分类量。"),
            ("覆盖口径", "覆盖人数来自平台，和上传标识条数口径不同。空白表示未核实。")]
    for no, index, reason in info["skipped"]:
        rows.append((f"跳过文件 {no} 表 {index}", reason))
    table(ws, ["指标", "结果与口径"], [26, 86], rows)
    group_rows, detail_rows = [], []
    for g in info["groups"]:
        fmt = " / ".join(filter(None, g["format"] or ["待核实"]))
        common = [g["category"], g["rows"], g["invalid"], g["unique"]]
        group_rows.append(common+[g["pending"], g["duplicates"], g["packed"], len(g["batches"]), fmt, g["reason"]])
        if not g["batches"]:
            detail_rows.append(common+[fmt, None, None, None, None, None, None, "未上传", "未核实", "未发起", None, g["reason"], None])
        for i, b in enumerate(g["batches"]):
            s = current(book, b["key"])
            portrait = "覆盖不足，无法生成画像" if s["portrait"] == "覆盖不足" else s["portrait"]
            detail_rows.append((common if not i else [g["category"], None, None, None])+
                               [fmt, b["key"], b["lines"], b["zip"], b["name"], s["audience_id"], s["coverage"],
                                s["upload"], s["calc"], portrait, "是" if s["started"] else "否", s["note"], s["updated"]])
    fields = ["分类名称", "原始数据量", "无效/缺失量", "去重后有效量"]
    table(wb.create_sheet("分类清洗"), fields + ["待核行数", "重复行数", "打包行数", "包数", "加密类型", "异常原因"],
          [26, 16, 16, 18, 14, 14, 14, 10, 28, 60], group_rows)
    table(wb.create_sheet("人群包明细"), fields + ["加密类型", "本地编号", "本包条数", "ZIP名称", "云图人群包名称", "人群ID",
                                               "平台覆盖人数", "上传状态", "计算状态", "画像生成状态", "本次发起", "异常原因", "最近核验时间"],
          [26, 16, 16, 18, 26, 14, 14, 38, 44, 30, 18, 16, 16, 28, 14, 58, 32], detail_rows)
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("xb") as f:
        wb.save(f)
    checkbook = openpyxl.load_workbook(path, read_only=True, data_only=False)
    try:
        for sheet, data in zip(checkbook, (rows, group_rows, detail_rows), strict=True):
            check(sheet.max_row == len(data)+1, "Excel 行数复核异常。")
            for row, expected in zip(sheet.iter_rows(min_row=2), data, strict=True):
                check(all(c.data_type != "f" and c.value == (None if v == "" else v)
                          for c, v in zip(row, expected, strict=True)), "Excel 内容复核异常。")
    finally:
        checkbook.close()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("run_dir", type=Path)
    modes = parser.add_subparsers(dest="cmd", required=True)
    modes.add_parser("list")
    update = modes.add_parser("set")
    update.add_argument("batch")
    update.add_argument("--upload", choices=UPLOAD)
    update.add_argument("--audience-id")
    update.add_argument("--calc", choices=CALC)
    update.add_argument("--coverage")
    update.add_argument("--portrait", choices=PORTRAIT)
    update.add_argument("--started", action="store_true")
    update.add_argument("--note")
    modes.add_parser("report").add_argument("path", type=Path)
    args = parser.parse_args()
    info = json.loads(load(args.run_dir / "manifest.json"))
    items = batches(info)
    log = args.run_dir / "ledger.json"
    book = json.loads(load(log)) if log.exists() else {}
    check(book.keys() <= items.keys(), "台账编号与批次不符。")
    if args.cmd == "set":
        check(args.batch in items, "本地编号不存在。")
        record(args, book)
        save(log, book)
    elif args.cmd == "list":
        show({"品牌": info["brand"], "周期": info["period"]})
        for g in info["groups"]:
            if g["reason"]:
                show({"分类": g["category"], "原因": g["reason"], "待核": g["pending"]})
            for b in g["batches"]:
                show({k: v for k, v in b.items() if k != "content_sha256"} |
                     {"format": g["format"], **current(book, b["key"])})
    totals = stats(items, book)
    if args.cmd == "report":
        report(args.path, info, book, totals)
    show(totals)


if __name__ == "__main__":
    run(main)

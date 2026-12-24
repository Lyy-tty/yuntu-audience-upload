"""Offline Yuntu inspection, normalization, grouping, ZIP packing and verification."""
import argparse
import csv
import datetime as dt
import hashlib
import itertools
import json
import math
import re
import sqlite3
import sys
import tempfile
import warnings
import zipfile
from collections import Counter
from contextlib import closing
from pathlib import Path

warnings.filterwarnings("ignore", module=r"openpyxl\..*")
PHONE = re.compile(r"1[3-9][0-9]{9}")
IMEI = re.compile(r"[0-9]{15}")
IDFA = re.compile(r"[0-9A-Fa-f]{8}(?:-[0-9A-Fa-f]{4}){3}-[0-9A-Fa-f]{12}")
DIGESTS = {"md5": re.compile(r"[0-9A-Fa-f]{32}"), "sha256": re.compile(r"[0-9A-Fa-f]{64}")}
PRIVATE = re.compile(r"1[3-9][0-9]{9}|[0-9]{15,}|[0-9A-Fa-f]{32,}|"+IDFA.pattern+r"|[^@\s]+@[^@\s]+")
BAD_CELL = object()
HEADER = re.compile(r"手机号(?:码)?|电话(?:号码)?|移动电话|phone|mobile|imei|idfa|caid|oaid|设备号|设备标识|型号|品类|分类|人群类型|产品|日期|时间|md5|sha-?256|明文", re.I)
UNKNOWN = {"", "未知", "名称不明", "不明", "未知分类", "不详", "未分类", "未命名", "null", "nan", "n/a", "none", "-", "缺失"}
ROWS, BYTES = 30_000_000, 1_000_000_000


class Problem(Exception):
    """Message is safe to show. Never include raw cell values."""


def check(condition, message):
    if not condition:
        raise Problem(message)


def run(main):
    try:
        main()
    except Problem as error:
        sys.exit(str(error))
    except UnicodeError:
        sys.exit("编码不匹配。请核对源文件编码，不要忽略解码错误。")
    except Exception as error:
        sys.exit(f"{type(error).__name__}。操作未完成。请检查文件、配置、依赖与可用空间，勿输出原始行。")


def load(path):
    return Path(path).read_text(encoding="utf-8-sig")


def save(path, data):
    path = Path(path)
    tmp = path.with_suffix(".tmp")
    with tmp.open("x", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    tmp.replace(path)


def show(data):
    print(json.dumps(data, ensure_ascii=False))


def clean(value):
    if value is None:
        return ""
    if isinstance(value, float) and math.isfinite(value) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def public(value):
    return (isinstance(value, str) and 0 < len(value.strip()) <= 200
            and not PRIVATE.search(value) and not re.search(r"[\x00-\x1f\x7f]", value)
            and not re.search(r"(?<!\d)1[3-9]\d[ -]\d{4}[ -]\d{4}(?!\d)", value))


def positive(n):
    return type(n) is int and n > 0


def sheets(path, encoding="utf-8-sig", separator=","):
    ext = path.suffix.lower()
    if ext in (".csv", ".tsv"):
        with path.open("r", newline="", encoding=encoding) as f:
            yield csv.reader(f, delimiter="\t" if ext == ".tsv" or separator == "tab" else separator, strict=True)
    elif ext in (".xlsx", ".xlsm"):
        import openpyxl
        with closing(openpyxl.load_workbook(path, read_only=True, data_only=False, keep_links=False)) as book:
            for sheet in book.worksheets:
                sheet.reset_dimensions()
                yield (tuple(BAD_CELL if c.data_type in ("f", "e") else c.value for c in row)
                       for row in sheet.iter_rows())
    elif ext == ".xls":
        try:
            import xlrd
        except ImportError:
            raise Problem("旧版 XLS 需要 xlrd，或先在本机只读转换为新的 XLSX 副本。")
        with xlrd.open_workbook(str(path), on_demand=True) as book:
            for i in range(book.nsheets):
                sheet = book.sheet_by_index(i)
                yield (tuple(BAD_CELL if c.ctype == xlrd.XL_CELL_ERROR else
                             xlrd.xldate_as_datetime(c.value, book.datemode) if c.ctype == xlrd.XL_CELL_DATE
                             else c.value for c in sheet.row(r)) for r in range(sheet.nrows))
                book.unload_sheet(i)
    else:
        raise Problem("仅支持 CSV、TSV、XLSX、XLSM 和 XLS。")


def shape(value):
    if value is BAD_CELL:
        return "公式或错误"
    s = clean(value)
    if not s:
        return "空"
    for name, rx in (("11位手机形态", PHONE), ("15位数字", IMEI), ("UUID", IDFA),
                     ("32位十六进制", DIGESTS["md5"]), ("64位十六进制", DIGESTS["sha256"])):
        if rx.fullmatch(s):
            return name
    return "其他"


def read_header(rows, header):
    check(type(header) is int and header >= 0, "表头行从 1 开始，无表头填 0。")
    if header:
        return next(itertools.islice(rows, header-1, header), ()), rows
    first = next(rows, ())
    return ("",)*len(first), itertools.chain([first], rows)


def inspect(args):
    for index, rows in enumerate(sheets(args.file, args.encoding, args.separator), 1):
        header, rows = read_header(rows, args.header)
        tags = [HEADER.findall(clean(v)) for v in header]
        stats = [Counter() for _ in header]
        n = 0
        for row in rows:
            if not any(clean(c) for c in row):
                continue
            while len(stats) < len(row):
                stats.append(Counter({"空": n}))
                tags.append([])
            n += 1
            for j, stat in enumerate(stats):
                stat[shape(row[j] if j < len(row) else None)] += 1
        show({"表序号": index, "表头后非空行": n,
              "表头疑似数据的列": [j for j, v in enumerate(header, 1) if shape(v) not in ("空", "其他")],
              "列": {i: {"表头关键词": sorted(set(t)), "形态": s}
                    for i, (t, s) in enumerate(zip(tags, stats), 1) if t or s.get("空", 0) != n}})


def policy(conf, sheet):
    kind, src, dst = (sheet.get(k) for k in ("kind", "source", "target"))
    if kind == "phone" and dst in ("plain", "md5", "sha256") and src in ("plain", dst):
        return (kind, dst, ""), None
    if kind in ("imei", "idfa") and dst == "md5" and src in ("plain", "md5"):
        return (kind, dst, ""), None
    if kind == "caid" and src == dst == "as_is":
        version = sheet.get("caid_version")
        if public(version) and version == conf.get("platform_caid_version") and conf.get("caid_pattern"):
            return (kind, dst, version), re.compile(conf["caid_pattern"])
    return None, None


def normalize(value, kind, src, dst, caid):
    if value is BAD_CELL:
        return None, "标识含公式或错误，需核验原值"
    s = clean(value)
    if s.lower() in ("", "-", "null", "none", "n/a", "nan"):
        return None, ""
    if kind == "caid":
        if not isinstance(value, str) or not re.fullmatch(r"[!-~]+", s) or not caid.fullmatch(s):
            return None, "CAID 格式或存储类型待核实"
        return s, ""
    if src in DIGESTS and DIGESTS[src].fullmatch(s):
        if not isinstance(value, str):
            return None, "摘要须以完整文本保存"
        if set(s) == {"0"}:
            return None, ""
        return s.lower(), ""
    if src == "plain":
        if kind == "phone" and PHONE.fullmatch(s):
            pass
        elif kind == "imei" and IMEI.fullmatch(s) and len(set(s)) > 1:
            s = s.lower()
        elif kind == "idfa" and IDFA.fullmatch(s) and s.replace("-", "").strip("0"):
            s = s.upper()
        else:
            if re.fullmatch(r"[+-]?\d+(?:\.\d+)?[Ee][+-]?\d+|\d{11,}\.0+", s):
                return None, "文本科学计数法或小数，核验精度"
            if kind == "idfa" and IDFA.fullmatch(s) or kind == "imei" and IMEI.fullmatch(s):
                return None, ""
            if shape(s) != "其他":
                return None, "发现不同标识或摘要形态"
            return None, ""
        return (s if dst == "plain" else hashlib.new(dst, s.encode("ascii")).hexdigest()), ""
    if shape(s) != "其他":
        return None, "来源与摘要形态不一致"
    return None, ""


def get(row, col):
    return row[col - 1] if col <= len(row) else None


def read_data(conf, base, db):
    groups, skipped = {}, []
    dates = conf.get("range")
    if dates:
        start, end = map(dt.date.fromisoformat, dates)
        check(start <= end, "周期起止顺序错误。")
    excluded = 0

    def group(value):
        label = clean(value)
        if value is BAD_CELL or not label or not public(label) or len(label) > 100:
            label = "（分类缺失）" if not label else "（分类待核）"
        if label not in groups:
            flags = set()
            if label.casefold() in UNKNOWN or label in ("（分类缺失）", "（分类待核）"):
                flags.add("分类名称不明，保留待核")
            groups[label] = dict(category=label, index=len(groups)+1, rows=0, invalid=0, pending=0,
                                 flags=flags, format=None, batches=[])
        return groups[label]

    for category in conf.get("expected", []):
        group(category)
    check(conf.get("files"), "未指定源文件。")
    seen = set()
    for no, file in enumerate(conf["files"], 1):
        path = (base / file["path"]).resolve()
        check(path not in seen, "同一文件不能列两次，请合并其工作表映射。")
        seen.add(path)
        mappings = file["sheets"]
        count = 0
        for count, rows in enumerate(sheets(path, file.get("encoding", "utf-8-sig"), file.get("separator", ",")), 1):
            check(str(count) in mappings, f"文件 {no} 第 {count} 张表未配置。")
            sheet = mappings[str(count)]
            if "skip" in sheet:
                check(public(sheet["skip"]), "请提供脱敏的跳过原因。")
                skipped.append([no, count, sheet["skip"]])
                continue
            header = sheet.get("header", 1)
            title, rows = read_header(rows, header)
            check(("group" in sheet) != ("fixed" in sheet), "每表指定 group 或 fixed 其中之一。")
            fmt, caid = policy(conf, sheet)
            location = f"文件{no}第{count}表"
            if sheet.get("source") in (None, "", "unknown"):
                unresolved = "标识来源未确认，暂停该分类"
            elif sheet.get("kind") == "caid":
                unresolved = "CAID 源版本、页面版本或格式未对齐"
            elif sheet.get("kind") not in ("phone", "imei", "idfa"):
                unresolved = "原始标识类型未确认"
            else:
                unresolved = "源格式与目标格式未确认或不兼容"
            columns = [sheet[k] for k in ("group", "id", "date") if k in sheet]
            check((not fmt or "id" in sheet) and all(positive(c) and c <= len(title) for c in columns)
                  and len(set(columns)) == len(columns), f"文件 {no} 第 {count} 张表列号缺失、越界或重复。")
            if header and "id" in sheet:
                check(shape(get(title, sheet["id"])) in ("空", "其他"),
                      f"文件 {no} 第 {count} 张表的标识列标题疑似数据，请核对表头。无表头用 header=0。")
            check(bool(dates) == ("date" in sheet), "使用 range 时每张数据表均需指定 date 列，反之亦然。")
            if "fixed" in sheet:
                group(sheet["fixed"])
            for row in rows:
                if not any(clean(c) for c in row):
                    continue
                label = get(row, sheet["group"]) if "group" in sheet else sheet["fixed"]
                if dates:
                    value = get(row, sheet["date"])
                    try:
                        day = value if isinstance(value, dt.date) else dt.datetime.strptime(clean(value), sheet.get("date_format", "%Y-%m-%d"))
                        if isinstance(day, dt.datetime):
                            day = day.date()
                    except ValueError:
                        g = group(label)
                        g["rows"] += 1
                        g["pending"] += 1
                        g["flags"].add(location + "日期缺失或格式不明")
                        continue
                    if day < start or day > end:
                        excluded += 1
                        continue
                g = group(label)
                g["rows"] += 1
                if "id" in sheet and not clean(get(row, sheet["id"])):
                    g["invalid"] += 1
                    continue
                if not fmt:
                    g["pending"] += 1
                    g["flags"].add(location + unresolved)
                    continue
                if not g["format"]:
                    g["format"] = fmt
                if fmt != g["format"]:
                    g["pending"] += 1
                    g["flags"].add(location + "与同分类其他表的上传类型不同，禁止混包")
                    continue
                val, issue = normalize(get(row, sheet["id"]), fmt[0], sheet["source"], fmt[1], caid)
                if issue:
                    g["pending"] += 1
                    g["flags"].add(location + issue)
                elif val is None:
                    g["invalid"] += 1
                else:
                    db.execute("INSERT INTO ids(g,v,n) VALUES (?,?,1) ON CONFLICT(g,v) DO UPDATE SET n=n+1",
                               (g["index"], val))
        check(count and count == len(mappings), f"文件 {no} 实际工作表数量与配置不一致。")
    return list(groups.values()), skipped, excluded


def archive(path, lines):
    h = hashlib.sha256()
    count = 0
    with zipfile.ZipFile(path, "x", zipfile.ZIP_DEFLATED, compresslevel=5) as z:
        with z.open("data.txt", "w") as out:
            for line in lines:
                h.update(line)
                out.write(line)
                count += 1
    return {"lines": count, "content_sha256": h.hexdigest(), "bytes": path.stat().st_size}


def split_bytes(tmp, path, info, limit):
    if info["bytes"] <= limit:
        yield path, info
        return
    check(info["lines"] >= 2, "单条 ZIP 已超过字节上限，请核对页面限制。")
    with zipfile.ZipFile(path) as z, z.open("data.txt") as src:
        half = info["lines"] // 2
        for length in (half, info["lines"] - half):
            part = tmp / (path.stem + "s.zip")
            child = archive(part, itertools.islice(src, length))
            check(child["lines"] == length, "分包行数异常。")
            yield from split_bytes(tmp, part, child, limit)
    path.unlink()


def stream(db, group_id, dedup):
    for value, n in db.execute("SELECT v,n FROM ids WHERE g=? ORDER BY v", (group_id,)):
        yield from itertools.repeat((value + "\n").encode("ascii"), 1 if dedup else n)


def verify(root, manifest, group, batch):
    path = root / batch["zip"]
    check(path.parent == root and path.suffix == ".zip" and path.is_file() and not path.is_symlink(), "上传文件路径异常。")
    check(path.stat().st_size == batch["bytes"] <= manifest["max_bytes"], "压缩包大小变化或超限。")
    kind, target, _ = group["format"]
    pattern = re.compile(manifest["caid_pattern"]) if kind == "caid" else DIGESTS.get(target, PHONE)
    n, h = 0, hashlib.sha256()
    with zipfile.ZipFile(path) as z:
        check(z.namelist() == ["data.txt"], "ZIP 须仅含一个 data.txt。")
        with z.open("data.txt") as data:
            for line in data:
                check(line.endswith(b"\n") and pattern.fullmatch(line[:-1].decode("ascii"))
                      and re.fullmatch(rb"[!-~]+", line[:-1]), "TXT 编码或标识格式不符。")
                h.update(line)
                n += 1
    check(0 < n == batch["lines"] <= manifest["max_rows"] and h.hexdigest() == batch["content_sha256"],
          "ZIP 行数或内容校验不通过。")


def pack(db, tmp, root, info, conf):
    names = set()
    serial = 0
    for g in info["groups"]:
        n, total = db.execute("SELECT COUNT(*),COALESCE(SUM(n),0) FROM ids WHERE g=?", (g["index"],)).fetchone()
        check(g["rows"] == total + g["invalid"] + g["pending"], "清洗统计不平衡。")
        g.update(unique=n, duplicates=total-n, packed=0)
        if not n and not g["pending"]:
            g["flags"].add("空分类，无有效标识")
        g["reason"] = "；".join(sorted(g.pop("flags")))
        if g["reason"]:
            continue
        expected = n if info["dedup"] else total
        lines = stream(db, g["index"], info["dedup"])
        while g["packed"] < expected:
            path = tmp / "chunk.zip"
            chunk = archive(path, itertools.islice(lines, info["max_rows"]))
            check(chunk["lines"], "分包提前结束。")
            for part, batch in split_bytes(tmp, path, chunk, info["max_bytes"]):
                serial += 1
                key = f"P{serial:05d}"
                label = re.sub(r'[^\w.-]', "_", g["category"])[:36].strip("._") or "group"
                filename = f"{key}_{label}.zip"
                part.rename(root / filename)
                batch.update(key=key, zip=filename)
                verify(root, info, g, batch)
                g["batches"].append(batch)
                g["packed"] += batch["lines"]
        check(g["packed"] == expected and next(lines, None) is None, "分类打包行数不一致。")
        base = conf.get("template", "{period}_{category}_一方")
        check(isinstance(base, str) and "{category}" in base, "命名模板需包含 {category}。")
        name = base.replace("{period}", info["period"]).replace("{category}", g["category"])
        for i, batch in enumerate(g["batches"], 1):
            batch["name"] = name if len(g["batches"]) == 1 else f"{name}_{i:03d}"
            check(public(batch["name"]) and batch["name"].casefold() not in names, "人群包名称冲突、过长或包含疑似标识。")
            names.add(batch["name"].casefold())


def build(args):
    conf = json.loads(load(args.config))
    check(all(public(conf.get(k)) for k in ("brand", "period")), "提供不含个人标识的品牌和周期。")
    info = dict(brand=conf["brand"], period=conf["period"], dedup=conf.get("dedup", True),
                max_rows=conf.get("max_rows", ROWS), max_bytes=conf.get("max_bytes", BYTES),
                caid_pattern=conf.get("caid_pattern"))
    check(isinstance(info["dedup"], bool) and positive(info["max_rows"]) and positive(info["max_bytes"]),
          "dedup 须为布尔值，两项上限须为正整数。")
    root = args.run_dir.resolve()
    check(not root.exists(), "请给新批次使用不存在的工作目录。已建批次请先核对台账。")
    root.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=root.parent) as t:
        tmp = Path(t)
        out = tmp / "checked"
        out.mkdir()
        with closing(sqlite3.connect(tmp / "work.db")) as db:
            db.execute("PRAGMA journal_mode=OFF")
            db.execute("PRAGMA synchronous=OFF")
            db.execute("CREATE TABLE ids(g INTEGER,v TEXT,n INTEGER,PRIMARY KEY(g,v)) WITHOUT ROWID")
            info["groups"], info["skipped"], info["excluded"] = read_data(conf, args.config.parent, db)
            db.commit()
            pack(db, tmp, out, info, conf)
        save(out / "manifest.json", info)
        out.rename(root)
    show({"分类数": len(info["groups"]), "空或待核分类": sum(bool(g["reason"]) for g in info["groups"]),
          "本地校验包数": sum(len(g["batches"]) for g in info["groups"]),
          "打包行数": sum(g["packed"] for g in info["groups"]), "周期外行数": info["excluded"]})


def batches(manifest):
    return {b["key"]: (g, b) for g in manifest["groups"] for b in g["batches"]}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    modes = parser.add_subparsers(dest="cmd", required=True)
    scan = modes.add_parser("inspect")
    scan.add_argument("file", type=Path)
    scan.add_argument("--header", type=int, default=1)
    scan.add_argument("--encoding", default="utf-8-sig")
    scan.add_argument("--separator", default=",")
    build_cmd = modes.add_parser("build")
    build_cmd.add_argument("config", type=Path)
    build_cmd.add_argument("run_dir", type=Path)
    validate = modes.add_parser("verify")
    validate.add_argument("run_dir", type=Path)
    validate.add_argument("--batch")
    args = parser.parse_args()
    if args.cmd == "inspect":
        inspect(args)
    elif args.cmd == "build":
        build(args)
    else:
        info = json.loads(load(args.run_dir / "manifest.json"))
        packages = batches(info)
        keys = [args.batch] if args.batch else packages
        for key in keys:
            check(key in packages, "未找到本地包编号。")
            verify(args.run_dir, info, *packages[key])
        show({"通过校验": len(keys)})


if __name__ == "__main__":
    run(main)

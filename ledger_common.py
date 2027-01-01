"""台账整理的公共读取、对照、里程和油成本计算。

台账、线路里程、司机信息默认从飞书 Base 读取。
任务列表和加油记录仍从 输入/ 读取。
Mileage、第三方价由 Base 公式计算，脚本不再写入。
油成本：加油记录里同一司机两次加油之间的任务，按里程分摊该次加油金额。
最后一次加油之后的任务，按该司机已算出的每英里油费估算。
"""
import datetime
import json
import os
import re
import subprocess
import sys
import time
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = Path(__file__).parent
INPUT_DIR = HERE / "输入"
OUTPUT_DIR = HERE / "输出"
LOG_DIR = HERE / "日志"
CACHE_DIR = HERE / "_cache"
LEDGER_CSV = INPUT_DIR / "中南自营支线成本台账_自营11-12月成本.csv"
TASK_XLSX = INPUT_DIR / "taskArrivalTaskList.xlsx"
ATTEND_XLSX = INPUT_DIR / "考勤记录.xlsx"
FILTER_CSV = INPUT_DIR / "GOFO_支线当前筛选.csv"
MILEAGE_CSV = INPUT_DIR / "中南自营支线成本台账_线路里程.csv"
DRIVER_CSV = INPUT_DIR / "中南自营支线成本台账_司机信息.csv"
FUEL_GLOBS = ("export-*.csv", "Export_*.csv")
SHARED_COL = "是否公用车"
FUEL_MERGE_MINUTES = 20
LEDGER_TZ = "America/New_York"

BASE_TOKEN = "GOtTbZK4XahxFusiIblj86CdpUg"
LEDGER_TABLE = "tbltsBaOlwwcCRJY"
MILEAGE_TABLE = "tbl1TRSMAo0spt6h"
DRIVER_TABLE = "tbl4vzbp0clTHoYJ"
ATTEND_TABLE = "tbl51FHje6j3w6Fy"
ATTEND_COLS = ["考勤日期", "工号", "信息表全名", "时长总计"]
LARK_CLI = "lark-cli.cmd"
RUN_LOG = LOG_DIR / "运行.log"
BASE_TABLE_NAMES = {
    LEDGER_TABLE: "11-12月",
    MILEAGE_TABLE: "线路里程",
    DRIVER_TABLE: "司机信息",
    ATTEND_TABLE: "考勤",
}
_run_log_ready = False
_progress = None


def start_run_log():
    global _run_log_ready
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    RUN_LOG.write_text("", encoding="utf-8")
    _run_log_ready = True


def log(msg):
    now = datetime.datetime.now().strftime("%H:%M:%S")
    line = f"[{now}] {msg}"
    if _progress is not None:
        _progress.clear()
        _progress.label = msg
    print(line, flush=True)
    if _run_log_ready:
        with RUN_LOG.open("a", encoding="utf-8") as stream:
            stream.write(line + "\n")
    if _progress is not None:
        _progress.draw()


class Progress:
    def __init__(self, total, width=28):
        self.total = max(int(total), 1)
        self.done = 0
        self.width = width
        self.label = "准备中"
        self.active = True
        self.tty = sys.stdout.isatty()

    def start(self, label="准备中"):
        global _progress
        _progress = self
        self.label = label
        self.draw()

    def step(self, label=None):
        self.done = min(self.done + 1, self.total)
        if label:
            self.label = label
        if self.tty:
            self.draw()
        else:
            log(f"进度 {self.percent()}%  {self.label}")

    def percent(self):
        return int(self.done * 100 / self.total)

    def bar_text(self):
        filled = int(self.width * self.done / self.total)
        bar = "#" * filled + "-" * (self.width - filled)
        return f"[{bar}] {self.percent():3d}%  {self.label}"

    def clear(self):
        if self.tty and self.active:
            sys.stdout.write("\r" + " " * 100 + "\r")
            sys.stdout.flush()

    def draw(self):
        if not self.active or not self.tty:
            return
        sys.stdout.write("\r" + self.bar_text().ljust(100))
        sys.stdout.flush()

    def finish(self, label="完成"):
        self.done = self.total
        self.label = label
        self.draw()
        if self.tty and self.active:
            sys.stdout.write("\n")
            sys.stdout.flush()
        self.close()

    def fail(self, label="失败"):
        self.label = label
        self.draw()
        if self.tty and self.active:
            sys.stdout.write("\n")
            sys.stdout.flush()
        self.close()

    def close(self):
        global _progress
        self.active = False
        if _progress is self:
            _progress = None


LEDGER_FIELDS = [
    "任务编码",
    "全名",
    "实际发车时间",
    "车型名称",
    "始发地",
    "目的地",
    "发车性质",
    "装车总票数",
    "装车箱数",
    "油成本",
    "油成本(New)",
]
SELECT_FIELDS = {"车型名称", "始发地", "目的地", "发车性质", "出发地", "到达地"}

EXCLUDE_TASK_NAME = "PDK.H-ATL.H(20:00)"
EXCLUDE_DRIVERS = {"Troy Orwin Grandison"}
EXCLUDE_PLATES = {"GOFOTROY", "GOFOTROY1"}

DRIVERS = [
    "Johnson Alonzo Lee",
    "Bobby Lewins Nunn",
    "Courtenay Octavius Hunter",
    "Daniel Allen Beringer",
    "Darien Montae Thompson",
    "Israel Arpon La Rosa",
    "Jaronte Treron Grier",
    "Jeremiah Edwardo Dunn",
    "Jerrod Cesare Wynter",
    "Breonte J Thomas",
    "Quatico Doshane Lasasha Williams",
    "William Apenela Malila",
]
PLATE_OVERRIDES = {
    "CLT02": "Johnson Alonzo Lee",
    "CLT01": "Quatico Doshane Lasasha Williams",
    "GOFOJOEL": "Breonte J Thomas",
    "GOFOJOEL2": "Breonte J Thomas",
    "RYDER2": "Darien Montae Thompson",
}
NAME_ALIASES = {
    "JERIMIAH": "Jeremiah Edwardo Dunn",
    "JAMES": "Breonte J Thomas",
    "JOEL": "Breonte J Thomas",
}
FUEL_DRIVER_MAP = {
    "Darien Thompson": "Darien Montae Thompson",
    "Jaronte Grier": "Jaronte Treron Grier",
    "Bobby Nunn": "Bobby Lewins Nunn",
    "Breonte Thomas": "Breonte J Thomas",
    "Jerrod Wynter": "Jerrod Cesare Wynter",
    "Jeremiah Dunn": "Jeremiah Edwardo Dunn",
    "Daniel  Allen  Beringer": "Daniel Allen Beringer",
    "Daniel Allen Beringer": "Daniel Allen Beringer",
    "ISRAEL ARPON LA ROSA  ROSA": "Israel Arpon La Rosa",
    "Alonzo Johnson": "Johnson Alonzo Lee",
    "William. a Malila": "William Apenela Malila",
    "Quatico Williams": "Quatico Doshane Lasasha Williams",
    "Courtenay Octavius Hunter  MS062228": "Courtenay Octavius Hunter",
    "Courtenay Octavius Hunter": "Courtenay Octavius Hunter",
}

# 台账列 <- 任务列表列。全名由车牌匹配后写入。
DIRECT_MAP = {
    "车型名称": "车型名称",
    "始发地": "始发地",
    "目的地": "目的地",
    "装车箱数": "装车箱数",
    "装车总票数": "装车总票数",
}
COMPARE_COLS = ["全名", "实际发车时间", "发车性质", "油成本(New)", *DIRECT_MAP]
FILLABLE_COLS = [
    "全名",
    "实际发车时间",
    "车型名称",
    "始发地",
    "目的地",
    "发车性质",
    "装车总票数",
    "装车箱数",
    "油成本(New)",
]
NEW_ROW_COLS = ["任务编码", *FILLABLE_COLS]
FORMULA_COLS = {"Mileage", "第三方价", "工号", "Lark账号", "线路"}
LEDGER_PASTE_VIEW = "维护用"
ATTEND_PASTE_VIEW = "Grid"
LEDGER_PASTE_COLS = [
    "任务编码",
    "Lark账号",
    "全名",
    "工号",
    "车型名称",
    "实际发车时间",
    "始发地",
    "目的地",
    "发车性质",
    "装车总票数",
    "装车箱数",
    "第三方价",
    "第三方价众数",
    "diff",
    "Mileage",
    "油成本",
    "油成本(New)",
    "车辆成本",
    "车辆成本(New)",
    "diff1",
    "司机成本",
    "司机成本(New)",
    "diff2",
    "装载率",
    "单趟成本",
    "单票成本",
    "装卸次数",
    "已省",
    "日跑单量",
    "线路",
    "是否近7天",
    "在运行线路数",
    "发车周",
    "发车日期",
    "Parent items",
]
LEDGER_WRITE_COLS = {"任务编码", *FILLABLE_COLS}
ATTEND_PASTE_COLS = ["信息表全名", "工号", "考勤日期", "时长总计", "Lark账号"]
ATTEND_WRITE_COLS = {"信息表全名", "工号", "考勤日期", "时长总计"}
WRITE_MANIFEST = OUTPUT_DIR / "写入清单.json"
WRITE_CHECK_CSV = LOG_DIR / "写入核对.csv"
INTERVENE_CSV = LOG_DIR / "人工介入.csv"
INTERVENE_XLSX = OUTPUT_DIR / "人工介入.xlsx"
INTERVENE_COLS = [
    "来源",
    "考勤日期",
    "工号",
    "信息表全名",
    "文件时长",
    "Base时长",
    "动作",
]
WRITE_BATCH_JSON = CACHE_DIR / "write_batch.json"
WRITE_BATCH_SIZE = 200
LEDGER_SELECT_COLS = {"车型名称", "始发地", "目的地", "发车性质"}
LEDGER_NUMBER_COLS = {"装车箱数", "装车总票数", "油成本(New)"}


def is_excluded_driver(driver=None, plate=None):
    plate_key = norm_text(plate)
    if plate_key and plate_key.upper() in EXCLUDE_PLATES:
        return True
    return norm_text(driver) in EXCLUDE_DRIVERS


def driver_from_plate(plate, names=None):
    if not isinstance(plate, str):
        return None
    p = plate.strip().upper()
    if p in PLATE_OVERRIDES:
        return PLATE_OVERRIDES[p]
    key = re.sub(r"^GOFO", "", p)
    key = re.sub(r"\d+$", "", key)
    if not key:
        return None
    if key in NAME_ALIASES:
        return NAME_ALIASES[key]
    for name in names or DRIVERS:
        parts = name.upper().split()
        if not parts:
            continue
        if key == parts[0] or key == parts[0] + parts[-1]:
            return name
    return None


def parse_time(s):
    if s is None or (isinstance(s, float) and pd.isna(s)):
        return None
    if isinstance(s, pd.Timestamp):
        t = None if pd.isna(s) else s
    elif not isinstance(s, str) or not s.strip():
        return None
    else:
        text = re.sub(r"\s*\(.*?\)\s*$", "", s.strip())
        t = pd.to_datetime(text, errors="coerce")
        if pd.isna(t):
            return None
    if t is None:
        return None
    if getattr(t, "tzinfo", None) is not None:
        t = t.tz_convert(LEDGER_TZ).tz_localize(None)
    return t


def parse_fee(s):
    if s is None or (isinstance(s, float) and pd.isna(s)):
        return None
    if isinstance(s, (int, float)) and not isinstance(s, bool):
        val = float(s)
        return int(val) if val.is_integer() else val
    if not isinstance(s, str):
        s = str(s)
    cleaned = s.strip().replace("$", "").replace(",", "")
    if not cleaned or cleaned.lower() == "nan":
        return None
    try:
        val = float(cleaned)
        return int(val) if val.is_integer() else val
    except ValueError:
        return cleaned


def is_blank(v):
    if v is None:
        return True
    if isinstance(v, float) and pd.isna(v):
        return True
    if isinstance(v, str) and not v.strip():
        return True
    try:
        if pd.isna(v):
            return True
    except (TypeError, ValueError):
        pass
    return False


def norm_text(v):
    if is_blank(v):
        return None
    return str(v).strip()


def norm_num(v):
    if is_blank(v):
        return None
    try:
        n = float(str(v).strip().replace(",", "").replace("%", ""))
    except ValueError:
        return str(v).strip()
    if n.is_integer():
        return int(n)
    return n


def norm_nature(v):
    s = norm_text(v)
    if s == "串点":
        return "往返"
    return s


def time_key(v):
    t = parse_time(v) if not isinstance(v, pd.Timestamp) else (None if pd.isna(v) else v)
    if t is None:
        return None
    return t.strftime("%Y/%m/%d %H:%M")


def fee_key(v):
    n = parse_fee(v) if not isinstance(v, (int, float)) or isinstance(v, bool) else v
    if n is None or (isinstance(n, float) and pd.isna(n)):
        return None
    if isinstance(n, (int, float)):
        return float(n)
    return n


def format_fee(v):
    fee = parse_fee(v)
    if fee is None:
        return ""
    if isinstance(fee, float) and fee.is_integer():
        return str(int(fee))
    return str(fee)


def format_time(v):
    key = time_key(v)
    return "" if key is None else key


def route_path(route):
    s = norm_text(route)
    if not s:
        return None
    return re.sub(r"\(.*?\)\s*$", "", s)


def pick_mode_fee(df):
    """同一组非自营费用：取众数；并列时取最近一趟。"""
    if df is None or df.empty:
        return None
    fees = df["fee"].dropna()
    if fees.empty:
        return None
    counts = fees.value_counts()
    top = counts.max()
    tied = set(counts[counts == top].index)
    latest = df[df["fee"].isin(tied)].sort_values("MT").iloc[-1]["fee"]
    return parse_fee(latest)


def build_third_party_table(branch_filter):
    df = branch_filter.copy()
    df["MT"] = df["MT"].map(norm_text)
    df["线路"] = df["线路"].map(norm_text)
    df["车型"] = df["车型"].map(norm_text)
    df["承运商"] = df["承运商"].map(norm_text)
    df["fee"] = df["费用"].map(parse_fee)
    df["path"] = df["线路"].map(route_path)
    tp = df[(df["承运商"].notna()) & (df["承运商"] != "自营") & df["fee"].notna() & df["线路"].notna()].copy()
    by_mt = {}
    for rec in df.to_dict("records"):
        mt = rec.get("MT")
        if mt and mt not in by_mt:
            by_mt[mt] = rec
    return tp, by_mt


def lookup_third_party_fee(tp, route, vehicle):
    """非自营参考价：同线路同车型众数；没有同车型时再忽略时刻，仍要求同车型。"""
    route = norm_text(route)
    vehicle = norm_text(vehicle)
    if tp.empty or not route:
        return None

    def first_hit(frames):
        for frame in frames:
            fee = pick_mode_fee(frame)
            if fee is not None:
                return fee
        return None

    same_route = tp[tp["线路"] == route]
    same_route_veh = same_route[same_route["车型"] == vehicle] if vehicle else same_route
    path = route_path(route)
    same_path = tp[tp["path"] == path] if path else tp.iloc[0:0]
    same_path_veh = same_path[same_path["车型"] == vehicle] if vehicle else same_path

    if vehicle:
        return first_hit([same_route_veh, same_path_veh])
    return first_hit([same_route, same_path])


def third_party_fee_for_task(tp, by_mt, task):
    code = norm_text(task.get("任务编码"))
    route = norm_text(task.get("任务名称"))
    vehicle = norm_text(task.get("车型名称"))
    rec = by_mt.get(code)
    if rec:
        route = norm_text(rec.get("线路")) or route
        vehicle = norm_text(rec.get("车型")) or vehicle
    return lookup_third_party_fee(tp, route, vehicle)


def route_from_ledger(row):
    orig = norm_text(row.get("始发地"))
    dest = norm_text(row.get("目的地"))
    nature = norm_text(row.get("发车性质"))
    if not orig or not dest:
        return ""
    if nature in ("往返", "串点"):
        return f"{orig}-{dest}-{orig}"
    return f"{orig}-{dest}"


def task_for_ledger_row(code, ledger_row, tasks, filter_by_mt):
    task = {
        "任务编码": code,
        "任务名称": "",
        "车型名称": norm_text(ledger_row.get("车型名称")) or "",
        "实际发车时间": ledger_row.get("实际发车时间"),
        "发车性质": ledger_row.get("发车性质"),
        "始发地": ledger_row.get("始发地"),
        "目的地": ledger_row.get("目的地"),
        "装车箱数": ledger_row.get("装车箱数"),
        "装车总票数": ledger_row.get("装车总票数"),
    }
    src = tasks.get(code)
    if src:
        task.update(src)
        return task
    rec = filter_by_mt.get(code)
    if rec and norm_text(rec.get("线路")):
        task["任务名称"] = norm_text(rec.get("线路"))
        task["车型名称"] = norm_text(rec.get("车型")) or task["车型名称"]
        return task
    task["任务名称"] = route_from_ledger(ledger_row)
    return task


def load_ledger(path=LEDGER_CSV):
    ledger = pd.read_csv(path, dtype=str)
    cols = ensure_shared_col(ledger.columns.tolist())
    if SHARED_COL not in ledger.columns:
        ledger[SHARED_COL] = None
    return ledger, cols


def load_tasks(path=TASK_XLSX):
    tasks = pd.read_excel(path)
    by_code = {}
    for rec in tasks.to_dict("records"):
        code = norm_text(rec.get("任务编码"))
        if code and code not in by_code:
            by_code[code] = rec
    return tasks, by_code


def load_filter(path=FILTER_CSV):
    branch_filter = pd.read_csv(path, dtype=str)
    return build_third_party_table(branch_filter)


def parse_shared(v):
    """把共用车标记收成 是/否；空值保持空。"""
    if is_blank(v):
        return None
    if isinstance(v, bool):
        return "是" if v else "否"
    s = str(v).strip().lower()
    if s in ("是", "true", "1", "yes", "y", "勾选"):
        return "是"
    if s in ("否", "false", "0", "no", "n", "未勾选"):
        return "否"
    return None


def ensure_shared_col(cols):
    cols = list(cols)
    if SHARED_COL not in cols:
        if "车型名称" in cols:
            cols.insert(cols.index("车型名称") + 1, SHARED_COL)
        else:
            cols.append(SHARED_COL)
    return cols


def load_driver_share(path=DRIVER_CSV):
    """读取司机信息，返回按工号、按全名查找的共用车默认值。"""
    if not path.exists():
        raise FileNotFoundError(
            f"找不到司机信息 {path.name}。请把含 全名、工号、共用车 的导出放到 输入/"
        )
    df = pd.read_csv(path, dtype=str)
    by_id = {}
    by_name = {}
    for rec in df.to_dict("records"):
        flag = parse_shared(rec.get("共用车"))
        emp_id = norm_text(rec.get("工号"))
        name = norm_text(rec.get("全名"))
        if emp_id and emp_id not in by_id:
            by_id[emp_id] = flag
        if name and name not in by_name:
            by_name[name] = flag
    return by_id, by_name


def shared_default(by_id, by_name, emp_id=None, name=None):
    emp_id = norm_text(emp_id)
    name = norm_text(name)
    if emp_id and emp_id in by_id:
        return by_id[emp_id]
    if name and name in by_name:
        return by_name[name]
    return None


def map_fuel_driver(v, names=None):
    name = norm_text(v)
    if not name:
        return None
    collapsed = " ".join(name.split())
    if name in FUEL_DRIVER_MAP:
        return FUEL_DRIVER_MAP[name]
    if collapsed in FUEL_DRIVER_MAP:
        return FUEL_DRIVER_MAP[collapsed]
    pool = list(names or []) + list(DRIVERS)
    if collapsed in pool:
        return collapsed
    last = collapsed.split()[-1].upper() if collapsed.split() else ""
    hits = [n for n in pool if n and n.split()[-1].upper() == last]
    if len(set(hits)) == 1:
        return hits[0]
    return None


def ensure_output_dir():
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    return OUTPUT_DIR


def find_fuel_csv():
    files = []
    for pattern in FUEL_GLOBS:
        files.extend(INPUT_DIR.glob(pattern))
    files = sorted(set(files), key=lambda p: p.stat().st_mtime)
    return files[-1] if files else None


def load_fuel_fills(path=None, names=None):
    path = Path(path) if path else find_fuel_csv()
    if path is None or not path.exists():
        return pd.DataFrame(columns=["driver", "dt", "amount"])
    fuel = pd.read_csv(path)
    fuel["amount"] = fuel["Amount"].map(parse_fee)
    fuel["dt"] = pd.to_datetime(fuel["Transaction Date (GMT)"], errors="coerce")
    fuel["driver"] = fuel["Driver Name"].map(lambda v: map_fuel_driver(v, names))
    fuel = fuel[(fuel["Status"] != "Declined") & fuel["driver"].notna() & fuel["dt"].notna() & fuel["amount"].notna()]
    fuel = fuel.sort_values(["driver", "dt"])
    fills = []
    current = None
    for rec in fuel.to_dict("records"):
        if (
            current is None
            or rec["driver"] != current["driver"]
            or (rec["dt"] - current["last_dt"]).total_seconds() > FUEL_MERGE_MINUTES * 60
        ):
            if current is not None:
                fills.append({"driver": current["driver"], "dt": current["dt"], "amount": current["amount"]})
            current = {
                "driver": rec["driver"],
                "dt": rec["dt"],
                "last_dt": rec["dt"],
                "amount": float(rec["amount"]),
            }
        else:
            current["amount"] += float(rec["amount"])
            current["last_dt"] = rec["dt"]
    if current is not None:
        fills.append({"driver": current["driver"], "dt": current["dt"], "amount": current["amount"]})
    return pd.DataFrame(fills)


def first_select(value):
    if isinstance(value, list) and value:
        item = value[0]
        if isinstance(item, dict):
            return item.get("name") or item.get("text")
        return item
    return value


def flatten_record(rec):
    out = dict(rec)
    for key, value in rec.items():
        if key in SELECT_FIELDS or isinstance(value, list):
            flat = first_select(value)
            if not isinstance(flat, (dict, list)):
                out[key] = flat
    return out


def run_lark(args):
    env = os.environ.copy()
    env["LARKSUITE_CLI_BRAND"] = "feishu"
    proc = subprocess.run(
        [LARK_CLI, *args],
        cwd=HERE,
        capture_output=True,
        text=True,
        encoding="utf-8",
        env=env,
    )
    if proc.returncode != 0:
        raise RuntimeError(proc.stdout + proc.stderr)
    return proc


def load_visible_fields(table_id, view_name, fallback):
    try:
        proc = run_lark(
            [
                "base",
                "+view-get-visible-fields",
                "--base-token",
                BASE_TOKEN,
                "--table-id",
                table_id,
                "--view-id",
                view_name,
                "--as",
                "user",
            ]
        )
        payload = json.loads(proc.stdout)
        fields = payload.get("data", {}).get("visible_fields") or []
        fields = [norm_text(name) for name in fields if norm_text(name)]
        if fields:
            log(f"已读取「{view_name}」可见列 {len(fields)} 个")
            return fields
    except Exception as exc:
        log(f"读取「{view_name}」可见列失败，改用默认列顺序：{exc}")
    return list(fallback)


def align_paste_rows(rows, paste_cols, write_cols):
    aligned = []
    for row in rows:
        aligned.append({col: row.get(col) if col in write_cols else None for col in paste_cols})
    return aligned


def export_base_table(table_id, filename, field_names):
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    rel = f"_cache/{filename}"
    args = [
        "base",
        "+record-list",
        "--base-token",
        BASE_TOKEN,
        "--table-id",
        table_id,
        "--format",
        "ndjson",
        "--output",
        f"./{rel}",
        "--overwrite",
        "--as",
        "user",
        "--limit",
        "2000",
    ]
    for name in field_names:
        args.extend(["--field-id", name])
    table_name = BASE_TABLE_NAMES.get(table_id, table_id)
    log(f"正在从 Base 读取「{table_name}」")
    run_lark(args)
    path = CACHE_DIR / filename
    rows = []
    with path.open(encoding="utf-8") as stream:
        for line in stream:
            if line.strip():
                rows.append(flatten_record(json.loads(line)))
    manifest_path = CACHE_DIR / filename.replace(".ndjson", ".manifest.json")
    if manifest_path.exists():
        manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
        if manifest.get("has_more"):
            raise RuntimeError(f"{table_id} 超过 2000 行，需要分页读取")
    log(f"已读取「{table_name}」{len(rows)} 行")
    return rows


def load_ledger_from_base():
    rows = export_base_table(LEDGER_TABLE, "ledger.ndjson", LEDGER_FIELDS)
    ledger = pd.DataFrame(rows)
    if ledger.empty:
        ledger = pd.DataFrame(columns=LEDGER_FIELDS)
    for col in LEDGER_FIELDS:
        if col not in ledger.columns:
            ledger[col] = None
    ledger["_sort_time"] = ledger["实际发车时间"].map(lambda v: time_key(v) or "")
    ledger["_sort_code"] = ledger["任务编码"].map(lambda v: norm_text(v) or "")
    ledger = ledger.sort_values(["_sort_time", "_sort_code"], kind="mergesort").drop(
        columns=["_sort_time", "_sort_code"]
    ).reset_index(drop=True)
    return ledger, list(LEDGER_FIELDS)


def load_mileage_from_base():
    rows = export_base_table(
        MILEAGE_TABLE,
        "mileage.ndjson",
        ["出发地", "到达地", "发车性质", "里程"],
    )
    return mileage_lookup_from_records(rows)


def attend_date(v):
    if is_blank(v):
        return None
    t = v if isinstance(v, pd.Timestamp) else parse_time(str(v) if not isinstance(v, str) else v)
    if t is None:
        parsed = pd.to_datetime(v, errors="coerce")
        if pd.isna(parsed):
            return None
        t = parsed
    return t.strftime("%Y-%m-%d")


def attend_hours(v):
    n = norm_num(v)
    return n if isinstance(n, (int, float)) else None


def is_abnormal_hours(hours):
    if hours is None or hours == "":
        return True
    try:
        return float(hours) <= 0
    except (TypeError, ValueError):
        return True


def find_attend_xlsx():
    if ATTEND_XLSX.exists():
        return ATTEND_XLSX
    files = sorted(INPUT_DIR.glob("考勤*.xlsx"), key=lambda p: p.stat().st_mtime)
    return files[-1] if files else None


def load_attendance_file(path=None):
    path = Path(path) if path else find_attend_xlsx()
    if path is None or not path.exists():
        raise FileNotFoundError("找不到考勤文件。请把 考勤记录.xlsx 放到 输入/")
    df = pd.read_excel(path, sheet_name="考勤")
    rows = []
    seen = set()
    for rec in df.to_dict("records"):
        emp_id = norm_text(rec.get("工号"))
        day = attend_date(rec.get("考勤日期"))
        hours = attend_hours(rec.get("时长总计"))
        name = norm_text(rec.get("姓名"))
        if not emp_id or not day:
            continue
        key = (emp_id, day)
        if key in seen:
            continue
        seen.add(key)
        rows.append(
            {
                "考勤日期": day,
                "工号": emp_id,
                "信息表全名": name,
                "时长总计": hours,
            }
        )
    return rows


def load_attendance_from_base():
    raw = export_base_table(
        ATTEND_TABLE,
        "attend.ndjson",
        ["考勤日期", "工号", "信息表全名", "时长总计"],
    )
    by_key = {}
    for rec in raw:
        emp_id = norm_text(rec.get("工号"))
        day = attend_date(rec.get("考勤日期"))
        if not emp_id or not day:
            continue
        by_key[(emp_id, day)] = {
            "record_id": rec.get("record_id"),
            "考勤日期": day,
            "工号": emp_id,
            "信息表全名": norm_text(rec.get("信息表全名")),
            "时长总计": attend_hours(rec.get("时长总计")),
        }
    return by_key


def diff_attendance(file_rows, base_by_key):
    new_rows = []
    diffs = []
    n_same = 0
    for rec in file_rows:
        key = (rec["工号"], rec["考勤日期"])
        old = base_by_key.get(key)
        if old is None:
            new_rows.append(rec)
            continue
        old_hours = old.get("时长总计")
        new_hours = rec.get("时长总计")
        if old_hours == new_hours or (
            isinstance(old_hours, (int, float))
            and isinstance(new_hours, (int, float))
            and float(old_hours) == float(new_hours)
        ):
            n_same += 1
            continue
        diffs.append(
            {
                "考勤日期": rec["考勤日期"],
                "工号": rec["工号"],
                "信息表全名": rec.get("信息表全名") or old.get("信息表全名"),
                "Base时长": old_hours,
                "文件时长": new_hours,
                "动作": "只报告，不覆盖",
            }
        )
    return new_rows, diffs, n_same


def collect_attend_interventions(file_rows, base_by_key):
    alerts = []
    seen = set()
    file_dates = {rec.get("考勤日期") for rec in file_rows if rec.get("考勤日期")}
    for rec in file_rows:
        hours = rec.get("时长总计")
        if not is_abnormal_hours(hours):
            continue
        key = (rec.get("工号"), rec.get("考勤日期"))
        seen.add(key)
        old = base_by_key.get(key)
        if old is None:
            action = "新考勤时长为0或空，未写入，需人工确认"
        else:
            action = "考勤时长为0或空，需人工确认，不覆盖"
        alerts.append(
            {
                "来源": "考勤文件",
                "考勤日期": rec.get("考勤日期"),
                "工号": rec.get("工号"),
                "信息表全名": rec.get("信息表全名") or (old or {}).get("信息表全名"),
                "文件时长": hours,
                "Base时长": None if old is None else old.get("时长总计"),
                "动作": action,
            }
        )
    for key, old in base_by_key.items():
        if key in seen:
            continue
        day = old.get("考勤日期")
        if day not in file_dates:
            continue
        if not is_abnormal_hours(old.get("时长总计")):
            continue
        alerts.append(
            {
                "来源": "Base考勤",
                "考勤日期": day,
                "工号": old.get("工号"),
                "信息表全名": old.get("信息表全名"),
                "文件时长": None,
                "Base时长": old.get("时长总计"),
                "动作": "Base里已有0或空时长，需人工确认",
            }
        )
    alerts.sort(key=lambda row: (row.get("考勤日期") or "", row.get("工号") or ""))
    return alerts


def write_attend_interventions(alerts):
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    pd.DataFrame(alerts, columns=INTERVENE_COLS).to_csv(
        INTERVENE_CSV, index=False, encoding="utf-8-sig"
    )
    write_ledger_xlsx(INTERVENE_XLSX, INTERVENE_COLS, alerts)
    return INTERVENE_XLSX


def print_attend_interventions(alerts):
    print("", flush=True)
    print("======== 需要人工介入 ========", flush=True)
    if not alerts:
        print("本次没有发现 0 小时或空时长的考勤。", flush=True)
        print("==============================", flush=True)
        return
    print(
        f"发现 {len(alerts)} 条考勤时长异常（0 或空）。这些必须人工确认，不会自动写入或覆盖。",
        flush=True,
    )
    print(f"明细：输出/{INTERVENE_XLSX.name}", flush=True)
    for row in alerts:
        hours = row.get("文件时长")
        if hours is None:
            hours = row.get("Base时长")
        print(
            f"- {row.get('考勤日期')}  {row.get('工号')}  {row.get('信息表全名')}  "
            f"时长 {hours}  {row.get('动作')}",
            flush=True,
        )
    print("==============================", flush=True)


def load_drivers_from_base():
    rows = export_base_table(DRIVER_TABLE, "drivers.ndjson", ["全名", "工号", "共用车"])
    names = []
    by_id = {}
    by_name = {}
    for rec in rows:
        name = norm_text(rec.get("全名"))
        emp_id = norm_text(rec.get("工号"))
        flag = parse_shared(rec.get("共用车"))
        if name and name not in names:
            names.append(name)
        if emp_id and emp_id not in by_id:
            by_id[emp_id] = flag
        if name and name not in by_name:
            by_name[name] = flag
    return names, by_id, by_name


def mileage_lookup_from_records(records):
    lookup = {}
    for rec in records:
        orig = norm_text(first_select(rec.get("出发地")))
        dest = norm_text(first_select(rec.get("到达地")))
        nature = norm_text(first_select(rec.get("发车性质")))
        miles = rec.get("里程")
        if miles is None:
            miles = rec.get("里程(mi)")
        miles = norm_num(miles)
        if not orig or not dest or not nature or not isinstance(miles, (int, float)):
            continue
        lookup[(orig, dest, nature)] = float(miles)
        if nature == "单程":
            lookup[(orig, dest, "单边")] = float(miles)
        if nature == "串点":
            lookup.setdefault((orig, dest, "往返"), float(miles))
    return lookup


def load_mileage_table(path=MILEAGE_CSV):
    lookup = {}
    if path is None or not Path(path).exists():
        return lookup
    table = pd.read_csv(path, dtype=str)
    return mileage_lookup_from_records(table.to_dict("records"))


def mileage_for_route(orig, dest, nature, lookup=None):
    lookup = load_mileage_table() if lookup is None else lookup
    return lookup_route_miles(lookup, orig, dest, nature)


def lookup_route_miles(lookup, orig, dest, nature):
    orig = norm_text(orig)
    dest = norm_text(dest)
    nature = norm_nature(nature)
    if not orig or not dest or not nature:
        return None
    miles = lookup.get((orig, dest, nature))
    if miles is None and nature == "往返":
        miles = lookup.get((orig, dest, "串点"))
    if miles is None and nature == "单边":
        miles = lookup.get((orig, dest, "单程"))
    return miles


def _tasks_by_code(tasks_df):
    by_code = {}
    if tasks_df is None or tasks_df.empty:
        return by_code
    for rec in tasks_df.to_dict("records"):
        code = norm_text(rec.get("任务编码"))
        if code and code not in by_code:
            by_code[code] = rec
    return by_code


def build_fuel_tasks(ledger, tasks_df, mileage_lookup=None, driver_names=None):
    rows = []
    existing = ledger_codes(ledger)
    mileage_lookup = load_mileage_table() if mileage_lookup is None else mileage_lookup
    tasks_by_code = _tasks_by_code(tasks_df)
    for i, rec in ledger.iterrows():
        driver = norm_text(rec.get("全名"))
        src = tasks_by_code.get(norm_text(rec.get("任务编码")))
        dt = parse_time(rec.get("实际发车时间"))
        if not driver or dt is None:
            continue
        orig = norm_text(src.get("始发地")) if src else None
        dest = norm_text(src.get("目的地")) if src else None
        nature = src.get("发车性质") if src else None
        miles = lookup_route_miles(
            mileage_lookup,
            orig or rec.get("始发地"),
            dest or rec.get("目的地"),
            nature or rec.get("发车性质"),
        )
        if miles is None:
            miles = norm_num(rec.get("Mileage"))
        rows.append(
            {
                "key": ("ledger", i),
                "driver": driver,
                "dt": dt,
                "miles": float(miles) if isinstance(miles, (int, float)) else 0.0,
            }
        )
    if tasks_df is None or tasks_df.empty:
        return rows
    for rec in tasks_df.to_dict("records"):
        code = norm_text(rec.get("任务编码"))
        name = norm_text(rec.get("任务名称"))
        if not code or code in existing or name == EXCLUDE_TASK_NAME:
            continue
        driver = driver_from_plate(rec.get("车牌号"), driver_names)
        if is_excluded_driver(driver, rec.get("车牌号")):
            continue
        dt = parse_time(rec.get("实际发车时间"))
        if not driver or dt is None:
            continue
        miles = lookup_route_miles(
            mileage_lookup,
            rec.get("始发地"),
            rec.get("目的地"),
            rec.get("发车性质"),
        )
        rows.append(
            {
                "key": ("task", code),
                "driver": driver,
                "dt": dt,
                "miles": float(miles) if isinstance(miles, (int, float)) else 0.0,
            }
        )
    return rows


def _split_amount(amount, miles_list):
    n = len(miles_list)
    if n == 0:
        return []
    total = sum(max(m, 0.0) for m in miles_list)
    if total <= 0:
        shares = [amount / n] * n
    else:
        shares = [amount * max(m, 0.0) / total for m in miles_list]
    rounded = [round(s, 2) for s in shares]
    drift = round(amount - sum(rounded), 2)
    rounded[-1] = round(rounded[-1] + drift, 2)
    return rounded


def allocate_fuel_costs(ledger, tasks_df, fills=None, mileage_lookup=None, driver_names=None):
    """同一司机两次加油之间的任务，按里程分摊后一次加油金额。

    最后一次加油之后的任务还没有对应加油记录，按该司机已分摊任务的每英里油费估算，
    避免提交台账时油成本空白。之后若补上加油记录，重跑会改成实际分摊。
    """
    fills = load_fuel_fills(names=driver_names) if fills is None else fills
    tasks = build_fuel_tasks(ledger, tasks_df, mileage_lookup, driver_names)
    costs = {}
    if fills is None or fills.empty:
        return costs
    for driver, fgroup in fills.groupby("driver"):
        driver_tasks = sorted((t for t in tasks if t["driver"] == driver), key=lambda t: t["dt"])
        if not driver_tasks:
            continue
        # 台账开始前的加油对应更早的任务，不结转到本期
        fgroup = fgroup[fgroup["dt"] >= driver_tasks[0]["dt"]]
        carry = 0.0
        prev = pd.Timestamp("1900-01-01")
        allocated_miles = 0.0
        allocated_amount = 0.0
        for rec in fgroup.sort_values("dt").itertuples(index=False):
            window = [t for t in driver_tasks if prev < t["dt"] <= rec.dt]
            amount = float(rec.amount) + carry
            if not window:
                carry = amount
                prev = rec.dt
                continue
            carry = 0.0
            shares = _split_amount(amount, [t["miles"] for t in window])
            for task, share in zip(window, shares):
                costs[task["key"]] = share
                allocated_miles += max(task["miles"], 0.0)
                allocated_amount += share
            prev = rec.dt
        pending = [t for t in driver_tasks if t["key"] not in costs]
        if not pending:
            continue
        if allocated_miles > 0:
            rate = allocated_amount / allocated_miles
            for task in pending:
                costs[task["key"]] = round(rate * max(task["miles"], 0.0), 2)
        elif not fgroup.empty:
            estimate = float(fgroup["amount"].median())
            shares = _split_amount(estimate, [t["miles"] for t in pending])
            for task, share in zip(pending, shares):
                costs[task["key"]] = share
    return costs


def fuel_cost_for_ledger_row(costs, row_index):
    return costs.get(("ledger", row_index))


def fuel_cost_for_new_task(costs, code):
    return costs.get(("task", norm_text(code)))


def ledger_codes(ledger):
    return {norm_text(v) for v in ledger["任务编码"] if norm_text(v)}


def task_snapshot(task, fee=None, mileage_lookup=None):
    snap = {
        "任务编码": norm_text(task.get("任务编码")),
        "全名": norm_text(task.get("全名")),
        "实际发车时间": parse_time(task.get("实际发车时间")),
        "发车性质": norm_nature(task.get("发车性质")),
        "第三方价": fee,
    }
    for ledger_col, task_col in DIRECT_MAP.items():
        snap[ledger_col] = task.get(task_col)
    snap["Mileage"] = mileage_for_route(
        snap.get("始发地"),
        snap.get("目的地"),
        snap.get("发车性质"),
        mileage_lookup,
    )
    return snap


def field_equal(col, ledger_val, task_val):
    if col == "实际发车时间":
        return time_key(ledger_val) == time_key(task_val)
    if col in ("装车箱数", "装车总票数", "Mileage"):
        return norm_num(ledger_val) == norm_num(task_val)
    if col == "发车性质":
        return norm_nature(ledger_val) == norm_nature(task_val)
    if col in ("第三方价", "油成本", "油成本(New)"):
        return fee_key(ledger_val) == fee_key(task_val)
    return norm_text(ledger_val) == norm_text(task_val)


def diff_fields(ledger_row, snap):
    """源数据有值，且与台账空值或不一致时，返回要写入的列。"""
    changed = {}
    actions = {}
    for col in COMPARE_COLS:
        new_val = snap.get(col)
        if is_blank(new_val):
            continue
        old_val = None if ledger_row is None else ledger_row.get(col)
        if field_equal(col, old_val, new_val):
            continue
        changed[col] = new_val
        actions[col] = "补全" if is_blank(old_val) else "覆盖"
    return changed, actions


def display_value(col, v):
    if is_blank(v):
        return ""
    if col == "实际发车时间":
        return format_time(v)
    if col in ("第三方价", "油成本", "油成本(New)"):
        return format_fee(v)
    if col in ("装车箱数", "装车总票数", "Mileage"):
        n = norm_num(v)
        return "" if n is None else str(n)
    if col == "发车性质":
        return norm_nature(v) or ""
    if col == SHARED_COL:
        return parse_shared(v) or ""
    return norm_text(v) or ""


def excel_value(col, v):
    if is_blank(v):
        return None
    if col in ("装车箱数", "装车总票数", "Mileage"):
        return norm_num(v)
    if col == "实际发车时间":
        t = v if isinstance(v, pd.Timestamp) else parse_time(v)
        if t is None:
            return None
        return t.to_pydatetime() if isinstance(t, pd.Timestamp) else t
    if col in ("第三方价", "油成本", "油成本(New)"):
        return parse_fee(v) if not isinstance(v, (int, float)) or isinstance(v, bool) else v
    if col == SHARED_COL:
        return parse_shared(v)
    if isinstance(v, pd.Timestamp):
        return v.to_pydatetime()
    return v


def csv_value(col, v):
    if is_blank(v):
        return ""
    if col == "实际发车时间":
        return format_time(v)
    if col in ("第三方价", "油成本", "油成本(New)"):
        return format_fee(v)
    if col in ("装车箱数", "装车总票数", "Mileage"):
        n = norm_num(v)
        return "" if n is None else n
    if col == "发车性质":
        return norm_nature(v) or ""
    if isinstance(v, pd.Timestamp):
        return format_time(v)
    return v


def write_ledger_xlsx(path, cols, rows):
    wb = Workbook()
    ws = wb.active
    ws.title = "台账"
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    head_fill = PatternFill("solid", fgColor="D9E1F2")

    ws.append(cols)
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = head_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    time_col = cols.index("实际发车时间") + 1 if "实际发车时间" in cols else None
    fee_col = cols.index("第三方价") + 1 if "第三方价" in cols else None
    oil_col = cols.index("油成本") + 1 if "油成本" in cols else None
    oil_new_col = cols.index("油成本(New)") + 1 if "油成本(New)" in cols else None
    mile_col = cols.index("Mileage") + 1 if "Mileage" in cols else None

    for i, row_vals in enumerate(rows):
        r = i + 2
        vals = [excel_value(c, row_vals.get(c)) for c in cols]
        for c_idx, v in enumerate(vals, 1):
            ws.cell(r, c_idx).value = v
        for cell in ws[r]:
            cell.border = border
        if time_col and ws.cell(r, time_col).value is not None:
            ws.cell(r, time_col).number_format = "yyyy/mm/dd hh:mm"
        if fee_col and isinstance(ws.cell(r, fee_col).value, float):
            ws.cell(r, fee_col).number_format = "0.00"
        if oil_col and isinstance(ws.cell(r, oil_col).value, float):
            ws.cell(r, oil_col).number_format = "0.00"
        if oil_new_col and isinstance(ws.cell(r, oil_new_col).value, float):
            ws.cell(r, oil_new_col).number_format = "0.00"
        if mile_col and isinstance(ws.cell(r, mile_col).value, float):
            ws.cell(r, mile_col).number_format = "0.00"

    widths = {"任务编码": 18, "实际发车时间": 17, "全名": 30}
    for i, c in enumerate(cols, 1):
        ws.column_dimensions[get_column_letter(i)].width = widths.get(c, max(10, len(c) * 2 + 2))
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(path)


def write_paste_tsv(path, cols, rows):
    lines = ["\t".join(cols)]
    for row in rows:
        vals = []
        for col in cols:
            vals.append(str(csv_value(col, row.get(col))).replace("\t", " ").replace("\n", " "))
        lines.append("\t".join(vals))
    path.write_text("\n".join(lines) + "\n", encoding="utf-8-sig")


def json_ready_value(col, v):
    if is_blank(v):
        return None
    if col == "实际发车时间":
        return format_time(v) or None
    if col in LEDGER_NUMBER_COLS or col == "时长总计":
        n = parse_fee(v) if col in ("油成本(New)", "时长总计") else norm_num(v)
        return None if n is None or isinstance(n, str) else n
    if col == "发车性质":
        return norm_nature(v)
    return norm_text(v) if not isinstance(v, (int, float)) else v


def save_write_manifest(cols, new_rows, fill_rows, attend_new):
    payload = {
        "generated_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "cols": list(cols),
        "new_tasks": [
            {col: json_ready_value(col, row.get(col)) for col in ["任务编码", *cols]}
            for row in new_rows
        ],
        "fills": [
            {
                "任务编码": norm_text(row.get("任务编码")),
                "fields": {
                    col: json_ready_value(col, row.get(col))
                    for col in cols
                    if not is_blank(row.get(col))
                },
            }
            for row in fill_rows
        ],
        "attend_new": [
            {
                col: json_ready_value(col, row.get(col))
                for col in ["信息表全名", "工号", "考勤日期", "时长总计"]
            }
            for row in attend_new
        ],
    }
    WRITE_MANIFEST.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    log(f"已写入 输出/{WRITE_MANIFEST.name}")
    return payload


def load_write_manifest():
    if not WRITE_MANIFEST.exists():
        raise FileNotFoundError("找不到 输出/写入清单.json。请先运行 py 跑台账.py 生成输出。")
    payload = json.loads(WRITE_MANIFEST.read_text(encoding="utf-8"))
    log(
        f"已读取写入清单：新增任务 {len(payload.get('new_tasks') or [])}，"
        f"补空 {len(payload.get('fills') or [])}，"
        f"新增考勤 {len(payload.get('attend_new') or [])}"
    )
    return payload


def load_select_options(table_id):
    proc = run_lark(
        [
            "base",
            "+field-list",
            "--base-token",
            BASE_TOKEN,
            "--table-id",
            table_id,
            "--as",
            "user",
        ]
    )
    payload = json.loads(proc.stdout)
    options = {}
    for field in payload.get("data", {}).get("fields") or []:
        name = norm_text(field.get("name"))
        if field.get("type") == "select" and name:
            options[name] = {norm_text(item.get("name")) for item in field.get("options") or []}
    return options


def write_cell_value(col, v):
    ready = json_ready_value(col, v)
    if ready is None:
        return None
    if col in LEDGER_SELECT_COLS:
        return [ready]
    if col == "实际发车时间":
        parsed = parse_time(ready)
        return None if parsed is None else parsed.strftime("%Y-%m-%d %H:%M")
    return ready


def run_lark_json(args):
    proc = run_lark(args)
    try:
        payload = json.loads(proc.stdout)
    except json.JSONDecodeError as exc:
        raise RuntimeError(proc.stdout + proc.stderr) from exc
    if payload.get("ok") is False:
        raise RuntimeError(proc.stdout + proc.stderr)
    return payload


def write_batch_file(payload):
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    WRITE_BATCH_JSON.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
    return "@./_cache/write_batch.json"


def batch_create_records(table_id, records):
    created = 0
    for start in range(0, len(records), WRITE_BATCH_SIZE):
        chunk = records[start : start + WRITE_BATCH_SIZE]
        json_arg = write_batch_file({"create_records": chunk})
        log(f"正在新增 {BASE_TABLE_NAMES.get(table_id, table_id)} {start + 1}-{start + len(chunk)} / {len(records)}")
        run_lark_json(
            [
                "base",
                "+record-batch-create",
                "--base-token",
                BASE_TOKEN,
                "--table-id",
                table_id,
                "--json",
                json_arg,
                "--as",
                "user",
            ]
        )
        created += len(chunk)
    return created


def batch_update_records(table_id, updates):
    items = list(updates.items())
    updated = 0
    for start in range(0, len(items), WRITE_BATCH_SIZE):
        chunk = dict(items[start : start + WRITE_BATCH_SIZE])
        json_arg = write_batch_file({"update_records": chunk})
        log(f"正在更新 {BASE_TABLE_NAMES.get(table_id, table_id)} {start + 1}-{start + len(chunk)} / {len(items)}")
        run_lark_json(
            [
                "base",
                "+record-batch-update",
                "--base-token",
                BASE_TOKEN,
                "--table-id",
                table_id,
                "--json",
                json_arg,
                "--as",
                "user",
            ]
        )
        updated += len(chunk)
    return updated


def index_ledger_by_code(ledger):
    by_code = {}
    duplicates = set()
    for rec in ledger.to_dict("records"):
        code = norm_text(rec.get("任务编码"))
        if not code:
            continue
        if code in by_code:
            duplicates.add(code)
        by_code[code] = rec
    return by_code, duplicates


def values_match(col, expected, actual):
    if col == "实际发车时间":
        return time_key(expected) == time_key(actual)
    if col in LEDGER_NUMBER_COLS or col == "时长总计":
        left = fee_key(expected) if col in ("油成本(New)", "时长总计") else norm_num(expected)
        right = fee_key(actual) if col in ("油成本(New)", "时长总计") else norm_num(actual)
        if isinstance(left, (int, float)) and isinstance(right, (int, float)):
            return abs(float(left) - float(right)) < 0.001
        return left == right
    if col == "发车性质":
        return norm_nature(expected) == norm_nature(actual)
    return norm_text(expected) == norm_text(actual)


def reload_after_write():
    time.sleep(2)
    ledger, _ = load_ledger_from_base()
    attend = load_attendance_from_base()
    return ledger, attend

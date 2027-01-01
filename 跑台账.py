"""从 Base 拉台账，先加新任务，再补空值，并核对考勤，输出可复制粘贴的表。

输入/ 目前只需要：
    taskArrivalTaskList.xlsx
    Export_*.csv 或 export-*.csv   加油记录
    考勤记录.xlsx

台账、线路里程、司机信息、考勤从飞书 Base 读取。
Mileage、第三方价由 Base 公式计算，脚本不写这两列。
已有值不覆盖，只补空。是否公用车若 Base 没有该列则跳过。
考勤按工号+考勤日期对照：只输出 Base 没有的新行；已有日期若时长不同，只写差异，不覆盖。

用法：
    py 跑台账.py
    py 跑台账.py --list-cols
    py 跑台账.py --cols 全名,装车箱数,油成本(New)
    py 跑台账.py --write-base
"""
import argparse

import pandas as pd

import ledger_common as lc

NEW_XLSX = lc.OUTPUT_DIR / "新增任务_粘贴.xlsx"
NEW_TSV = lc.OUTPUT_DIR / "新增任务_粘贴.tsv"
FILL_XLSX = lc.OUTPUT_DIR / "补空_粘贴.xlsx"
FILL_TSV = lc.OUTPUT_DIR / "补空_粘贴.tsv"
FILL_CSV = lc.LOG_DIR / "补空明细.csv"
SKIPPED_CSV = lc.LOG_DIR / "未导入的行.csv"
ATTEND_XLSX = lc.OUTPUT_DIR / "考勤_新增_粘贴.xlsx"
ATTEND_TSV = lc.OUTPUT_DIR / "考勤_新增_粘贴.tsv"
ATTEND_DIFF_CSV = lc.LOG_DIR / "考勤差异.csv"
PASTE_NOTE = lc.OUTPUT_DIR / "粘贴说明.txt"
INTERVENE_XLSX = lc.INTERVENE_XLSX


def parse_cols(text):
    if not text or text.strip().lower() in ("all", "全部"):
        return list(lc.FILLABLE_COLS)
    cols = []
    for raw in text.replace("，", ",").split(","):
        name = raw.strip()
        if not name:
            continue
        if name in lc.FORMULA_COLS or name in ("第三方价", "Mileage"):
            raise SystemExit(f"{name} 由 Base 公式计算，不能选来写入")
        if name not in lc.FILLABLE_COLS:
            raise SystemExit(f"不能计算列 {name}。可选：{', '.join(lc.FILLABLE_COLS)}")
        if name not in cols:
            cols.append(name)
    if not cols:
        raise SystemExit("至少选一列")
    return cols


def paste_note(cols, n_new, n_fill, n_attend_new, n_attend_diff, n_intervene=0):
    col_text = "、".join(cols)
    return "\n".join(
        [
            "粘贴说明",
            "",
            "这次脚本没有直接改 Base，结果都在 输出/，可以复制粘贴。",
            "",
            "1. 新增任务",
            f"   打开 输出/{NEW_XLSX.name} 或 {NEW_TSV.name}。",
            "   列顺序已按 11-12月 表「维护用」视图排好。不粘贴的列是空的。",
            "   只复制数据行，不要复制表头。",
            "   在「维护用」视图最后一条下面，点第一列空单元格，整行粘贴。",
            "   不要用「车管填」视图，那个视图有筛选。",
            "",
            "2. 补空",
            f"   打开 输出/{FILL_XLSX.name}。列顺序同样按「维护用」视图排好。",
            "   用任务编码在 Base 里找到该行，只把有值的格子贴进去。",
            "   空白格子表示这次不改，不要整行贴回已有记录。",
            f"   明细在 日志/{FILL_CSV.name}。",
            "",
            "3. 考勤",
            f"   打开 输出/{ATTEND_XLSX.name} 或 {ATTEND_TSV.name}。",
            "   列顺序已按「考勤」表 Grid 视图排好：信息表全名、工号、考勤日期、时长总计、Lark账号。",
            "   Lark账号是空的。只复制数据行，不要复制表头。",
            "   在考勤表末尾第一列空单元格整行粘贴。",
            "   已有工号+日期如果时长不同，只记在 日志/考勤差异.csv，不要按差异去覆盖 Base。",
            "",
            f"本次计算列：{col_text}",
            f"新增任务 {n_new} 行，补空 {n_fill} 处。",
            f"新增考勤 {n_attend_new} 行，时长差异 {n_attend_diff} 处。",
            f"需要人工介入 {n_intervene} 条。详见 输出/{INTERVENE_XLSX.name}。",
            "   0 小时或空时长的考勤不会自动写入，必须人工确认。",
            "",
            "如果改用脚本写入 Base：",
            "   先确认这次输出，再运行 py 跑台账.py --write-base。",
            "   写入后不要再把同一批输出粘贴一遍。",
            "   核对结果在 日志/写入核对.csv。",
            "",
        ]
    )


def add_check(rows, kind, key, col, expected, actual, result, note=""):
    rows.append(
        {
            "类型": kind,
            "键": key,
            "列名": col,
            "期望": "" if expected is None else expected,
            "实际": "" if actual is None else actual,
            "结果": result,
            "说明": note,
        }
    )


def write_base():
    lc.ensure_output_dir()
    lc.start_run_log()
    progress = lc.Progress(7)
    progress.start("读取写入清单")
    lc.log("这次按上次计算输出写入 Base，写完会读回核对。")
    checks = []
    try:
        manifest = lc.load_write_manifest()
        progress.step("读取台账")
        ledger, _ = lc.load_ledger_from_base()
        by_code, duplicates = lc.index_ledger_by_code(ledger)
        if duplicates:
            raise RuntimeError(f"台账里有重复任务编码，先处理后再写入：{', '.join(sorted(duplicates)[:10])}")
        progress.step("读取考勤")
        attend_base = lc.load_attendance_from_base()
        select_options = lc.load_select_options(lc.LEDGER_TABLE)

        new_records = []
        for row in manifest.get("new_tasks") or []:
            code = lc.norm_text(row.get("任务编码"))
            if not code:
                add_check(checks, "新增任务", "", "任务编码", "", "", "跳过", "任务编码为空")
                continue
            if code in by_code:
                add_check(checks, "新增任务", code, "任务编码", code, code, "已存在", "Base 已有该任务，不再新增")
                continue
            bad_select = []
            record = {}
            for col in ["任务编码", *(manifest.get("cols") or lc.FILLABLE_COLS)]:
                value = lc.write_cell_value(col, row.get(col))
                if value is None:
                    continue
                if col in lc.LEDGER_SELECT_COLS:
                    option = value[0]
                    allowed = select_options.get(col) or set()
                    if option not in allowed:
                        bad_select.append(f"{col}={option}")
                record[col] = value
            if bad_select:
                add_check(
                    checks,
                    "新增任务",
                    code,
                    "选项",
                    "、".join(bad_select),
                    "",
                    "跳过",
                    "选项不在 Base 字段里，未写入",
                )
                continue
            new_records.append(record)

        fill_updates = {}
        for item in manifest.get("fills") or []:
            code = lc.norm_text(item.get("任务编码"))
            rec = by_code.get(code)
            if rec is None:
                add_check(checks, "补空", code, "", "", "", "跳过", "台账找不到该任务编码")
                continue
            record_id = rec.get("record_id")
            if not record_id:
                add_check(checks, "补空", code, "", "", "", "跳过", "找不到 record_id")
                continue
            changed = {}
            for col, expected in (item.get("fields") or {}).items():
                if not lc.is_blank(rec.get(col)):
                    add_check(
                        checks,
                        "补空",
                        code,
                        col,
                        expected,
                        lc.display_value(col, rec.get(col)),
                        "跳过",
                        "格子已有值，不覆盖",
                    )
                    continue
                value = lc.write_cell_value(col, expected)
                if value is None:
                    continue
                if col in lc.LEDGER_SELECT_COLS:
                    option = value[0]
                    allowed = select_options.get(col) or set()
                    if option not in allowed:
                        add_check(checks, "补空", code, col, option, "", "跳过", "选项不在 Base 字段里")
                        continue
                changed[col] = value
            if changed:
                fill_updates[record_id] = changed

        attend_records = []
        for row in manifest.get("attend_new") or []:
            emp_id = lc.norm_text(row.get("工号"))
            day = lc.attend_date(row.get("考勤日期"))
            key = f"{emp_id} {day}"
            if not emp_id or not day:
                add_check(checks, "新增考勤", key, "", "", "", "跳过", "工号或日期为空")
                continue
            if (emp_id, day) in attend_base:
                add_check(checks, "新增考勤", key, "", "", "", "已存在", "Base 已有该工号+日期，不再新增")
                continue
            if lc.is_abnormal_hours(row.get("时长总计")):
                add_check(
                    checks,
                    "新增考勤",
                    key,
                    "时长总计",
                    row.get("时长总计"),
                    "",
                    "跳过",
                    "时长为0或空，需人工介入，未写入",
                )
                continue
            record = {}
            for col in ["信息表全名", "工号", "考勤日期", "时长总计"]:
                value = lc.write_cell_value(col, row.get(col) if col != "考勤日期" else day)
                if value is not None:
                    record[col] = value
            attend_records.append(record)

        lc.log(
            f"准备写入：新增任务 {len(new_records)}，补空 {len(fill_updates)} 行，新增考勤 {len(attend_records)}"
        )
        progress.step("写入新任务")
        if new_records:
            lc.batch_create_records(lc.LEDGER_TABLE, new_records)
        else:
            lc.log("没有需要新增的任务")
        progress.step("写入补空")
        if fill_updates:
            lc.batch_update_records(lc.LEDGER_TABLE, fill_updates)
        else:
            lc.log("没有需要补空的格子")
        progress.step("写入考勤")
        if attend_records:
            lc.batch_create_records(lc.ATTEND_TABLE, attend_records)
        else:
            lc.log("没有需要新增的考勤")

        progress.step("读回核对")
        ledger_after, attend_after = lc.reload_after_write()
        after_by_code, _ = lc.index_ledger_by_code(ledger_after)

        n_new_ok = n_fill_ok = n_attend_ok = 0
        n_fail = 0
        for row in manifest.get("new_tasks") or []:
            code = lc.norm_text(row.get("任务编码"))
            rec = after_by_code.get(code)
            if rec is None:
                add_check(checks, "核对新增任务", code, "任务编码", code, "", "失败", "读回后仍找不到")
                n_fail += 1
                continue
            row_ok = True
            for col in ["任务编码", *(manifest.get("cols") or lc.FILLABLE_COLS)]:
                expected = row.get(col)
                if lc.is_blank(expected):
                    continue
                actual = rec.get(col)
                if lc.values_match(col, expected, actual):
                    add_check(checks, "核对新增任务", code, col, expected, lc.display_value(col, actual), "通过")
                else:
                    add_check(checks, "核对新增任务", code, col, expected, lc.display_value(col, actual), "失败")
                    row_ok = False
            if row_ok:
                n_new_ok += 1
            else:
                n_fail += 1

        for item in manifest.get("fills") or []:
            code = lc.norm_text(item.get("任务编码"))
            rec = after_by_code.get(code)
            if rec is None:
                add_check(checks, "核对补空", code, "", "", "", "失败", "读回后仍找不到")
                n_fail += 1
                continue
            row_ok = True
            for col, expected in (item.get("fields") or {}).items():
                actual = rec.get(col)
                if lc.values_match(col, expected, actual):
                    add_check(checks, "核对补空", code, col, expected, lc.display_value(col, actual), "通过")
                else:
                    add_check(checks, "核对补空", code, col, expected, lc.display_value(col, actual), "失败")
                    row_ok = False
            if row_ok:
                n_fill_ok += 1
            else:
                n_fail += 1

        for row in manifest.get("attend_new") or []:
            emp_id = lc.norm_text(row.get("工号"))
            day = lc.attend_date(row.get("考勤日期"))
            key = f"{emp_id} {day}"
            rec = attend_after.get((emp_id, day))
            if rec is None:
                add_check(checks, "核对新增考勤", key, "", "", "", "失败", "读回后仍找不到")
                n_fail += 1
                continue
            hours_ok = lc.values_match("时长总计", row.get("时长总计"), rec.get("时长总计"))
            name_ok = lc.values_match("信息表全名", row.get("信息表全名"), rec.get("信息表全名"))
            if hours_ok and name_ok:
                add_check(checks, "核对新增考勤", key, "时长总计", row.get("时长总计"), rec.get("时长总计"), "通过")
                n_attend_ok += 1
            else:
                add_check(
                    checks,
                    "核对新增考勤",
                    key,
                    "时长总计",
                    row.get("时长总计"),
                    rec.get("时长总计"),
                    "失败",
                )
                n_fail += 1

        pd.DataFrame(checks).to_csv(lc.WRITE_CHECK_CSV, index=False, encoding="utf-8-sig")
        lc.log(
            f"读回核对：新增任务通过 {n_new_ok}/{len(manifest.get('new_tasks') or [])}，"
            f"补空通过 {n_fill_ok}/{len(manifest.get('fills') or [])}，"
            f"新增考勤通过 {n_attend_ok}/{len(manifest.get('attend_new') or [])}"
        )
        lc.log(f"已写入 日志/{lc.WRITE_CHECK_CSV.name}、日志/{lc.RUN_LOG.name}")
        if n_fail:
            lc.log(f"核对未全部通过，失败 {n_fail} 项。先看 日志/写入核对.csv。")
            progress.fail("核对未通过")
            raise SystemExit(1)
        lc.log("写入并核对完成。")
        progress.finish("完成")
    except SystemExit:
        raise
    except Exception as exc:
        if checks:
            pd.DataFrame(checks).to_csv(lc.WRITE_CHECK_CSV, index=False, encoding="utf-8-sig")
        lc.log(f"写入失败：{exc}")
        progress.fail("失败")
        raise


def main():
    parser = argparse.ArgumentParser(description="先加新任务，再补空值")
    parser.add_argument("--cols", default="all", help="要计算的列，逗号分隔；默认全部可写列")
    parser.add_argument("--list-cols", action="store_true", help="列出可选列后退出")
    parser.add_argument("--write-base", action="store_true", help="把上次计算输出写入 Base，并读回核对")
    args = parser.parse_args()
    if args.list_cols:
        print("可选列：")
        for col in lc.FILLABLE_COLS:
            print(f"  {col}")
        print("不计算：Mileage、第三方价（Base 公式）")
        return
    if args.write_base:
        write_base()
        return

    cols = parse_cols(args.cols)
    lc.ensure_output_dir()
    lc.start_run_log()
    progress = lc.Progress(12)
    progress.start("开始")
    lc.log(f"计算列：{', '.join(cols)}")
    lc.log("这次不会直接改 Base，只生成粘贴文件和日志。")

    try:
        progress.label = "读取台账"
        progress.draw()
        ledger, _ = lc.load_ledger_from_base()
        progress.step("读取任务列表")

        tasks_df, tasks = lc.load_tasks()
        lc.log(f"已读取任务列表 {len(tasks_df)} 行")
        progress.step("读取线路里程")

        mileage_lookup = lc.load_mileage_from_base()
        progress.step("读取司机信息")

        driver_names, _, _ = lc.load_drivers_from_base()
        progress.step("读取加油记录")

        fuel_path = lc.find_fuel_csv()
        fills = lc.load_fuel_fills(names=driver_names)
        if fuel_path is None:
            lc.log("没有找到加油记录，油成本会留空")
        else:
            lc.log(f"已读取加油记录 {fuel_path.name}，有效加油 {len(fills)} 次")
        progress.step("计算油成本")

        fuel_costs = lc.allocate_fuel_costs(
            ledger,
            tasks_df,
            fills=fills,
            mileage_lookup=mileage_lookup,
            driver_names=driver_names,
        )
        lc.log(f"已算出油成本 {len(fuel_costs)} 条")
        progress.step("检查新任务")

        existing = lc.ledger_codes(ledger)
        new_rows = []
        skipped_records = []
        n_excluded = n_exists = n_no_driver = n_skip_driver = 0

        for i, task in tasks_df.iterrows():
            code = lc.norm_text(task.get("任务编码"))
            name = lc.norm_text(task.get("任务名称"))
            driver = lc.driver_from_plate(task.get("车牌号"), driver_names)
            if code in existing:
                n_exists += 1
                continue
            skip_reason = None
            if name == lc.EXCLUDE_TASK_NAME:
                skip_reason = f"排除线路 {lc.EXCLUDE_TASK_NAME}"
                n_excluded += 1
            elif lc.is_excluded_driver(driver, task.get("车牌号")):
                skip_reason = f"排除司机 {driver or task.get('车牌号')}"
                n_skip_driver += 1
            elif lc.is_blank(driver):
                skip_reason = f"司机未匹配（车牌 {task.get('车牌号')}）"
                n_no_driver += 1
            if skip_reason:
                skipped_records.append({"未导入原因": skip_reason, **task.to_dict()})
                continue

            snap = lc.task_snapshot(task, mileage_lookup=mileage_lookup)
            snap["全名"] = driver
            snap["油成本(New)"] = lc.fuel_cost_for_new_task(fuel_costs, code)
            row = {c: None for c in lc.NEW_ROW_COLS}
            row["任务编码"] = code
            for col in cols:
                row[col] = snap.get(col)
            new_rows.append(row)
        lc.log(
            f"新任务检查完成：新增 {len(new_rows)}，已在台账 {n_exists}，"
            f"未导入 {len(skipped_records)}"
        )
        progress.step("检查补空")

        fill_rows = []
        diffs = []
        n_fill = 0
        for i, ledger_row in ledger.iterrows():
            rec = ledger_row.to_dict()
            code = lc.norm_text(rec.get("任务编码"))
            if not code:
                continue
            if lc.is_excluded_driver(rec.get("全名")):
                continue
            task = lc.task_for_ledger_row(code, rec, tasks, {})
            driver = lc.norm_text(rec.get("全名"))
            if lc.is_blank(driver) and code in tasks:
                driver = lc.driver_from_plate(tasks[code].get("车牌号"), driver_names)
            snap = lc.task_snapshot(task, mileage_lookup=mileage_lookup)
            snap["全名"] = driver
            snap["油成本(New)"] = lc.fuel_cost_for_ledger_row(fuel_costs, i)

            changed = {}
            for col in cols:
                if not lc.is_blank(rec.get(col)):
                    continue
                new_val = snap.get(col)
                if lc.is_blank(new_val):
                    continue
                changed[col] = new_val
                diffs.append(
                    {
                        "任务编码": code,
                        "列名": col,
                        "台账原值": "",
                        "新值": lc.display_value(col, new_val),
                        "动作": "补全",
                    }
                )
                n_fill += 1
            if not changed:
                continue
            row = {"任务编码": code}
            for col in cols:
                row[col] = changed.get(col)
            fill_rows.append(row)
        lc.log(f"补空检查完成：{n_fill} 处，涉及 {len(fill_rows)} 行")
        progress.step("读取考勤文件")

        attend_file = lc.load_attendance_file()
        attend_path = lc.find_attend_xlsx()
        lc.log(f"已读取考勤文件 {attend_path.name}，{len(attend_file)} 行")
        progress.step("读取 Base 考勤")

        attend_base = lc.load_attendance_from_base()
        progress.step("对照考勤")

        attend_new, attend_diffs, n_attend_same = lc.diff_attendance(attend_file, attend_base)
        attend_alerts = lc.collect_attend_interventions(attend_file, attend_base)
        attend_new = [row for row in attend_new if not lc.is_abnormal_hours(row.get("时长总计"))]
        lc.write_attend_interventions(attend_alerts)
        lc.log(
            f"考勤对照完成：新增 {len(attend_new)}，时长相同 {n_attend_same}，"
            f"时长差异 {len(attend_diffs)}，需人工介入 {len(attend_alerts)}"
        )
        progress.step("写出结果")

        skipped = pd.DataFrame(skipped_records)
        skipped.to_csv(SKIPPED_CSV, index=False, encoding="utf-8-sig")
        pd.DataFrame(diffs).to_csv(FILL_CSV, index=False, encoding="utf-8-sig")
        pd.DataFrame(attend_diffs).to_csv(ATTEND_DIFF_CSV, index=False, encoding="utf-8-sig")

        ledger_paste_cols = lc.load_visible_fields(
            lc.LEDGER_TABLE, lc.LEDGER_PASTE_VIEW, lc.LEDGER_PASTE_COLS
        )
        attend_paste_cols = lc.load_visible_fields(
            lc.ATTEND_TABLE, lc.ATTEND_PASTE_VIEW, lc.ATTEND_PASTE_COLS
        )
        write_cols = {"任务编码", *cols}
        missing_ledger = [col for col in write_cols if col not in ledger_paste_cols]
        missing_attend = [col for col in lc.ATTEND_WRITE_COLS if col not in attend_paste_cols]
        if missing_ledger:
            raise RuntimeError(f"「维护用」视图看不到这些要写入的列：{', '.join(missing_ledger)}")
        if missing_attend:
            raise RuntimeError(f"考勤 Grid 视图看不到这些要写入的列：{', '.join(missing_attend)}")
        new_paste_rows = lc.align_paste_rows(new_rows, ledger_paste_cols, write_cols)
        fill_paste_rows = lc.align_paste_rows(fill_rows, ledger_paste_cols, write_cols)
        attend_paste_rows = lc.align_paste_rows(
            attend_new, attend_paste_cols, lc.ATTEND_WRITE_COLS
        )
        lc.write_ledger_xlsx(NEW_XLSX, ledger_paste_cols, new_paste_rows)
        lc.write_paste_tsv(NEW_TSV, ledger_paste_cols, new_paste_rows)
        lc.write_ledger_xlsx(FILL_XLSX, ledger_paste_cols, fill_paste_rows)
        lc.write_paste_tsv(FILL_TSV, ledger_paste_cols, fill_paste_rows)
        lc.write_ledger_xlsx(ATTEND_XLSX, attend_paste_cols, attend_paste_rows)
        lc.write_paste_tsv(ATTEND_TSV, attend_paste_cols, attend_paste_rows)
        lc.log(
            f"粘贴列已按视图对齐：台账 {len(ledger_paste_cols)} 列，考勤 {len(attend_paste_cols)} 列；"
            "不写入的列留空"
        )
        lc.save_write_manifest(cols, new_rows, fill_rows, attend_new)
        PASTE_NOTE.write_text(
            paste_note(
                cols,
                len(new_rows),
                n_fill,
                len(attend_new),
                len(attend_diffs),
                len(attend_alerts),
            ),
            encoding="utf-8",
        )
        progress.step("完成")

        lc.log(f"计算列：{', '.join(cols)}")
        lc.log(
            f"任务列表 {len(tasks_df)} 行；台账已有 {len(ledger)} 行，其中任务列表已在台账 {n_exists}；"
            f"新增 {len(new_rows)}；未导入 {len(skipped_records)}（排除线路 {n_excluded}，排除司机 {n_skip_driver}，司机未匹配 {n_no_driver}）"
        )
        lc.log(f"补空 {n_fill} 处，涉及 {len(fill_rows)} 行")
        lc.log(
            f"考勤文件 {len(attend_file)} 行；Base 已有且时长相同 {n_attend_same}；"
            f"新增 {len(attend_new)}；时长差异 {len(attend_diffs)}"
        )
        lc.log(f"已写入 输出/{NEW_XLSX.name}、输出/{NEW_TSV.name}、输出/{FILL_XLSX.name}、输出/{FILL_TSV.name}")
        lc.log(f"已写入 输出/{ATTEND_XLSX.name}、输出/{ATTEND_TSV.name}")
        lc.log(f"已写入 输出/{PASTE_NOTE.name}、日志/{FILL_CSV.name}、日志/{SKIPPED_CSV.name}、日志/{ATTEND_DIFF_CSV.name}、日志/{lc.RUN_LOG.name}")
        lc.log(f"已写入 输出/{INTERVENE_XLSX.name}、日志/{lc.INTERVENE_CSV.name}")
        lc.log("这次没有直接改 Base。可按 输出/粘贴说明.txt 粘贴，或确认后运行 py 跑台账.py --write-base。")
        progress.finish("完成")
        lc.print_attend_interventions(attend_alerts)
    except Exception as exc:
        lc.log(f"运行失败：{exc}")
        progress.fail("失败")
        raise


if __name__ == "__main__":
    main()

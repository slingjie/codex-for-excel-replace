from __future__ import annotations

import io
import json
import math
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
import streamlit as st
import yaml

import avgfix


APP_TITLE = "AvgFix 可视化配置与改写"

BLOCKS_CSV_COLUMNS = [
    "block_idx",
    "block_name",
    "col",
    "date_ranges",
    "row_ranges",
    "windows",
]


def _sheet_header_map(wb: openpyxl.Workbook, sheet_name: str, header_row: int) -> Dict[str, str]:
    ws = wb[sheet_name]
    out: Dict[str, str] = {}
    for col_idx in range(1, ws.max_column + 1):
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        v = ws.cell(header_row, col_idx).value
        if isinstance(v, str) and v.strip() and not v.strip().startswith("="):
            out[col_letter] = v.strip()
    return out


def _parse_lines(text: str) -> List[str]:
    return [line.strip() for line in (text or "").splitlines() if line.strip()]


def _split_semicolon(text: str) -> List[str]:
    return [t.strip() for t in (text or "").split(";") if t.strip()]


def _parse_blocks_csv_bytes(csv_bytes: bytes) -> List[Dict[str, Any]]:
    # Prefer pandas for robust CSV parsing + editing.
    try:
        import pandas as pd  # type: ignore
    except Exception as e:  # pragma: no cover
        raise RuntimeError("缺少 pandas，无法以表格方式编辑 CSV；请先安装：python3 -m pip install pandas") from e

    df = pd.read_csv(io.BytesIO(csv_bytes), encoding="utf-8-sig")
    missing = [c for c in BLOCKS_CSV_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(f"CSV 缺少列：{missing}。期望列为：{BLOCKS_CSV_COLUMNS}")
    rows = df[BLOCKS_CSV_COLUMNS].to_dict(orient="records")
    # Normalize types
    out: List[Dict[str, Any]] = []

    def cell_text(v: Any) -> str:
        if v is None:
            return ""
        if isinstance(v, float) and math.isnan(v):
            return ""
        s = str(v).strip()
        # pandas 可能把空值显示为 'nan'
        if s.lower() == "nan":
            return ""
        return s

    for r in rows:
        out.append(
            {
                "block_idx": int(r.get("block_idx")) if cell_text(r.get("block_idx")) else None,
                "block_name": cell_text(r.get("block_name")),
                "col": cell_text(r.get("col")).upper(),
                "date_ranges": cell_text(r.get("date_ranges")),
                "row_ranges": cell_text(r.get("row_ranges")),
                "windows": cell_text(r.get("windows")),
            }
        )
    return out


def _flatten_yaml_to_blocks_rows(raw_cfg: Dict[str, Any]) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
    blocks = raw_cfg.get("blocks") or []
    rows: List[Dict[str, Any]] = []
    for idx, b in enumerate(blocks, start=1):
        name = str((b or {}).get("name") or f"block_{idx}")
        selector = (b or {}).get("selector") or {}
        date_ranges = selector.get("date_ranges") or []
        row_ranges = selector.get("row_ranges") or []
        date_text = ";".join([str(x) for x in date_ranges if str(x).strip()])
        row_text = ";".join([str(x) for x in row_ranges if str(x).strip()])
        windows = (b or {}).get("windows") or {}
        columns = (b or {}).get("columns") or []
        for col in columns:
            col_u = str(col).strip().upper()
            win_list = windows.get(col_u) or windows.get(str(col)) or []
            win_text = ";".join([str(x) for x in win_list if str(x).strip()])
            rows.append(
                {
                    "block_idx": idx,
                    "block_name": name,
                    "col": col_u,
                    "date_ranges": date_text,
                    "row_ranges": row_text,
                    "windows": win_text,
                }
            )
    meta = {
        "options": raw_cfg.get("options") or {},
        "targets": raw_cfg.get("targets") or {},
        "missing_cycle_policy": raw_cfg.get("missing_cycle_policy") or "keep_formula",
        "mark_na_text": raw_cfg.get("mark_na_text") or "无数据/数据缺失",
        "version": raw_cfg.get("version") or 1,
    }
    return rows, meta


def _build_raw_config_from_blocks_rows(
    *,
    sheet: str,
    header_row: int,
    gran: int,
    invalid_time_policy: str,
    stop_at_keywords_text: str,
    time_col_start: str,
    time_col_count: int,
    missing_cycle_policy: str,
    mark_na_text: str,
    blocks_rows: List[Dict[str, Any]],
) -> Dict[str, Any]:
    # Group rows by block_idx (primary), fallback by appearance.
    normalized: List[Dict[str, Any]] = []

    def cell_text(v: Any) -> str:
        if v is None:
            return ""
        if isinstance(v, float) and math.isnan(v):
            return ""
        s = str(v).strip()
        if s.lower() == "nan":
            return ""
        return s

    for r in blocks_rows:
        if not r:
            continue
        block_idx = r.get("block_idx")
        try:
            block_idx_int = int(block_idx) if block_idx is not None and str(block_idx).strip() else None
        except Exception:
            block_idx_int = None
        normalized.append(
            {
                "block_idx": block_idx_int,
                "block_name": cell_text(r.get("block_name")),
                "col": cell_text(r.get("col")).upper(),
                "date_ranges": cell_text(r.get("date_ranges")),
                "row_ranges": cell_text(r.get("row_ranges")),
                "windows": cell_text(r.get("windows")),
            }
        )

    # Sort by block_idx if provided; stable fallback.
    normalized.sort(key=lambda x: (x["block_idx"] is None, x["block_idx"] or 0))

    blocks: List[Dict[str, Any]] = []
    block_map: Dict[Tuple[int, str], Dict[str, Any]] = {}
    auto_idx = 0

    for r in normalized:
        if not r["col"]:
            continue
        idx_val = r["block_idx"]
        if idx_val is None:
            auto_idx += 1
            idx_val = 100000 + auto_idx  # push unspecified to the end, keep relative order
        name = r["block_name"] or f"block_{idx_val}"
        key = (idx_val, name)
        if key not in block_map:
            selector: Dict[str, Any] = {}
            dr = _split_semicolon(r["date_ranges"])
            rr = _split_semicolon(r["row_ranges"])
            if dr:
                selector["date_ranges"] = dr
            if rr:
                selector["row_ranges"] = rr
            block = {
                "name": name,
                "columns": [],
                "selector": selector,
                "windows": {},
            }
            block_map[key] = block
            blocks.append(block)

        block = block_map[key]
        col = r["col"]
        if col not in block["columns"]:
            block["columns"].append(col)

        win_list = _split_semicolon(r["windows"])
        if win_list:
            block["windows"][col] = win_list

    stop_keywords = [x.strip() for x in (stop_at_keywords_text or "").split(",") if x.strip()]

    return {
        "version": 1,
        "options": {
            "time_granularity_minutes": int(gran),
            "invalid_time_policy": invalid_time_policy,
            "stop_at_keywords": stop_keywords or ["年平均负荷"],
        },
        "targets": {
            "sheet": sheet,
            "date_col": "A",
            "header_row": int(header_row),
            "data_start_row": 2,
            "time_row": 1,
            "time_col_start": time_col_start.upper(),
            "time_col_count": int(time_col_count),
            "columns_mode": "col_letter",
        },
        "missing_cycle_policy": missing_cycle_policy,
        "mark_na_text": mark_na_text,
        "blocks": blocks,
    }


def main() -> None:
    st.set_page_config(page_title=APP_TITLE, layout="wide")
    st.title(APP_TITLE)

    st.caption(
        "本工具在本机离线运行。浏览器里选择文件等同于“上传到本地运行的 Streamlit 进程”，"
        "不会上传到外网。"
    )

    with st.sidebar:
        st.header("1) 选择 Excel")
        uploaded = st.file_uploader("选择 .xlsx 文件", type=["xlsx"])
        if not uploaded:
            st.info("先在这里选择 Excel 文件，然后配置 blocks 并运行。")
            st.stop()

        excel_bytes = uploaded.getvalue()

        wb = openpyxl.load_workbook(io.BytesIO(excel_bytes), data_only=False)
        sheet = st.selectbox("Sheet", wb.sheetnames, index=wb.sheetnames.index("负荷数据&测算") if "负荷数据&测算" in wb.sheetnames else 0)
        header_row = st.number_input("表头行（header_row）", min_value=1, value=1, step=1)

        st.divider()
        st.header("2) 导入配置（YAML/CSV）")
        st.caption("建议：blocks 很多时优先用 CSV。导入后在页面表格里编辑，再确认运行。")
        cfg_file = st.file_uploader("选择配置文件（.yaml/.yml/.csv）", type=["yaml", "yml", "csv"])

        imported_blocks_rows: Optional[List[Dict[str, Any]]] = None
        imported_meta: Dict[str, Any] = {}
        if cfg_file is not None:
            name = (cfg_file.name or "").lower()
            data = cfg_file.getvalue()
            try:
                if name.endswith(".csv"):
                    imported_blocks_rows = _parse_blocks_csv_bytes(data)
                else:
                    raw_cfg = yaml.safe_load(data.decode("utf-8")) or {}
                    if not isinstance(raw_cfg, dict):
                        raise ValueError("YAML 根节点必须是对象")
                    imported_blocks_rows, imported_meta = _flatten_yaml_to_blocks_rows(raw_cfg)
            except Exception as e:
                st.error(f"配置导入失败：{e}")
                st.stop()

        st.divider()
        st.header("2) 全局参数")
        gran = st.number_input(
            "时间粒度（分钟）",
            min_value=5,
            value=15,
            step=5,
            help="把时间窗口拆成多少分钟一个 slot；15 表示每 15 分钟一列（24h 共 96 列）。需与 Excel 时间轴一致。",
        )
        invalid_time_policy = st.selectbox(
            "时间不对齐策略",
            ["error", "floor", "round"],
            index=0,
            help="当窗口起止时间不对齐粒度（如 00:10）时的处理：error=报错；floor=向下取整；round=四舍五入到最近粒度。",
        )
        stop_at_keywords_text = st.text_input(
            "终止关键字（逗号分隔）",
            value="年平均负荷",
            help="遍历数据行时，如果日期列（A 列）出现这些关键字就停止（避免把汇总/说明行当作数据行改写）。例：年平均负荷,合计",
        )
        time_col_start = st.text_input(
            "时间轴起始列",
            value="B",
            help="15min 时间轴在表头行的起始列字母。样例模板为 B 列（B1=00:00）。",
        )
        time_col_count = st.number_input(
            "时间轴列数（15min=96）",
            min_value=1,
            value=96,
            step=1,
            help="时间轴覆盖的列数量。15min 粒度下 24h=96 列；若模板列数不同请调整。",
        )

        st.divider()
        st.header("3) 缺失窗口策略")
        missing_cycle_policy = st.selectbox(
            "missing_cycle_policy",
            ["keep_formula", "zero", "mark_na"],
            index=0,
            help="当某个 block 选中了某列，但该 block 没有提供该列 windows 时：keep_formula=保持原公式；zero=写 0；mark_na=写入缺失标记文本。",
        )
        mark_na_text = st.text_input(
            "mark_na_text",
            value="无数据/数据缺失",
            help="missing_cycle_policy=mark_na 时写入单元格的文本。",
        )

    header_map = _sheet_header_map(wb, sheet, int(header_row))
    all_columns = [openpyxl.utils.get_column_letter(i) for i in range(1, wb[sheet].max_column + 1)]

    def format_col(c: str) -> str:
        h = header_map.get(c, "")
        return f"{c}｜{h}" if h else c

    st.subheader("Blocks（建议用 CSV 导入 → 表格编辑）")
    st.caption(
        "覆盖规则：同一 (date+col) 命中多个 block 时，按 block_idx（或文件行顺序）排序，后者覆盖前者。"
    )

    st.markdown("**Blocks CSV 格式（每行一个 block+col）**")
    st.code(
        "block_idx,block_name,col,date_ranges,row_ranges,windows\n"
        "1,CT_1月,CT,01-01~01-31,,00:00~06:00;23:00~24:00\n"
        "2,CV_全年,CV,01-01~12-31,,06:00~12:00",
        language="text",
    )
    st.caption(
        "- `date_ranges/row_ranges/windows` 用 `;` 分隔多个；`date_ranges` 支持 YYYY-MM-DD 或 MM-DD。"
    )

    if "blocks_rows" not in st.session_state:
        st.session_state["blocks_rows"] = [
            {
                "block_idx": 1,
                "block_name": "block_1",
                "col": "",
                "date_ranges": "01-01~12-31",
                "row_ranges": "",
                "windows": "",
            }
        ]

    # Apply imported config to session state (once per run)
    if imported_blocks_rows is not None and st.session_state.get("_applied_import") != (cfg_file.name if cfg_file else None):
        st.session_state["blocks_rows"] = imported_blocks_rows or []
        st.session_state["_applied_import"] = cfg_file.name if cfg_file else None
        # Apply some meta defaults if present in YAML
        if imported_meta:
            opt = imported_meta.get("options") or {}
            tgt = imported_meta.get("targets") or {}
            if opt:
                gran = int(opt.get("time_granularity_minutes") or gran)
                invalid_time_policy = str(opt.get("invalid_time_policy") or invalid_time_policy)
                stop_at_keywords_text = ",".join(opt.get("stop_at_keywords") or []) or stop_at_keywords_text
            if tgt:
                time_col_start = str(tgt.get("time_col_start") or time_col_start)
                time_col_count = int(tgt.get("time_col_count") or time_col_count)
            missing_cycle_policy = str(imported_meta.get("missing_cycle_policy") or missing_cycle_policy)
            mark_na_text = str(imported_meta.get("mark_na_text") or mark_na_text)

    try:
        import pandas as pd  # type: ignore

        df = pd.DataFrame(st.session_state["blocks_rows"])
        for c in BLOCKS_CSV_COLUMNS:
            if c not in df.columns:
                df[c] = ""
        df = df[BLOCKS_CSV_COLUMNS]

        edited_df = st.data_editor(
            df,
            use_container_width=True,
            num_rows="dynamic",
            column_config={
                "block_idx": st.column_config.NumberColumn("block_idx", help="覆盖顺序（数字越大越靠后，后者覆盖前者）"),
                "block_name": st.column_config.TextColumn("block_name"),
                "col": st.column_config.TextColumn("col", help="列字母，如 CT/CV/...（可结合中文表头确认）"),
                "date_ranges": st.column_config.TextColumn("date_ranges", help="例如：01-01~01-31;02-01~02-28"),
                "row_ranges": st.column_config.TextColumn("row_ranges", help="例如：2~32;40~60"),
                "windows": st.column_config.TextColumn("windows", help="例如：00:00~06:00;23:00~24:00"),
            },
            hide_index=True,
        )
        st.session_state["blocks_rows"] = edited_df.to_dict(orient="records")
    except Exception as e:
        st.warning(f"无法启用表格编辑（需要 pandas）：{e}")
        st.text_area(
            "请先安装 pandas 以启用表格编辑：python3 -m pip install pandas",
            value="",
            height=60,
        )
        st.stop()

    st.divider()
    st.subheader("运行")

    raw_cfg = _build_raw_config_from_blocks_rows(
        sheet=sheet,
        header_row=int(header_row),
        gran=int(gran),
        invalid_time_policy=invalid_time_policy,
        stop_at_keywords_text=stop_at_keywords_text,
        time_col_start=time_col_start,
        time_col_count=int(time_col_count),
        missing_cycle_policy=missing_cycle_policy,
        mark_na_text=mark_na_text,
        blocks_rows=st.session_state["blocks_rows"],
    )

    cfg_yaml_text = yaml.safe_dump(raw_cfg, allow_unicode=True, sort_keys=False)
    cfg_json_text = json.dumps(raw_cfg, ensure_ascii=False, indent=2)

    # Export blocks CSV (edited)
    blocks_csv_bytes: bytes
    try:
        import pandas as pd  # type: ignore

        blocks_df = pd.DataFrame(st.session_state["blocks_rows"])[BLOCKS_CSV_COLUMNS]
        buf = io.StringIO()
        blocks_df.to_csv(buf, index=False)
        blocks_csv_bytes = buf.getvalue().encode("utf-8-sig")
    except Exception:
        blocks_csv_bytes = b""

    exports = st.columns([1, 1, 1, 1])
    exports[0].download_button("下载 blocks.csv", data=blocks_csv_bytes, file_name="blocks.csv", mime="text/csv")
    exports[1].download_button("下载 config.yaml", data=cfg_yaml_text.encode("utf-8"), file_name="config.generated.yaml", mime="text/yaml")
    exports[2].download_button("下载 config.json", data=cfg_json_text.encode("utf-8"), file_name="config.generated.json", mime="application/json")

    confirmed = exports[3].checkbox("我已确认配置无误", value=False, key="confirmed")

    run_btns = st.columns([1, 1, 2])
    do_dry = run_btns[0].button("Dry-run（只出报告）", type="secondary", disabled=not confirmed)
    do_run = run_btns[1].button("Run（生成新 Excel + 报告）", type="primary", disabled=not confirmed)

    # 配置先校验（提前给出可读错误）
    try:
        avgfix.load_config_from_raw(raw_cfg)
    except avgfix.ConfigError as e:
        st.error(f"[{e.code}] {e.message}")
        st.stop()
    else:
        st.success("配置校验通过")

    if not confirmed:
        st.info("勾选“我已确认配置无误”后，才能运行。")
        st.stop()

    if not (do_dry or do_run):
        st.info("点击 Dry-run 或 Run 开始执行。")
        st.stop()

    with st.spinner("运行中..."):
        with tempfile.TemporaryDirectory() as tmp:
            tmpdir = Path(tmp)
            in_path = tmpdir / "input.xlsx"
            cfg_path = tmpdir / "config.yaml"
            out_path = tmpdir / "output_auto.xlsx"
            report_csv = tmpdir / "rewrite_summary.csv"
            report_json = tmpdir / "rewrite_summary.json"

            in_path.write_bytes(excel_bytes)
            cfg_path.write_text(cfg_yaml_text, encoding="utf-8")

            avgfix.run(
                cfg_path=str(cfg_path),
                in_path=str(in_path),
                out_path=str(out_path),
                report_csv=str(report_csv),
                report_json=str(report_json),
                dry_run=bool(do_dry),
            )

            json_bytes = report_json.read_bytes()
            csv_bytes = report_csv.read_bytes()
            xlsx_bytes = out_path.read_bytes() if do_run else None

            st.session_state["last_result"] = {
                "mode": "run" if do_run else "dry-run",
                "csv_bytes": csv_bytes,
                "json_bytes": json_bytes,
                "xlsx_bytes": xlsx_bytes,
            }

    result = st.session_state.get("last_result")
    if not result:
        st.stop()

    st.success("完成")
    st.caption("说明：下载不会自动触发，请点击下方按钮下载结果文件。")
    st.download_button("下载 rewrite_summary.csv", data=result["csv_bytes"], file_name="rewrite_summary.csv")
    st.download_button("下载 rewrite_summary.json", data=result["json_bytes"], file_name="rewrite_summary.json")
    if result.get("xlsx_bytes"):
        st.download_button("下载 out_auto.xlsx", data=result["xlsx_bytes"], file_name="out_auto.xlsx")
    else:
        st.info("当前为 dry-run：不会生成 xlsx 输出文件。")

    try:
        data = json.loads(result["json_bytes"].decode("utf-8"))
        stats = data.get("meta", {}).get("stats", {})
        st.write("Stats:", stats)
    except Exception:
        pass

    st.markdown("**报告预览（前 200 行）**")
    try:
        import pandas as pd

        df = pd.read_csv(io.BytesIO(result["csv_bytes"]), encoding="utf-8-sig")
        st.dataframe(df.head(200), use_container_width=True, height=420)
    except Exception:
        st.text(result["csv_bytes"].decode("utf-8-sig", errors="replace")[:8000])


if __name__ == "__main__":
    main()

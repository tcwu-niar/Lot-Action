import datetime
import re
from io import BytesIO
import pandas as pd

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml.ns import qn


# =========================================================================
# 基礎字串與 OpenXML 箭頭輔助函式
# =========================================================================
def _clean_step(val):
    s = str(val).strip()
    if not s or s in ["nan", "NaN", "None"]:
        return ""
    try:
        f_val = float(s)
        if abs(f_val - round(f_val)) < 1e-6:
            return str(int(round(f_val)))
        return f"{f_val:.2f}"
    except Exception:
        return s[:-2] if s.endswith(".0") else s


def _step_to_int(step_str):
    nums = re.findall(r"\d+", str(step_str))
    return int(nums[0]) if nums else 1


def _short_wafer_id(wid):
    s = str(wid).strip()
    return s.split("-", 1)[1].strip() if "-" in s else s


def _extract_lot_label(wid):
    s = str(wid).strip()
    m = re.search(r"lot\s*(\d+)", s, re.IGNORECASE)
    if m:
        return f"Lot {m.group(1)}"
    return s.split("-")[0].strip() if "-" in s else ""


def _format_mmdd(date_str):
    s = str(date_str).strip()
    if not s:
        return ""
    try:
        dt = pd.to_datetime(s)
        if pd.notna(dt):
            return f"{dt.month}/{dt.day}"
    except Exception:
        pass
    return s


def _parse_dt(raw_val):
    s = str(raw_val).strip()
    if not s or s.upper() in ["NAN", "NONE", "BANK", "HOLD", "INPR", "SCRP", "SKIP"]:
        return None
    try:
        dt = pd.to_datetime(s)
        if pd.notna(dt):
            return dt.to_pydatetime().replace(tzinfo=None)
    except Exception:
        pass
    return None


def _add_arrow_ends(line_format, head=False, tail=True):
    """在完全符合 ECMA-376 Schema 順序下為線條加上向量箭頭"""
    ln = line_format._get_or_add_ln()
    for tag in ["a:headEnd", "a:tailEnd"]:
        old = ln.find(qn(tag))
        if old is not None:
            ln.remove(old)
    if head:
        he = OxmlElement("a:headEnd")
        he.set("type", "triangle")
        he.set("w", "med")
        he.set("len", "med")
        ln.append(he)
    if tail:
        te = OxmlElement("a:tailEnd")
        te.set("type", "triangle")
        te.set("w", "med")
        te.set("len", "med")
        ln.append(te)


def _set_cell_text(cell, text, font_size=10, bold=False, color=(33, 37, 41), align=PP_ALIGN.CENTER):
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Inches(0.05)
    cell.margin_right = Inches(0.05)
    cell.margin_top = Inches(0.03)
    cell.margin_bottom = Inches(0.03)
    tf = cell.text_frame
    tf.word_wrap = True
    tf.clear()
    lines = str(text).split("\n")
    for idx, ln_txt in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        run = p.add_run()
        run.text = ln_txt
        run.font.name = "Microsoft JhengHei"
        run.font.size = Pt(font_size)
        run.font.bold = bold
        run.font.color.rgb = RGBColor(*color)


def _set_progress_cell(cell, pct, is_done=False):
    """在儲存格內繪製永不跑位的區塊進度條與百分比文字"""
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Inches(0.05)
    cell.margin_right = Inches(0.05)
    tf = cell.text_frame
    tf.word_wrap = False
    tf.clear()
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT

    blocks_filled = max(0, min(8, int(round((pct / 100.0) * 8))))
    blocks_empty = 8 - blocks_filled
    bar_color = RGBColor(13, 110, 253) if is_done else RGBColor(40, 167, 69)

    if blocks_filled > 0:
        r_fill = p.add_run()
        r_fill.text = "█" * blocks_filled
        r_fill.font.name = "Consolas"
        r_fill.font.size = Pt(9.5)
        r_fill.font.color.rgb = bar_color

    if blocks_empty > 0:
        r_emp = p.add_run()
        r_emp.text = "█" * blocks_empty
        r_emp.font.name = "Consolas"
        r_emp.font.size = Pt(9.5)
        r_emp.font.color.rgb = RGBColor(226, 230, 234)

    r_txt = p.add_run()
    r_txt.text = f" {pct}%"
    r_txt.font.name = "Microsoft JhengHei"
    r_txt.font.size = Pt(9.5)
    r_txt.font.bold = True
    r_txt.font.color.rgb = RGBColor(33, 37, 41)


# =========================================================================
# 製程區間映射與「上週站點」時間戳記回推邏輯
# =========================================================================
S_POS = {
    "w2w_s": 0.0,
    "grind_s": 15.5,
    "etch_s": 25.0,
    "ecp_s": 45.5,
    "tpad_s": 56.0,
    "bump_s": 71.0,
    "dice_s": 88.5,
    "end": 100.0,
}


def _step_to_x_pos(step_str, is_15):
    if "." in str(step_str):
        parts = str(step_str).split(".")
        s_val = max(1, min(_step_to_int(parts[1]), 24))
        return S_POS["tpad_s"] + (s_val / 25.0) * (S_POS["bump_s"] - S_POS["tpad_s"])
    m_val = _step_to_int(step_str)
    if is_15:
        m_val = max(1, min(m_val, 116))
        if m_val <= 27:
            return S_POS["w2w_s"] + ((m_val - 1) / 26.0) * (S_POS["grind_s"] - S_POS["w2w_s"])
        if m_val <= 37:
            return S_POS["grind_s"] + ((m_val - 27) / 10.0) * (S_POS["etch_s"] - S_POS["grind_s"])
        if m_val <= 61:
            return S_POS["etch_s"] + ((m_val - 37) / 24.0) * (S_POS["ecp_s"] - S_POS["etch_s"])
        if m_val <= 68:
            return S_POS["ecp_s"] + ((m_val - 61) / 8.0) * (S_POS["tpad_s"] - S_POS["ecp_s"])
        if m_val <= 92:
            return S_POS["tpad_s"] + ((m_val - 69) / 24.0) * (S_POS["bump_s"] - S_POS["tpad_s"])
        if m_val <= 111:
            return S_POS["bump_s"] + ((m_val - 93) / 19.0) * (S_POS["dice_s"] - S_POS["bump_s"])
        return S_POS["dice_s"] + ((m_val - 112) / 4.0) * (S_POS["end"] - S_POS["dice_s"])
    else:
        m_val = max(1, min(m_val, 92))
        if m_val <= 27:
            return S_POS["w2w_s"] + ((m_val - 1) / 26.0) * (S_POS["grind_s"] - S_POS["w2w_s"])
        if m_val <= 37:
            return S_POS["grind_s"] + ((m_val - 27) / 10.0) * (S_POS["etch_s"] - S_POS["grind_s"])
        if m_val <= 61:
            return S_POS["etch_s"] + ((m_val - 37) / 24.0) * (S_POS["ecp_s"] - S_POS["etch_s"])
        if m_val <= 68:
            return S_POS["ecp_s"] + ((m_val - 61) / 7.0) * (S_POS["tpad_s"] - S_POS["ecp_s"])
        if m_val == 69:
            return S_POS["bump_s"]
        if m_val <= 88:
            return S_POS["bump_s"] + ((m_val - 69) / 19.0) * (S_POS["dice_s"] - S_POS["bump_s"])
        return S_POS["dice_s"] + ((m_val - 88) / 4.0) * (S_POS["end"] - S_POS["dice_s"])


def _get_section_name(step_str, is_15):
    if "." in str(step_str):
        return "T-Pad"
    m_val = _step_to_int(step_str)
    if is_15:
        if m_val < 27:
            return "W2W Bonding"
        if m_val < 37:
            return "Grinding"
        if m_val < 61:
            return "TSV Etch Section"
        if m_val <= 68:
            return "TSV Cu ECP"
        if m_val <= 92:
            return "T-Pad"
        if m_val <= 111:
            return "Bumping Section"
        return "Dicing"
    else:
        if m_val < 27:
            return "W2W Bonding"
        if m_val < 37:
            return "Grinding"
        if m_val < 61:
            return "TSV Etch Section"
        if m_val <= 68:
            return "TSV Cu ECP"
        if m_val < 88:
            return "Bumping Section"
        return "Dicing"


def _suggest_next_week_stage(step_str, is_15, is_shipped):
    if is_shipped:
        return "Done"
    m_val = _step_to_int(step_str)
    if is_15:
        if m_val <= 18:
            return "W2W Bonding"
        if m_val <= 28:
            return "Grinding & CMP"
        if m_val <= 36:
            return "TSV Etch"
        if m_val <= 60:
            return "TSV Cu & CMP"
        if m_val <= 68:
            return "T-Pad (RDL)"
        if m_val <= 92:
            return "Bumping"
        if m_val <= 110:
            return "Dicing"
        return "Dicing / Ship"
    else:
        if m_val <= 26:
            return "Grinding & CMP"
        if m_val <= 36:
            return "TSV Etch"
        if m_val <= 60:
            return "TSV Cu & CMP"
        if m_val <= 68:
            return "Bumping"
        if m_val <= 87:
            return "Dicing"
        return "Dicing / Ship"


def _reconstruct_prev_step(w_group, df_logs, wid, step_col, fco_col, cutoff_dt):
    """
    回推該晶圓在 cutoff_dt (例如上週同期) 當時所在的 Step。
    回傳: (prev_step_str, is_new_kickoff)
    """
    route_steps = [_clean_step(s) for s in w_group[step_col].tolist() if _clean_step(s)]
    if not route_steps:
        return ("1", False)

    # 檢查第 1 站下線時間是否晚於 cutoff_dt (代表本週才新下線)
    s1_dt = None
    for _, r in w_group.iterrows():
        if _clean_step(r.get(step_col, "")) == "1":
            s1_dt = _parse_dt(r.get(fco_col, ""))
            break
    if s1_dt is None:
        s1_dt = _parse_dt(w_group.iloc[0].get(fco_col, ""))

    # 1. 優先從 wafer_status 歷史紀錄找 cutoff_dt 以前最後一筆動作 (可精準處理 Rework)
    if df_logs is not None and not df_logs.empty:
        lw_cols = [c for c in df_logs.columns if "wafer" in str(c).lower() or "晶圓" in str(c)]
        ls_col = next((c for c in df_logs.columns if str(c).strip().lower() in ["step", "step no", "step no."]), "Step")
        lt_col = next((c for c in df_logs.columns if "check out" in str(c).lower()), "Check out Time")
        la_col = next((c for c in df_logs.columns if str(c).strip().lower() == "action"), "Action")
        if lw_cols and ls_col in df_logs.columns and lt_col in df_logs.columns:
            sub = df_logs[df_logs[lw_cols[0]].astype(str).str.strip().str.upper() == str(wid).strip().upper()]
            valid_events = []
            for _, lrow in sub.iterrows():
                ldt = _parse_dt(lrow.get(lt_col, ""))
                if ldt is not None:
                    valid_events.append((ldt, _clean_step(lrow.get(ls_col, "")), str(lrow.get(la_col, "")).strip().upper()))
            if valid_events:
                earliest_dt = min(ev[0] for ev in valid_events)
                past_events = [ev for ev in valid_events if ev[0] <= cutoff_dt]
                if not past_events and earliest_dt > cutoff_dt:
                    return (route_steps[0], True)
                if past_events:
                    past_events.sort(key=lambda x: x[0])
                    _, last_s, last_act = past_events[-1]
                    if last_act in ["HOLD", "BANK", "SCRAP", "SCRP"]:
                        return (last_s if last_s else route_steps[0], False)
                    if last_s in route_steps:
                        idx = route_steps.index(last_s)
                        nxt_idx = min(idx + 1, len(route_steps) - 1)
                        return (route_steps[nxt_idx], False)

    # 2. 備援從母表 route_template 各站 Check out Time 回推
    if s1_dt is not None and s1_dt > cutoff_dt:
        return (route_steps[0], True)

    last_done_idx = -1
    for idx, row in w_group.iterrows():
        rdt = _parse_dt(row.get(fco_col, ""))
        if rdt is not None and rdt <= cutoff_dt:
            last_done_idx = idx

    if last_done_idx < 0:
        return (route_steps[0], False)

    # 若下一站是 SKIP 且後續站點也在 cutoff_dt 前完成，已由迴圈涵蓋；若緊接在後的站是 SKIP，一併跳過
     probe_idx = last_done_idx + 1
    while probe_idx < len(w_group):
        v = str(w_group.iloc[probe_idx].get(fco_col, "")).strip().upper()
        if v == "SKIP":
            probe_idx += 1
        else:
            break

    final_idx = min(probe_idx, len(route_steps) - 1)
    return (route_steps[final_idx], False)


# =========================================================================
# 主匯出函式：生成 2 頁式可編輯每週進度報告 (.pptx Bytes)
# =========================================================================
def generate_weekly_pptx_bytes(
    df_route,
    df_logs,
    cutoff_date=None,
    only_leading_wafer=True,
):
    tw_tz = datetime.timezone(datetime.timedelta(hours=8))
    now_tw = datetime.datetime.now(tw_tz).replace(tzinfo=None)
    today_date = now_tw.date()

    if cutoff_date is None:
        cutoff_dt = now_tw - datetime.timedelta(days=7)
    else:
        cutoff_dt = datetime.datetime.combine(cutoff_date, datetime.time(23, 59, 59))

    wafer_col = next((c for c in df_route.columns if str(c).strip().lower() in ["wafer id", "id", "wafer"]), "Wafer ID")
    step_col = next((c for c in df_route.columns if str(c).strip().lower() in ["step", "step no.", "step no"]), "Step")
    shuttle_col = next((c for c in df_route.columns if "shuttle" in str(c).lower()), "Shuttle Name")
    owner_col = next((c for c in df_route.columns if "owner" in str(c).lower()), "Stage Owner")
    team_col = next((c for c in df_route.columns if "customer" in str(c).lower()), "Customer")
    fco_col = next((c for c in df_route.columns if "check out" in str(c).lower()), "Check out Time")
    desc_col = next((c for c in df_route.columns if "description" in str(c).lower()), "Step description")

    est_ship_col = None
    for c in df_route.columns:
        if any(k in str(c).strip().lower() for k in ["預計出貨", "預估出貨", "出貨日", "est. ship", "est ship", "ship date"]):
            est_ship_col = c
            break

    tech_col = None
    for c in df_route.columns:
        if "tech" in str(c).strip().lower():
            tech_col = c
            break

    # 依 Lot 編號排序
    df_work = df_route.copy()
    df_work["_lot_n"] = df_work[wafer_col].apply(
        lambda w: int(re.search(r"lot(\d+)", str(w).lower()).group(1)) if re.search(r"lot(\d+)", str(w).lower()) else 999999
    )
    df_work = df_work.sort_values(by=["_lot_n", wafer_col])

    # 解析所有晶圓狀態
    shuttle_groups = {}
    ksr_wip_list = []
    this_week_shipped_list = []
    bank_wafer_names = []

    curr_iy, curr_iw, _ = today_date.isocalendar()

    for wid, w_grp in df_work.groupby(wafer_col, sort=False):
        wid_s = str(wid).strip()
        if not wid_s:
            continue
        w_grp = w_grp.reset_index(drop=True)

        shuttle = next((str(r.get(shuttle_col, "")).strip() for _, r in w_grp.iterrows() if str(r.get(shuttle_col, "")).strip()), "")
        if not shuttle:
            continue

        owner, team, tech_str = "", "", ""
        for _, r in w_grp.iterrows():
            if _clean_step(r.get(step_col, "")) == "1":
                owner = str(r.get(owner_col, "")).strip()
                team = str(r.get(team_col, "")).strip()
                break
        if not owner:
            owner = next((str(r.get(owner_col, "")).strip() for _, r in w_grp.iterrows() if str(r.get(owner_col, "")).strip()), "")
        if not team:
            team = next((str(r.get(team_col, "")).strip() for _, r in w_grp.iterrows() if str(r.get(team_col, "")).strip()), "")
        if tech_col:
            tech_str = next((str(r.get(tech_col, "")).strip() for _, r in w_grp.iterrows() if str(r.get(tech_col, "")).strip()), "")

        t_up = tech_str.upper().replace(" ", "")
        max_step_num = max([_step_to_int(s) for s in w_grp[step_col]] or [92])
        is_15 = ("1.5" in t_up) or ("2.0" in t_up) or (max_step_num > 92)
        denom = 116 if is_15 else 92

        total_rows = len(w_grp)
        has_scrap, is_banked, wip_idx = False, False, total_rows
        for idx, r in w_grp.iterrows():
            if str(r.get(fco_col, "")).strip().upper() == "SCRP":
                has_scrap, wip_idx = True, idx
                break
        if not has_scrap:
            for idx, r in w_grp.iterrows():
                fv = str(r.get(fco_col, "")).strip().upper()
                if fv in ["", "NAN", "INPR", "HOLD", "BANK"]:
                    wip_idx = idx
                    if fv == "BANK":
                        is_banked = True
                    break

        if is_banked:
            bank_wafer_names.append(f"{shuttle}({wid_s})")
            continue
        if has_scrap:
            continue

        is_shipped = (wip_idx == total_rows)
        last_row = w_grp.iloc[-1]
        est_raw = str(last_row.get(est_ship_col, "")).strip() if est_ship_col else ""

        actual_ship_dt = None
        for rev_i in range(total_rows - 1, -1, -1):
            dt_cand = _parse_dt(w_grp.iloc[rev_i].get(fco_col, ""))
            if dt_cand is not None:
                actual_ship_dt = dt_cand
                break

        shipped_this_week = False
        if is_shipped and actual_ship_dt is not None:
            siy, siw, _ = actual_ship_dt.date().isocalendar()
            shipped_this_week = (siy == curr_iy and siw == curr_iw)

        if is_shipped:
            curr_step_str = _clean_step(last_row.get(step_col, "")) or str(denom)
            curr_num = denom
            pct = 100
            status_txt = "Dicing done"
            fco_state = "DONE"
        else:
            act_row = w_grp.iloc[wip_idx]
            curr_step_str = _clean_step(act_row.get(step_col, "")) or str(wip_idx + 1)
            curr_num = _step_to_int(curr_step_str)
            pct = min(int((curr_num / float(denom)) * 100), 99)
            fco_state = str(act_row.get(fco_col, "")).strip().upper()
            desc_s = str(act_row.get(desc_col, "")).strip()
            status_txt = f"HOLD: {desc_s}" if fco_state == "HOLD" else desc_s

        prev_step_str, is_new_ko = _reconstruct_prev_step(w_grp, df_logs, wid_s, step_col, fco_col, cutoff_dt)
        prev_num = _step_to_int(prev_step_str)
        delta_steps = max(0, curr_num - prev_num)

        is_due_soon = False
        if not is_shipped and est_raw:
            est_dt = _parse_dt(est_raw)
            if est_dt and (est_dt.date() - today_date).days < 7:
                is_due_soon = True

        lot_lbl = _extract_lot_label(wid_s)
        g_key = (shuttle, team)
        if g_key not in shuttle_groups:
            shuttle_groups[g_key] = {
                "shuttle": shuttle,
                "lot_lbl": lot_lbl,
                "owner": owner,
                "team": team,
                "shipped_cnt": 0,
                "wip_wafers": [],
                "shipped_wafers": [],
            }
        if is_shipped:
            shuttle_groups[g_key]["shipped_cnt"] += 1
            shuttle_groups[g_key]["shipped_wafers"].append({
                "wid": wid_s,
                "short_id": _short_wafer_id(wid_s),
                "step_disp": f"{curr_num}/{denom}",
                "curr_step": curr_step_str,
                "curr_num": curr_num,
                "prev_step": prev_step_str,
                "prev_num": prev_num,
                "delta": delta_steps,
                "is_new_ko": is_new_ko,
                "status": status_txt,
                "pct": 100,
                "next_wk": "Done",
                "ship_mmdd": f"{actual_ship_dt.month}/{actual_ship_dt.day}" if actual_ship_dt else _format_mmdd(est_raw),
                "is_shipped": True,
                "shipped_this_week": shipped_this_week,
                "is_due_soon": False,
                "is_hold": False,
            })
            if shipped_this_week:
                this_week_shipped_list.append({
                    "shuttle": shuttle,
                    "wid": wid_s,
                    "prev_step": prev_step_str,
                    "curr_step": curr_step_str,
                    "delta": delta_steps,
                    "ship_mmdd": f"{actual_ship_dt.month}/{actual_ship_dt.day}" if actual_ship_dt else "",
                })
        else:
            w_item = {
                "wid": wid_s,
                "short_id": _short_wafer_id(wid_s),
                "step_disp": f"{curr_num}/{denom}",
                "curr_step": curr_step_str,
                "curr_num": curr_num,
                "prev_step": prev_step_str,
                "prev_num": prev_num,
                "delta": delta_steps,
                "is_new_ko": is_new_ko,
                "status": status_txt,
                "pct": pct,
                "next_wk": _suggest_next_week_stage(curr_step_str, is_15, False),
                "ship_mmdd": _format_mmdd(est_raw),
                "is_shipped": False,
                "is_due_soon": is_due_soon,
                "is_hold": (fco_state == "HOLD"),
                "is_15": is_15,
                "shuttle": shuttle,
                "section": _get_section_name(curr_step_str, is_15),
                "x_curr": _step_to_x_pos(curr_step_str, is_15),
                "x_prev": _step_to_x_pos("1" if is_new_ko else prev_step_str, is_15),
            }
            shuttle_groups[g_key]["wip_wafers"].append(w_item)
            ksr_wip_list.append(w_item)

    # 建立 16:9 寬螢幕簡報
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    # =====================================================================
    # Slide 1: CMOS Active Interposer Status
    # =====================================================================
    s1 = prs.slides.add_slide(blank_layout)

    # 左上圖例
    leg1 = s1.shapes.add_textbox(Inches(0.35), Inches(0.14), Inches(2.6), Inches(0.72))
    tf_l1 = leg1.text_frame
    tf_l1.margin_left = tf_l1.margin_top = 0
    for idx, (l_txt, l_col) in enumerate([
        ("■ 綠: Normal Run", (0, 153, 68)),
        ("■ 紫: Hold Wafer", (146, 39, 143)),
        ("■ 紅: Super Hot Run", (192, 0, 0)),
    ]):
        p = tf_l1.paragraphs[0] if idx == 0 else tf_l1.add_paragraph()
        r = p.add_run()
        r.text = l_txt
        r.font.name = "Microsoft JhengHei"
        r.font.size = Pt(10.5)
        r.font.bold = True
        r.font.color.rgb = RGBColor(*l_col)

    # 置中大標題 + 金色分隔線
    tb_t1 = s1.shapes.add_textbox(Inches(3.0), Inches(0.20), Inches(7.33), Inches(0.55))
    p_t1 = tb_t1.text_frame.paragraphs[0]
    p_t1.alignment = PP_ALIGN.CENTER
    r_t1 = p_t1.add_run()
    r_t1.text = "CMOS Active Interposer Status"
    r_t1.font.name = "Microsoft JhengHei"
    r_t1.font.size = Pt(26)
    r_t1.font.bold = True
    r_t1.font.color.rgb = RGBColor(179, 0, 0)

    div1 = s1.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(0.35), Inches(0.90), Inches(12.98), Inches(0.90))
    div1.line.color.rgb = RGBColor(184, 134, 11)
    div1.line.width = Pt(2.5)

    # 準備第 1 頁表格資料列
    slide1_groups = []
    for _, g_info in shuttle_groups.items():
        wips = sorted(g_info["wip_wafers"], key=lambda x: x["curr_num"], reverse=True)
        if wips:
            chosen = [wips[0]] if only_leading_wafer else wips
            slide1_groups.append((g_info, chosen))
        else:
            # 若該組無在製中、但有本週剛出貨的晶圓，依範本列出代表完成列
            recent_sh = [sw for sw in g_info["shipped_wafers"] if sw.get("shipped_this_week")]
            if recent_sh:
                slide1_groups.append((g_info, [recent_sh[-1]]))

    total_data_rows = sum(len(rows) for _, rows in slide1_groups)
    n_rows = 2 + max(total_data_rows, 1)
    n_cols = 10

    col_widths = [1.45, 0.78, 2.32, 0.85, 0.88, 2.15, 1.40, 1.15, 0.88, 0.77]
    row_h = min(0.48, max(0.32, 4.6 / float(n_rows)))
    tbl_shape = s1.shapes.add_table(n_rows, n_cols, Inches(0.35), Inches(1.05), Inches(sum(col_widths)), Inches(row_h * n_rows))
    table = tbl_shape.table

    # 套用內建乾淨格線樣式 (No Style, Table Grid)，不觸發修復警告
    tbl_pr = table._tbl.tblPr
    style_id_el = tbl_pr.find(qn("a:tableStyleId"))
    if style_id_el is not None:
        style_id_el.text = "{5940675A-B579-460E-94D1-54222C63F5DA}"

    for c_i, w_in in enumerate(col_widths):
        table.columns[c_i].width = Inches(w_in)

    # 雙層合併表頭 (重現範本「目前龍頭Wafer」跨欄結構)
    table.cell(0, 3).merge(table.cell(0, 6))
    for c_i in [0, 1, 2, 7, 8, 9]:
        table.cell(0, c_i).merge(table.cell(1, c_i))

    top_headers = {
        0: "Lot ID",
        1: "Owner",
        2: "團隊 (or split test)",
        3: "目前龍頭Wafer" if only_leading_wafer else "在製 Wafer 明細",
        7: "下週進度",
        8: "預估出貨日",
        9: "已完成",
    }
    sub_headers = {3: "ID", 4: "Step", 5: "Status", 6: "進度條"}

    for r_i in [0, 1]:
        for c_i in range(n_cols):
            c_obj = table.cell(r_i, c_i)
            c_obj.fill.solid()
            c_obj.fill.fore_color.rgb = RGBColor(242, 244, 247)

    for c_i, h_txt in top_headers.items():
        _set_cell_text(table.cell(0, c_i), h_txt, font_size=10.5, bold=True, color=(52, 58, 64))
    for c_i, h_txt in sub_headers.items():
        _set_cell_text(table.cell(1, c_i), h_txt, font_size=10, bold=True, color=(73, 80, 87))

    if not slide1_groups:
        table.cell(2, 0).merge(table.cell(2, 9))
        _set_cell_text(table.cell(2, 0), "目前無在製中或本週新出貨晶圓", font_size=11)
    else:
        curr_r = 2
        for g_info, w_rows in slide1_groups:
            span = len(w_rows)
            if span > 1:
                for mc in [0, 1, 2, 9]:
                    table.cell(curr_r, mc).merge(table.cell(curr_r + span - 1, mc))

            lot_title = f"{g_info['shuttle']}\n({g_info['lot_lbl']})" if g_info["lot_lbl"] else g_info["shuttle"]
            ship_cnt_disp = f"已完成{g_info['shipped_cnt']}" if (w_rows[0].get("is_shipped") and g_info["shipped_cnt"] > 0) else (str(g_info["shipped_cnt"]) if g_info["shipped_cnt"] > 0 else "N")

            for mc in [0, 1, 2, 9]:
                table.cell(curr_r, mc).fill.solid()
                table.cell(curr_r, mc).fill.fore_color.rgb = RGBColor(255, 255, 255)

            _set_cell_text(table.cell(curr_r, 0), lot_title, font_size=10, bold=True, color=(13, 110, 253))
            _set_cell_text(table.cell(curr_r, 1), g_info["owner"], font_size=10)
            _set_cell_text(table.cell(curr_r, 2), g_info["team"], font_size=9.5)
            _set_cell_text(table.cell(curr_r, 9), ship_cnt_disp, font_size=10, bold=True, color=(13, 110, 253) if g_info["shipped_cnt"] > 0 else (108, 117, 125))

            for sub_i, wr in enumerate(w_rows):
                rr = curr_r + sub_i
                bg_rgb = (255, 243, 205) if wr.get("is_due_soon") else ((248, 215, 218) if wr.get("is_hold") else (255, 255, 255))
                for cc in range(3, 9):
                    table.cell(rr, cc).fill.solid()
                    table.cell(rr, cc).fill.fore_color.rgb = RGBColor(*bg_rgb)

                adv_tag = f" (+{wr['delta']})" if wr.get("delta", 0) > 0 else (" (New)" if wr.get("is_new_ko") else "")
                _set_cell_text(table.cell(rr, 3), wr["short_id"], font_size=10, bold=wr.get("is_due_soon", False))
                _set_cell_text(table.cell(rr, 4), f"{wr['step_disp']}{adv_tag}", font_size=9.5, bold=True)
                _set_cell_text(
                    table.cell(rr, 5),
                    wr["status"],
                    font_size=9.5,
                    bold=wr.get("is_hold", False),
                    color=(146, 39, 143) if wr.get("is_hold") else (33, 37, 41),
                    align=PP_ALIGN.LEFT,
                )
                _set_progress_cell(table.cell(rr, 6), wr["pct"], is_done=wr.get("is_shipped", False))
                _set_cell_text(table.cell(rr, 7), wr["next_wk"], font_size=9.5, bold=True, color=(11, 114, 133))
                _set_cell_text(table.cell(rr, 8), wr["ship_mmdd"], font_size=10, bold=wr.get("is_due_soon", False))

            curr_r += span

    # 底部可編輯備註區 (Kick-off / Next Week)
    note_y = min(6.25, 1.15 + row_h * n_rows + 0.12)
    tb_note = s1.shapes.add_textbox(Inches(0.35), Inches(note_y), Inches(12.6), Inches(7.35 - note_y))
    tf_n = tb_note.text_frame
    tf_n.word_wrap = True
    bank_summary = "、".join(bank_wafer_names[:8]) + (" ..." if len(bank_wafer_names) > 8 else "") if bank_wafer_names else "無待下線 Bank 晶圓"
    due_lots = [f"{w['shuttle']}({w['short_id']} 預估 {w['ship_mmdd']})" for w in ksr_wip_list if w.get("is_due_soon")]
    next_wk_summary = "、".join(due_lots) if due_lots else "依各站排程持續推進（可雙擊此處補充報告重點）"

    for idx, (prefix, body) in enumerate([
        ("Kick-off / Bank 待下線: ", bank_summary),
        ("Next Week 重點關注: ", next_wk_summary),
    ]):
        p = tf_n.paragraphs[0] if idx == 0 else tf_n.add_paragraph()
        r1 = p.add_run()
        r1.text = prefix
        r1.font.name = "Microsoft JhengHei"
        r1.font.size = Pt(11)
        r1.font.bold = True
        r1.font.color.rgb = RGBColor(179, 0, 0) if idx == 1 else RGBColor(33, 37, 41)

        r2 = p.add_run()
        r2.text = body
        r2.font.name = "Microsoft JhengHei"
        r2.font.size = Pt(11)
        r2.font.color.rgb = RGBColor(52, 58, 64)

    # =====================================================================
    # Slide 2: Wafer in Process by Stage (含上週 ➔ 本週進度前進軌跡)
    # =====================================================================
    s2 = prs.slides.add_slide(blank_layout)

    leg2 = s2.shapes.add_textbox(Inches(0.35), Inches(0.10), Inches(3.6), Inches(0.80))
    tf_l2 = leg2.text_frame
    tf_l2.margin_left = tf_l2.margin_top = 0
    for idx, (l_txt, l_col) in enumerate([
        ("■ 綠: Normal Run", (0, 153, 68)),
        ("■ 紫: Hold Wafer", (146, 39, 143)),
        (f"➔ 藍箭頭: 上週({cutoff_dt.strftime('%m/%d')}) ➔ 本週推進", (13, 110, 253)),
        ("■ 紅: Impact區間 or 報廢", (217, 83, 79)),
    ]):
        p = tf_l2.paragraphs[0] if idx == 0 else tf_l2.add_paragraph()
        r = p.add_run()
        r.text = l_txt
        r.font.name = "Microsoft JhengHei"
        r.font.size = Pt(9.5)
        r.font.bold = True
        r.font.color.rgb = RGBColor(*l_col)

    tb_t2 = s2.shapes.add_textbox(Inches(3.5), Inches(0.20), Inches(6.33), Inches(0.55))
    p_t2 = tb_t2.text_frame.paragraphs[0]
    p_t2.alignment = PP_ALIGN.CENTER
    r_t2 = p_t2.add_run()
    r_t2.text = "Wafer in Process by Stage"
    r_t2.font.name = "Microsoft JhengHei"
    r_t2.font.size = Pt(26)
    r_t2.font.bold = True
    r_t2.font.color.rgb = RGBColor(179, 0, 0)

    div2 = s2.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(0.35), Inches(0.92), Inches(12.98), Inches(0.92))
    div2.line.color.rgb = RGBColor(184, 134, 11)
    div2.line.width = Pt(2.5)

    # KSR 座標轉換 (吋)
    c_left = 0.55
    c_right = 12.25
    c_span = c_right - c_left
    sec_y = 1.38
    axis_y = 3.92

    def to_in_x(vx):
        return c_left + (vx / 100.0) * c_span

    sections_meta = [
        ("W2W Bonding", S_POS["w2w_s"], S_POS["grind_s"]),
        ("Grinding", S_POS["grind_s"], S_POS["etch_s"]),
        ("TSV Etch Section", S_POS["etch_s"], S_POS["ecp_s"]),
        ("TSV Cu ECP", S_POS["ecp_s"], S_POS["tpad_s"]),
        ("T-Pad", S_POS["tpad_s"], S_POS["bump_s"]),
        ("Bumping Section", S_POS["bump_s"], S_POS["dice_s"]),
        ("Dicing", S_POS["dice_s"], S_POS["end"]),
    ]

    any_10 = any(not w.get("is_15", True) for w in ksr_wip_list)
    any_15 = any(w.get("is_15", True) for w in ksr_wip_list) or (not ksr_wip_list)
    if any_15 and not any_10:
        b_ticks = [("1", 0.0), ("27", 15.5), ("37", 25.0), ("61", 45.5), ("69", 56.0), ("93", 71.0), ("112", 88.5), ("116", 100.0)]
    elif any_10 and not any_15:
        b_ticks = [("1", 0.0), ("27", 15.5), ("37", 25.0), ("61", 45.5), ("68", 56.0), ("69", 71.0), ("88", 88.5), ("92", 100.0)]
    else:
        b_ticks = [("1", 0.0), ("27", 15.5), ("37", 25.0), ("61", 45.5), ("69", 56.0), ("69/93", 71.0), ("88/112", 88.5), ("92/116", 100.0)]

    # 彙整每個站點的晶圓以繪製本週長條
    step_groups = {}
    for w in ksr_wip_list:
        k = (w["curr_step"], w["section"])
        if k not in step_groups:
            step_groups[k] = {"step": w["curr_step"], "section": w["section"], "x_pos": w["x_curr"], "items": [], "desc": w["status"]}
        step_groups[k]["items"].append(w)

    sorted_bars = sorted(step_groups.values(), key=lambda g: g["x_pos"])
    for b in sorted_bars:
        b["draw_x"] = to_in_x(b["x_pos"])
    # 同區間防重疊微調
    for idx_b in range(1, len(sorted_bars)):
        if sorted_bars[idx_b]["draw_x"] - sorted_bars[idx_b - 1]["draw_x"] < 0.18:
            sorted_bars[idx_b]["draw_x"] = sorted_bars[idx_b - 1]["draw_x"] + 0.18

    active_xs = [b["draw_x"] for b in sorted_bars]

    # 繪製區間垂直虛線與灰色邊界站號
    for b_lbl, b_vx in b_ticks:
        bx = to_in_x(b_vx)
        vline = s2.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(bx), Inches(1.05), Inches(bx), Inches(4.25))
        vline.line.color.rgb = RGBColor(210, 214, 218)
        vline.line.width = Pt(1.2)
        vline.line.dash_style = MSO_LINE_DASH_STYLE.DASH

        if all(abs(bx - ax) > 0.24 for ax in active_xs):
            tb_b = s2.shapes.add_textbox(Inches(bx - 0.25), Inches(axis_y + 0.04), Inches(0.50), Inches(0.24))
            pb = tb_b.text_frame.paragraphs[0]
            pb.alignment = PP_ALIGN.CENTER
            rb = pb.add_run()
            rb.text = b_lbl
            rb.font.name = "Arial"
            rb.font.size = Pt(9.5)
            rb.font.color.rgb = RGBColor(150, 150, 150)

    # 繪製上方 7 大製程區間雙向箭頭與標題
    for sec_name, sv1, sv2 in sections_meta:
        sx1 = to_in_x(sv1) + 0.05
        sx2 = to_in_x(sv2) - 0.05
        sline = s2.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(sx1), Inches(sec_y), Inches(sx2), Inches(sec_y))
        sline.line.color.rgb = RGBColor(102, 102, 102)
        sline.line.width = Pt(1.3)
        _add_arrow_ends(sline.line, head=True, tail=True)

        tb_sec = s2.shapes.add_textbox(Inches(sx1), Inches(sec_y - 0.30), Inches(sx2 - sx1), Inches(0.26))
        ps = tb_sec.text_frame.paragraphs[0]
        ps.alignment = PP_ALIGN.CENTER
        rs = ps.add_run()
        rs.text = sec_name
        rs.font.name = "Arial"
        rs.font.size = Pt(10.5)
        rs.font.bold = True
        rs.font.color.rgb = RGBColor(110, 110, 110)

    # 繪製黑色主 X 軸箭頭
    x_axis = s2.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(c_left - 0.12), Inches(axis_y), Inches(c_right + 0.22), Inches(axis_y))
    x_axis.line.color.rgb = RGBColor(0, 0, 0)
    x_axis.line.width = Pt(1.8)
    _add_arrow_ends(x_axis.line, head=False, tail=True)

    for lbl_txt, dy in [("片數", -0.28), ("Step", 0.04)]:
        tb_ax = s2.shapes.add_textbox(Inches(c_right + 0.25), Inches(axis_y + dy), Inches(0.65), Inches(0.25))
        r_ax = tb_ax.text_frame.paragraphs[0].add_run()
        r_ax.text = lbl_txt
        r_ax.font.name = "Microsoft JhengHei"
        r_ax.font.size = Pt(10.5)
        r_ax.font.bold = True
        r_ax.font.color.rgb = RGBColor(0, 0, 0)

    # 繪製本週在製長條圖
    max_bar_cnt = max([len(b["items"]) for b in sorted_bars] + [4])
    unit_bar_h = 1.15 / float(max_bar_cnt)
    bar_w_in = 0.13
    last_lbl_x = -99.0

    for b in sorted_bars:
        bx = b["draw_x"]
        items = b["items"]
        normal_cnt = sum(1 for it in items if not it.get("is_hold"))
        hold_cnt = sum(1 for it in items if it.get("is_hold"))

        curr_by = axis_y
        for cnt_seg, rgb_seg in [(normal_cnt, (0, 153, 68)), (hold_cnt, (146, 39, 143))]:
            if cnt_seg <= 0:
                continue
            sh_h = cnt_seg * unit_bar_h
            rect = s2.shapes.add_shape(
                MSO_SHAPE.RECTANGLE,
                Inches(bx - bar_w_in / 2.0),
                Inches(curr_by - sh_h),
                Inches(bar_w_in),
                Inches(sh_h),
            )
            rect.fill.solid()
            rect.fill.fore_color.rgb = RGBColor(*rgb_seg)
            rect.line.color.rgb = RGBColor(0, 0, 0)
            rect.line.width = Pt(1.0)
            curr_by -= sh_h

        # 長條頂端片數
        tb_cnt = s2.shapes.add_textbox(Inches(bx - 0.20), Inches(curr_by - 0.25), Inches(0.40), Inches(0.24))
        pc = tb_cnt.text_frame.paragraphs[0]
        pc.alignment = PP_ALIGN.CENTER
        rc = pc.add_run()
        rc.text = str(len(items))
        rc.font.name = "Arial"
        rc.font.size = Pt(10.5)
        rc.font.bold = True
        rc.font.color.rgb = RGBColor(0, 0, 0)

        # X 軸下方站號 (若太近自動上下錯開)
        tier_dy = 0.04 if (bx - last_lbl_x >= 0.28) else 0.22
        if tier_dy == 0.04:
            last_lbl_x = bx
        else:
            tick = s2.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(bx), Inches(axis_y), Inches(bx), Inches(axis_y + 0.21))
            tick.line.color.rgb = RGBColor(85, 85, 85)
            tick.line.width = Pt(1.0)

        tb_st = s2.shapes.add_textbox(Inches(bx - 0.24), Inches(axis_y + tier_dy), Inches(0.48), Inches(0.24))
        pst = tb_st.text_frame.paragraphs[0]
        pst.alignment = PP_ALIGN.CENTER
        rst = pst.add_run()
        rst.text = str(b["step"])
        rst.font.name = "Arial"
        rst.font.size = Pt(9.5)
        rst.font.bold = True
        rst.font.color.rgb = RGBColor(0, 0, 0)

    # 繪製「上週 ➔ 本週」推進軌跡箭頭 (合併相同起訖站點的推進軌跡保持畫面清爽)
    prog_tracks = {}
    for w in ksr_wip_list:
        if w.get("delta", 0) > 0 or w.get("is_new_ko"):
            tk = (w["prev_step"] if not w["is_new_ko"] else "New", w["curr_step"])
            if tk not in prog_tracks:
                prog_tracks[tk] = {
                    "x1": to_in_x(w["x_prev"]),
                    "x2": to_in_x(w["x_curr"]),
                    "p_lbl": "New" if w["is_new_ko"] else w["prev_step"],
                    "c_lbl": w["curr_step"],
                    "lots": [],
                }
            lot_short = _extract_lot_label(w["wid"]).replace(" ", "") or w["short_id"]
            if lot_short not in prog_tracks[tk]["lots"]:
                prog_tracks[tk]["lots"].append(lot_short)

    for idx_tr, tr in enumerate(list(prog_tracks.values())[:6]):
        lane_y = 1.66 + (idx_tr % 4) * 0.22
        x1_in = tr["x1"]
        x2_in = max(tr["x2"], x1_in + 0.18)

        # 上週位置空心起點圓點
        dot = s2.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x1_in - 0.045), Inches(lane_y - 0.045), Inches(0.09), Inches(0.09))
        dot.fill.solid()
        dot.fill.fore_color.rgb = RGBColor(255, 255, 255)
        dot.line.color.rgb = RGBColor(108, 117, 125)
        dot.line.width = Pt(1.2)

        # 藍色推進箭頭
        arr = s2.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1_in + 0.05), Inches(lane_y), Inches(x2_in - 0.02), Inches(lane_y))
        arr.line.color.rgb = RGBColor(13, 110, 253)
        arr.line.width = Pt(1.6)
        _add_arrow_ends(arr.line, head=False, tail=True)

        # 推進標籤
        lbl_t = f"{'/'.join(tr['lots'])}: {tr['p_lbl']}➔{tr['c_lbl']}"
        mid_x = (x1_in + x2_in) / 2.0
        tb_tr = s2.shapes.add_textbox(Inches(max(0.35, mid_x - 0.85)), Inches(lane_y - 0.20), Inches(1.70), Inches(0.20))
        ptr = tb_tr.text_frame.paragraphs[0]
        ptr.alignment = PP_ALIGN.CENTER
        rtr = ptr.add_run()
        rtr.text = lbl_t
        rtr.font.name = "Microsoft JhengHei"
        rtr.font.size = Pt(8.5)
        rtr.font.bold = True
        rtr.font.color.rgb = RGBColor(13, 110, 253)

    # =====================================================================
    # Slide 2 下半部：深色圓角卡片 (依站點呈現 Wafer 明細 + 上週➔本週推進步數)
    # =====================================================================
    cards_data = []
    for b in sorted_bars:
        cards_data.append({
            "title": f"Step {b['step']}  |  {b['section']} ({len(b['items'])} 片)",
            "subtitle": b["desc"],
            "is_shipped_card": False,
            "wafers": b["items"],
        })

    if this_week_shipped_list:
        cards_data.append({
            "title": f"本週完成出貨  |  Shipped ({len(this_week_shipped_list)} 片)",
            "subtitle": "Dicing Done & Shipped This Week",
            "is_shipped_card": True,
            "wafers": this_week_shipped_list,
        })

    if cards_data:
        max_cols = min(4, len(cards_data))
        n_card_rows = (len(cards_data) + max_cols - 1) // max_cols
        gap_x = 0.18
        gap_y = 0.14
        usable_w = 12.63
        card_w = (usable_w - gap_x * (max_cols - 1)) / float(max_cols)
        card_top_start = 4.46
        card_h = min(2.75, (7.32 - card_top_start - gap_y * max(0, n_card_rows - 1)) / float(max(1, n_card_rows)))

        for c_idx, c_info in enumerate(cards_data[:8]):
            r_pos = c_idx // max_cols
            c_pos = c_idx % max_cols
            cx = 0.35 + c_pos * (card_w + gap_x)
            cy = card_top_start + r_pos * (card_h + gap_y)

            card_sh = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(cy), Inches(card_w), Inches(card_h))
            card_sh.adjustments[0] = 0.05
            card_sh.fill.solid()
            card_sh.fill.fore_color.rgb = RGBColor(33, 37, 41)
            card_sh.line.color.rgb = RGBColor(13, 110, 253) if c_info["is_shipped_card"] else RGBColor(73, 80, 87)
            card_sh.line.width = Pt(1.2)

            tf_c = card_sh.text_frame
            tf_c.word_wrap = True
            tf_c.vertical_anchor = MSO_ANCHOR.TOP
            tf_c.margin_left = Inches(0.12)
            tf_c.margin_right = Inches(0.10)
            tf_c.margin_top = Inches(0.08)
            tf_c.margin_bottom = Inches(0.06)

            # 卡片標題 (金黃色，重現範本深色提示卡風格)
            p0 = tf_c.paragraphs[0]
            r0 = p0.add_run()
            r0.text = c_info["title"]
            r0.font.name = "Microsoft JhengHei"
            r0.font.size = Pt(10.5)
            r0.font.bold = True
            r0.font.color.rgb = RGBColor(116, 192, 252) if c_info["is_shipped_card"] else RGBColor(255, 212, 59)

            # 站點描述副標題
            p1 = tf_c.add_paragraph()
            r1 = p1.add_run()
            r1.text = c_info["subtitle"]
            r1.font.name = "Microsoft JhengHei"
            r1.font.size = Pt(8.5)
            r1.font.color.rgb = RGBColor(185, 192, 199)

            # 每片晶圓與上週➔本週進度比較
            for w_it in c_info["wafers"]:
                pw = tf_c.add_paragraph()
                dot_col = (116, 192, 252) if c_info["is_shipped_card"] else ((229, 153, 247) if w_it.get("is_hold") else (40, 199, 111))

                rd = pw.add_run()
                rd.text = "● "
                rd.font.name = "Arial"
                rd.font.size = Pt(9)
                rd.font.color.rgb = RGBColor(*dot_col)

                rn = pw.add_run()
                rn.text = f"{w_it['shuttle']} ({w_it['wid']})"
                rn.font.name = "Microsoft JhengHei"
                rn.font.size = Pt(9)
                rn.font.bold = True
                rn.font.color.rgb = RGBColor(255, 255, 255)

                pa = tf_c.add_paragraph()
                ra = pa.add_run()
                if c_info["is_shipped_card"]:
                    ra.text = f"   ↳ 上週 Step {w_it['prev_step']} ➔ Done 已出貨 ({w_it['ship_mmdd']})"
                    ra.font.color.rgb = RGBColor(116, 192, 252)
                elif w_it.get("is_new_ko"):
                    ra.text = f"   ↳ 本週新下線 (New) ➔ 本週 Step {w_it['curr_step']}"
                    ra.font.color.rgb = RGBColor(255, 224, 102)
                elif w_it.get("delta", 0) > 0:
                    ra.text = f"   ↳ 上週 Step {w_it['prev_step']} ➔ 本週 Step {w_it['curr_step']} (+{w_it['delta']} 步)"
                    ra.font.color.rgb = RGBColor(105, 219, 124)
                else:
                    hold_tag = " [HOLD]" if w_it.get("is_hold") else " (持平)"
                    ra.text = f"   ↳ 上週 Step {w_it['prev_step']} ➔ 本週 Step {w_it['curr_step']}{hold_tag}"
                    ra.font.color.rgb = RGBColor(229, 153, 247) if w_it.get("is_hold") else RGBColor(173, 181, 189)

                ra.font.name = "Microsoft JhengHei"
                ra.font.size = Pt(8.5)
                ra.font.bold = True

    out_buf = BytesIO()
    prs.save(out_buf)
    return out_buf.getvalue()

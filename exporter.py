# -*- coding: utf-8 -*-
"""
原模板保真 Excel 导出模块：
直接加载 assets/填写模板.xlsx，仅写入目标单元格值，100% 保留原表格字体、框线、列宽、行高与合并单元格。
"""
import copy
import os
import re
import sys
import openpyxl


def resource_path(relative_path: str) -> str:
    """兼容开发环境与 PyInstaller 打包后的资源路径解析。"""
    base_dir = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    candidate = os.path.join(base_dir, relative_path)
    if os.path.exists(candidate):
        return candidate
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), relative_path)


def strip_zero(val) -> str:
    """去除月份/日期前导 0，仅保留纯数字。"""
    s = str(val if val is not None else "").strip()
    if not s:
        return ""
    digits = re.sub(r"[^\d]", "", s)
    if not digits:
        return s
    n = int(digits)
    return "" if n <= 0 else str(n)


def fmt_ym(year, month) -> str:
    y = str(year if year is not None else "").strip()
    m = strip_zero(month)
    if not y and not m:
        return ""
    return f"{y}年{m}月"


def fmt_ymd(year, month, day) -> str:
    y = str(year if year is not None else "").strip()
    m = strip_zero(month)
    d = strip_zero(day)
    if not y and not m and not d:
        return ""
    return f"{y}年{m}月{d}日"


def ensure_wrap(cell) -> None:
    """在保留原有水平/垂直对齐方式的前提下开启自动换行。"""
    al = copy.copy(cell.alignment)
    al.wrap_text = True
    cell.alignment = al


def sanitize_filename(name: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|]', "_", str(name or "入团志愿书")).strip()
    return cleaned or "入团志愿书"


def export_to_excel(data: dict, output_path: str, template_path: str = None) -> str:
    """
    将 7 页表单数据写入原版 填写模板.xlsx 并保存到 output_path。
    不覆盖原模板的字体、框线、合并单元格、列宽与行高。
    """
    tpl = template_path or resource_path(os.path.join("assets", "填写模板.xlsx"))
    wb = openpyxl.load_workbook(tpl)

    cover = data.get("cover", {})
    applicant_name = str(cover.get("applicantName", "")).strip()

    # ================= 封面 =================
    ws_cover = wb["封面"]
    ws_cover["B2"].value = str(cover.get("memberId", "")).strip()
    ws_cover["B3"].value = applicant_name

    # ================= 第一页 =================
    ws1 = wb["第一页"]
    p1 = data.get("page1", {})
    ws1["B2"].value = applicant_name
    ws1["D2"].value = str(p1.get("gender", "")).strip()
    ws1["B3"].value = str(p1.get("ethnicity", "")).strip()
    ws1["D3"].value = fmt_ym(p1.get("birthYear"), p1.get("birthMonth"))
    ws1["B4"].value = str(p1.get("nativePlace", "")).strip()
    ws1["D4"].value = "大学生"
    ws1["B5"].value = str(p1.get("phone", "")).strip()
    ws1["D5"].value = str(p1.get("email", "")).strip()
    ws1["B6"].value = str(p1.get("idNumber", "")).strip()
    ws1["B6"].number_format = "@"  # 强制文本格式，防止18位身份证号变科学计数法
    ws1["B7"].value = "南京医科大学"
    ws1["B8"].value = str(p1.get("address", "")).strip()

    exps = p1.get("experiences", [])
    for i in range(3):
        row_num = 11 + i
        item = exps[i] if i < len(exps) else {}
        s_str = fmt_ym(item.get("startYear"), item.get("startMonth"))
        e_str = fmt_ym(item.get("endYear"), item.get("endMonth"))
        ws1[f"A{row_num}"].value = f"{s_str} 至 {e_str}" if (s_str or e_str) else ""
        ws1[f"B{row_num}"].value = str(item.get("detail", "")).strip()
        ws1[f"D{row_num}"].value = str(item.get("witness", "")).strip()

    exp_last = p1.get("experienceLast", {})
    last_start = fmt_ym(exp_last.get("startYear"), exp_last.get("startMonth"))
    ws1["A14"].value = f"{last_start}至今" if last_start else ""
    ws1["B14"].value = "江苏省南京市南京医科大学\n    第二临床医学院五年制临床医学专业学生"
    ws1["D14"].value = str(exp_last.get("witness", "")).strip()
    ws1["A19"].value = None  # 清理模板底部提示文字

    # ================= 第二页 =================
    ws2 = wb["第二页"]
    courses = data.get("page2", {}).get("courses", [])
    for i in range(8):
        row_num = 3 + i
        c = courses[i] if i < len(courses) else {}
        ws2[f"A{row_num}"].value = fmt_ymd(c.get("year"), c.get("month"), c.get("day"))
        ws2[f"B{row_num}"].value = "南京医科大学"
        content = str(c.get("content", "")).strip()
        ws2[f"C{row_num}"].value = f"第{i + 1}讲：《{content}》"
        try:
            hours = int(c.get("hours", 1))
        except (TypeError, ValueError):
            hours = 1
        ws2[f"D{row_num}"].value = hours
        ws2[f"E{row_num}"].value = str(c.get("witness", "")).strip()

    # ================= 第三页 =================
    ws3 = wb["第三页"]
    p3 = data.get("page3", {})
    awards_lines = []
    for a in p3.get("awards", []):
        ay = str(a.get("year", "")).strip()
        am = strip_zero(a.get("month"))
        ac = str(a.get("content", "")).strip()
        if ay or am or ac:
            awards_lines.append(f"{fmt_ym(ay, am)}，获得{ac}")
    ws3["B2"].value = "\n".join(awards_lines) if awards_lines else "无"
    ensure_wrap(ws3["B2"])

    punishment = str(p3.get("punishment", "")).strip()
    ws3["B3"].value = punishment if punishment else "无"
    ensure_wrap(ws3["B3"])

    remarks = str(p3.get("remarks", "")).strip()
    ws3["B4"].value = remarks if remarks else "无"
    ensure_wrap(ws3["B4"])

    # ================= 第四页 =================
    ws4 = wb["第四页"]
    p4 = data.get("page4", {})
    raw_body = str(p4.get("body", "")).strip()
    if raw_body:
        body_lines = [f"        {line.strip()}" if line.strip() else "" for line in raw_body.splitlines()]
        formatted_body = "\n".join(body_lines)
    else:
        formatted_body = "        "
    ws4["A3"].value = (
        "       我志愿加入中国共产主义青年团。\n"
        f"{formatted_body}\n"
        "       请团组织考验、监督。\n"
        "       此致\n"
        "敬礼!"
    )
    ensure_wrap(ws4["A3"])

    shared_year = str(p4.get("year", "")).strip()
    shared_month = strip_zero(p4.get("month"))
    p4_date = fmt_ymd(shared_year, shared_month, p4.get("day"))
    ws4["A4"].value = (
        f"                                                                                                          本人签名：{applicant_name}\n"
        f"                                                                                                                          {p4_date}"
    )
    ensure_wrap(ws4["A4"])

    # ================= 第五页 =================
    ws5 = wb["第五页"]
    p5 = data.get("page5", {})
    intro1 = p5.get("intro1", {})
    intro2 = p5.get("intro2", {})
    unit_prefix = "江苏省南京市南京医科大学第二临床医学院"

    def build_unit(intro: dict) -> str:
        if intro.get("unitType") == "counselor":
            return f"{unit_prefix} 辅导员"
        grade = str(intro.get("grade", "")).strip()
        cls = str(intro.get("classNum", "")).strip()
        role = str(intro.get("role", "")).strip()
        return f"{unit_prefix}{grade}级五年制临床医学专业{cls}班团支部{role}"

    intro1_name = str(intro1.get("name", "")).strip()
    ws5["B2"].value = intro1_name
    ws5["D2"].value = str(intro1.get("phone", "")).strip()
    ws5["B3"].value = build_unit(intro1)
    intro1_prefix = (
        "作为任课老师和培养联系人，"
        if intro1.get("unitType") == "counselor"
        else "作为培养联系人，"
    )
    ws5["A4"].value = f"{intro1_prefix}{str(intro1.get('body', '')).strip()}"
    ensure_wrap(ws5["A4"])
    intro1_date = fmt_ymd(shared_year, shared_month, intro1.get("day"))
    ws5["A5"].value = (
        f"介绍人签名：{intro1_name}"
        f"                                                                               {intro1_date}"
    )

    intro2_name = str(intro2.get("name", "")).strip()
    ws5["B6"].value = intro2_name
    ws5["D6"].value = str(intro2.get("phone", "")).strip()
    ws5["B7"].value = build_unit(intro2)
    ws5["A8"].value = f"我同意第一介绍人{intro1_name}的意见，{str(intro2.get('body', '')).strip()}"
    ensure_wrap(ws5["A8"])
    intro2_date = fmt_ymd(shared_year, shared_month, intro2.get("day"))
    ws5["A9"].value = (
        f"介绍人签名：{intro2_name}"
        f"                                                                               {intro2_date}"
    )

    # ================= 第六页 =================
    ws6 = wb["第六页"]
    p6 = data.get("page6", {})
    meet_date = fmt_ymd(p6.get("meetYear"), p6.get("meetMonth"), p6.get("meetDay"))
    perf_raw = str(p6.get("performance", "")).strip()
    if perf_raw:
        perf_lines = [f"\u3000\u3000{line.strip()}" if line.strip() else "" for line in perf_raw.splitlines()]
        perf_formatted = "\n".join(perf_lines)
    else:
        perf_formatted = "\u3000\u3000"

    sign_date = fmt_ymd(shared_year, shared_month, p6.get("signDay"))
    ws6["A2"].value = (
        f"       我支部于 {meet_date}召开支部大会，讨论 {applicant_name} 的入团问题。会议认为（发展对象的主要表现）：\n"
        f"{perf_formatted}\n\n"
        f"        本支部应到团员{str(p6.get('shouldAttend', '')).strip()}名，"
        f"实到团员{str(p6.get('actualAttend', '')).strip()}名，"
        f"有表决权的团员{str(p6.get('votingCount', '')).strip()}名。"
        f"经无记名投票表决，赞成票{str(p6.get('approveCount', '')).strip()}张，"
        f"反对票{str(p6.get('opposeCount', '')).strip()}张，"
        f"弃权票{str(p6.get('abstainCount', '')).strip()}张，"
        f"大会同意吸收{applicant_name}为共青团员。\n\n"
        f"        支部名称：第二临床医学院{str(p6.get('branchGrade', '')).strip()}级五年制临床医学专业"
        f"{str(p6.get('branchClass', '')).strip()}班团支部\n"
        f"        支部书记签名：{str(p6.get('secretaryName', '')).strip()}"
        f"                                                                                {sign_date}"
    )
    ensure_wrap(ws6["A2"])

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    wb.save(output_path)
    return output_path

"""hr-risk 결과 엑셀 → HR 리스크 대시보드 HTML 2개

사용법:
    python build_dashboard.py <퇴직위험_결과_YYYYMM.xlsx> [--raw <원본 인사데이터.xlsx>] [--out <출력 폴더>]

만드는 파일:
    dashboard.html        HR 담당자용 (직원별 목록 + HR 기록)
    dashboard_share.html  공유용 (부서별 요약만, 개인 행·가명ID 없음, 스크립트 없이 보이는 정적 HTML)

규칙: 점수·등급은 다시 계산하지 않는다. 빈 위험등급은 전체 인원에 넣고 '미분류'로 표시한다.
"""
import argparse
import html
import json
import sys
from pathlib import Path

import pandas as pd

GRADES = ["상", "중", "하", "미분류"]
SMALL_TEAM = 5


def fail(msg):
    print(f"[중단] {msg}", file=sys.stderr)
    sys.exit(2)


def num(v, nd=1):
    try:
        if pd.isna(v):
            return None
        return round(float(v), nd)
    except (TypeError, ValueError):
        return None


def txt(v):
    return "" if v is None or (isinstance(v, float) and pd.isna(v)) else str(v)


def blocks(df):
    """빈 행으로 나뉜 표 묶음을 [{title, header, rows}]로 바꾼다."""
    out, cur = [], []
    for _, r in df.iterrows():
        vals = [txt(v) for v in r.tolist()]
        if all(v == "" for v in vals):
            if cur:
                out.append(cur)
            cur = []
        else:
            cur.append(vals)
    if cur:
        out.append(cur)
    res = []
    for b in out:
        title = ""
        if len([v for v in b[0] if v]) == 1 and len(b) > 1 and len([v for v in b[1] if v]) > 1:
            title = [v for v in b[0] if v][0]
            b = b[1:]
        width = max(len([v for v in row if v != ""]) and max(i for i, v in enumerate(row) if v != "") + 1 for row in b)
        res.append({"title": title, "header": b[0][:width], "rows": [row[:width] for row in b[1:]]})
    return res


def read_result(path):
    p = Path(path)
    if not p.exists():
        fail(f"결과 파일을 찾을 수 없습니다: {p}")
    xl = pd.read_excel(p, sheet_name=None, header=None, dtype=object)
    for sh in ["요약", "직원별"]:
        if sh not in xl:
            fail(f"결과 엑셀에 '{sh}' 시트가 없습니다. hr-risk 결과 파일이 맞는지 확인해 주세요.")
    summ = xl["요약"]
    summary = {txt(a): b for a, b in zip(summ.iloc[1:, 0], summ.iloc[1:, 1])}
    staff = pd.read_excel(p, sheet_name="직원별")
    org = pd.read_excel(p, sheet_name="조직별") if "조직별" in xl else None
    details = {sh: blocks(xl[sh]) for sh in ["가설과 검증", "데이터 점검", "한계와 조치"] if sh in xl}
    return summary, staff, org, details


def read_raw(path, asof):
    p = Path(path)
    if not p.exists():
        fail(f"원본 파일을 찾을 수 없습니다: {p}")
    xl = pd.read_excel(p, sheet_name=None, dtype={"employee_id": str})
    raw_asof = None
    ov = xl.get("개요")
    if ov is not None and ov.shape[1] >= 2:
        row = ov[ov.iloc[:, 0].astype(str).str.strip() == "기준일"]
        if len(row):
            raw_asof = pd.Timestamp(row.iloc[0, 1])
    emp = xl.get("v_employees_current")
    if raw_asof is None and emp is not None and "as_of" in emp.columns:
        raw_asof = pd.Timestamp(emp["as_of"].dropna().iloc[0])
    if raw_asof is None:
        fail("원본 데이터에서 기준일을 찾을 수 없어 같은 달 자료인지 확인할 수 없습니다. 원본 없이 다시 실행하거나 기준일을 확인해 주세요.")
    if raw_asof.normalize() != asof.normalize():
        fail(f"기준일 불일치: 결과 엑셀은 {asof:%Y-%m-%d}, 원본은 {raw_asof:%Y-%m-%d} 입니다. "
             "다른 달 자료를 섞지 않기 위해 대시보드를 만들지 않았습니다. 같은 달 파일을 넣어 주세요.")
    att = xl.get("v_attendance_monthly")
    if att is None or emp is None or "org_unit_name" not in emp.columns:
        return None, "원본에 월별 근태(v_attendance_monthly) 또는 부서 정보가 없어 추이를 그릴 수 없습니다."
    am = asof.strftime("%Y-%m")
    att = att[att["pay_month"].astype(str) <= am]  # 기준월 이후 근태는 쓰지 않는다
    att = att.merge(emp[["employee_id", "org_unit_name"]], on="employee_id", how="inner")
    months = sorted(att["pay_month"].astype(str).unique())[-12:]
    att = att[att["pay_month"].astype(str).isin(months)]
    team = att.groupby(["org_unit_name", "pay_month"])["overtime_hours"].mean().unstack()
    total = att.groupby("pay_month")["overtime_hours"].mean()
    trend = {
        "months": months,
        "total": [num(total.get(m)) for m in months],
        "teams": {t: [num(team.loc[t].get(m)) for m in months] for t in team.index},
    }
    return trend, None


def prepare(summary, staff):
    asof_s = txt(summary.get("기준일"))
    if not asof_s:
        fail("결과 엑셀 '요약' 시트에 기준일이 없습니다.")
    asof = pd.Timestamp(asof_s)
    g = staff.get("위험등급")
    if g is None:
        fail("결과 엑셀 '직원별' 시트에 '위험등급' 열이 없습니다.")
    # 빈 등급도 전체 인원에 포함하고 미분류로 표시한다
    staff = staff.copy()
    staff["위험등급"] = staff["위험등급"].where(staff["위험등급"].isin(["상", "중", "하"]), "미분류")
    return asof, staff


def employees_json(staff):
    def c(name):
        return staff[name] if name in staff.columns else pd.Series([None] * len(staff))
    out = []
    for i in range(len(staff)):
        out.append({
            "id": txt(c("가명ID").iloc[i]) or f"행{i + 1}",
            "div": txt(c("본부").iloc[i]), "team": txt(c("팀").iloc[i]) or "(부서 없음)",
            "title": txt(c("직급").iloc[i]), "tenure": num(c("근속(년)").iloc[i]),
            "grade": txt(c("위험등급").iloc[i]), "score": num(c("위험점수(순위용)").iloc[i]),
            "rank": num(c("확인순위").iloc[i], 0),
            "ot": num(c("최근3개월 초과근무(h/월)").iloc[i]), "otPrev": num(c("직전3개월 초과근무(h/월)").iloc[i]),
            "rating": txt(c("최근평가").iloc[i]), "ratingPrev": txt(c("직전평가").iloc[i]),
            "raise": num(c("최근 인상률(%)").iloc[i]), "leave": num(c("연차 사용률(%)").iloc[i], 0),
            "reason": txt(c("판단 근거").iloc[i]), "action": txt(c("권장 조치").iloc[i]),
        })
    return out


def counts(staff):
    n = len(staff)
    k = {g: int((staff["위험등급"] == g).sum()) for g in GRADES}
    rate = round(k["상"] / n * 100, 1) if n else 0.0
    return n, k, rate


def org_rows(org, staff):
    if org is None or org.empty:
        # 조직별 시트가 없으면 직원별에서 인원만 센다(점수 재계산 아님)
        rows = []
        for t, d in staff.groupby("팀"):
            rows.append({"팀": t, "인원": len(d), **{g: int((d["위험등급"] == g).sum()) for g in GRADES}})
        return pd.DataFrame(rows), "결과 엑셀에 '조직별' 시트가 없어 인원 분포만 표시합니다."
    return org, None


HEAT = [  # (열, 표시명, 위험 방향)
    ("상 비율(%)", "상 비율 %", 1), ("평균 위험점수", "평균 점수", 1),
    ("평균 초과근무(h/월)", "초과근무 h", 1), ("평균 인상률(%)", "인상률 %", -1),
    ("평균 평가점수(S5~D1)", "평가(5점)", -1), ("평균 연차 사용률(%)", "연차사용 %", -1),
]


def heat_color(z):
    """위험 방향 z → 발산 색 (빨강=위험 쪽, 파랑=안전 쪽, 회색=평균)."""
    z = max(-2.0, min(2.0, z)) / 2.0
    mid = (56, 56, 56)
    pole = (220, 60, 61) if z > 0 else (35, 112, 205)
    a = abs(z)
    r = [round(mid[i] + (pole[i] - mid[i]) * a) for i in range(3)]
    return f"rgb({r[0]},{r[1]},{r[2]})"


def heat_json(org):
    cols = [h for h in HEAT if h[0] in org.columns]
    stats = {c: (org[c].astype(float).mean(), org[c].astype(float).std() or 1) for c, _, _ in cols}
    rows = []
    for _, r in org.iterrows():
        cells = []
        for c, label, d in cols:
            v = num(r[c], 2)
            z = 0 if v is None else (v - stats[c][0]) / stats[c][1] * d
            cells.append({"v": v, "bg": heat_color(z), "z": round(z, 2)})
        rows.append({"team": txt(r["팀"]), "div": txt(r.get("본부", "")), "n": int(r["인원"]),
                     "grade": txt(r.get("조직 위험등급", "")), "signal": txt(r.get("주요 신호", "")), "cells": cells})
    return {"cols": [l for _, l, _ in cols], "rows": rows}


CSS = """
:root{color-scheme:dark;--page:#141518;--surface:#202124;--surface2:#2a2b2f;--line:#303134;--axis:#474747;
--ink:#efefef;--ink2:#9c9c9c;--hi:#dc3c3d;--mid:#fbb315;--lo:#0aac23;--na:#8b8d93;--s1:#338ced;--s2:#e76624;--s3:#00a888;--ref:#d0d0d0}
*{box-sizing:border-box}body{margin:0;background:var(--page);color:var(--ink);font:14px/1.5 system-ui,-apple-system,"Segoe UI","Malgun Gothic",sans-serif}
header{padding:20px 28px 8px}h1{font-size:20px;margin:0 0 4px}h2{font-size:15px;margin:0 0 12px}
.sub{color:var(--ink2);font-size:13px}.wrap{padding:0 28px 40px;display:grid;gap:16px}
.panel{background:var(--surface);border:1px solid rgba(255,255,255,.08);border-radius:10px;padding:16px 18px}
.notice{border-left:3px solid var(--mid);background:var(--surface2);padding:8px 12px;border-radius:6px;color:var(--ink);font-size:13px}
.filters{position:sticky;top:0;z-index:5;display:flex;flex-wrap:wrap;gap:10px;align-items:center;background:var(--page);padding:10px 28px;border-bottom:1px solid var(--line)}
.filters label{font-size:12px;color:var(--ink2);display:flex;flex-direction:column;gap:2px}
select,input,button{background:var(--surface2);color:var(--ink);border:1px solid var(--axis);border-radius:6px;padding:5px 8px;font:inherit;font-size:13px}
button{cursor:pointer}button:hover{border-color:var(--ink2)}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(140px,1fr));gap:12px}
.kpi{background:var(--surface2);border-radius:8px;padding:12px}.kpi .l{font-size:12px;color:var(--ink2)}.kpi .v{font-size:26px;font-weight:600}
.kpi .d{font-size:12px;color:var(--ink2)}
.badge{display:inline-flex;align-items:center;gap:4px;padding:1px 8px;border-radius:999px;font-size:12px;font-weight:600;white-space:nowrap}
.g-상{background:var(--hi);color:#fff}.g-중{background:var(--mid);color:#0b0b0b}.g-하{background:var(--lo);color:#fff}.g-미분류{background:var(--na);color:#0b0b0b}
table{border-collapse:collapse;width:100%;font-size:13px}th,td{padding:6px 8px;border-bottom:1px solid var(--line);text-align:left;vertical-align:top}
th{color:var(--ink2);font-weight:500;position:sticky;top:0;background:var(--surface)}td.n{text-align:right;font-variant-numeric:tabular-nums}#empBody td:nth-child(2){white-space:nowrap}
.tbl{max-height:560px;overflow:auto}.cmp{display:flex;flex-direction:column;gap:2px;min-width:110px}
.bar{position:relative;height:6px;background:var(--surface2);border-radius:3px}.bar i{position:absolute;left:0;top:0;bottom:0;border-radius:3px;background:var(--s1)}
.bar b{position:absolute;top:-3px;bottom:-3px;width:2px;background:var(--ref)}
.reason{color:var(--ink2);font-size:12px;max-width:340px}
.memo input,.memo select{width:100%;padding:3px 5px;font-size:12px}
.grid2{display:grid;grid-template-columns:1.3fr 1fr;gap:16px}@media(max-width:1100px){.grid2{grid-template-columns:1fr}}
.heat td.c{text-align:center;font-variant-numeric:tabular-nums;color:#fff;border:2px solid var(--surface)}
.heat tr.dim{opacity:.35}.legend{display:flex;gap:12px;flex-wrap:wrap;font-size:12px;color:var(--ink2);margin:6px 0}
.sw{display:inline-block;width:10px;height:10px;border-radius:2px;margin-right:4px;vertical-align:-1px}
.dist .row{display:grid;grid-template-columns:90px 1fr 40px;gap:8px;align-items:center;margin:4px 0;font-size:12px}
.stack{display:flex;gap:2px;height:14px}.stack span{display:block;height:100%}.stack span:first-child{border-radius:4px 0 0 4px}.stack span:last-child{border-radius:0 4px 4px 0}
.empty{color:var(--ink2);background:var(--surface2);border:1px dashed var(--axis);border-radius:8px;padding:18px;text-align:center}
details{background:var(--surface);border:1px solid rgba(255,255,255,.08);border-radius:10px;padding:12px 18px}
summary{cursor:pointer;font-weight:600}details table{margin:8px 0 16px}details h3{font-size:13px;color:var(--ink2);margin:14px 0 4px}
#tip{position:fixed;pointer-events:none;background:#0b0b0b;border:1px solid var(--axis);border-radius:6px;padding:6px 9px;font-size:12px;display:none;z-index:20;max-width:280px}
.muted{color:var(--ink2)}.right{margin-left:auto;display:flex;gap:6px;align-items:end}
"""


def esc(s):
    return html.escape(txt(s))


def table_html(header, rows):
    h = "".join(f"<th>{esc(c)}</th>" for c in header)
    b = "".join("<tr>" + "".join(f"<td>{esc(v)}</td>" for v in r) + "</tr>" for r in rows)
    return f"<table><thead><tr>{h}</tr></thead><tbody>{b}</tbody></table>"


def details_html(details):
    if not details:
        return '<div class="empty">결과 엑셀에 상세 분석 시트가 없어 표시할 내용이 없습니다.</div>'
    out = []
    for sh, bl in details.items():
        out.append(f"<h3>{esc(sh)}</h3>")
        for b in bl:
            if b["title"]:
                out.append(f'<div class="muted">{esc(b["title"])}</div>')
            out.append(table_html(b["header"], b["rows"]))
    return "".join(out)


def kpi_html(asof, n, k, rate):
    tiles = [("분석 기준일", f"{asof:%Y-%m-%d}", ""), ("총인원", f"{n}명", "빈 등급 포함")]
    for g in GRADES:
        tiles.append((f'<span class="badge g-{g}">{g}</span>', f"{k[g]}명", f"{(k[g]/n*100 if n else 0):.1f}%"))
    tiles.append(("고위험 비율", f"{rate:.1f}%", "상 ÷ 전체 인원"))
    return "".join(f'<div class="kpi"><div class="l">{l}</div><div class="v" data-k="{i}">{v}</div><div class="d">{d}</div></div>'
                   for i, (l, v, d) in enumerate(tiles))


def build_share(asof, summary, staff, org, out):
    n, k, rate = counts(staff)
    rows = []
    for t, d in staff.groupby("팀"):
        m = len(d)
        o = org[org["팀"] == t].iloc[0] if org is not None and "팀" in org.columns and (org["팀"] == t).any() else None
        if m < SMALL_TEAM:
            rows.append([t, "5명 미만", "-", "-", "-", "-", "-", "-", "-", "인원이 적어 비공개"])
            continue
        kk = {g: int((d["위험등급"] == g).sum()) for g in GRADES}
        rows.append([t, m, kk["상"], kk["중"], kk["하"], kk["미분류"], f"{kk['상']/m*100:.1f}%",
                     txt(num(o["평균 초과근무(h/월)"])) if o is not None and "평균 초과근무(h/월)" in o else "자료 없음",
                     txt(num(o["평균 인상률(%)"], 2)) if o is not None and "평균 인상률(%)" in o else "자료 없음",
                     txt(o["주요 신호"]) if o is not None and "주요 신호" in o else "-"])
    lines = [txt(summary.get(f"요약 {i}")) for i in (1, 2, 3) if summary.get(f"요약 {i}")]
    page = f"""<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>퇴직 위험 부서 요약 {asof:%Y-%m}</title><style>{CSS}</style></head><body>
<header><h1>퇴직 위험 부서 요약 (공유용)</h1><div class="sub">기준일 {asof:%Y-%m-%d} · 개인별 정보는 넣지 않았습니다 · {SMALL_TEAM}명 미만 부서는 비공개</div></header>
<div class="wrap">
<div class="notice">위험 점수는 퇴사 확률이 아니라 HR이 먼저 확인할 순서입니다. 유지 우선순위와는 별개입니다.</div>
<section class="panel"><h2>핵심 요약</h2><div class="kpis">{kpi_html(asof, n, k, rate)}</div>
<ul>{''.join(f'<li>{esc(l)}</li>' for l in lines)}</ul></section>
<section class="panel"><h2>부서별 요약</h2>{table_html(["부서", "인원", "상", "중", "하", "미분류", "고위험 비율", "평균 초과근무(h/월)", "평균 인상률(%)", "주요 신호"], rows)}</section>
</div></body></html>"""
    (out / "dashboard_share.html").write_text(page, encoding="utf-8")


JS = r"""
const D = /*__DATA__*/;
const KEY = 'hr-dashboard-notes-' + D.asof;
let notes = JSON.parse(localStorage.getItem(KEY) || '{}');
let shown = 30;
const $ = s => document.querySelector(s);
const tip = $('#tip');
function showTip(e, h){tip.innerHTML=h;tip.style.display='block';tip.style.left=Math.min(e.clientX+14,innerWidth-290)+'px';tip.style.top=(e.clientY+14)+'px'}
function hideTip(){tip.style.display='none'}
function esc(s){return String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]))}
function st(id){return (notes[id]&&notes[id].status)||'미확인'}
function filtered(){
  const t=$('#fTeam').value, g=$('#fGrade').value, s=$('#fStatus').value, q=$('#fQ').value.trim().toLowerCase();
  return D.emp.filter(e=>(!t||e.team===t)&&(!g||e.grade===g)&&(!s||st(e.id)===s)&&
    (!q||(e.id+' '+e.team+' '+e.reason).toLowerCase().includes(q)));
}
function fmt(v,u=''){return v==null?'<span class="muted">-</span>':v+u}
function cmp(v,avg,max,u){
  if(v==null) return '<span class="muted">자료 없음</span>';
  const w=Math.max(0,Math.min(100,v/max*100)), a=Math.max(0,Math.min(100,avg/max*100));
  return `<div class="cmp"><span>${v}${u} <span class="muted">/ 평균 ${avg}${u}</span></span><div class="bar"><i style="width:${w}%"></i><b style="left:${a}%"></b></div></div>`;
}
function renderKpi(list){
  const n=list.length, k={상:0,중:0,하:0,미분류:0}; list.forEach(e=>k[e.grade]=(k[e.grade]||0)+1);
  const v=[D.asof_label, n+'명', k.상+'명', k.중+'명', k.하+'명', k.미분류+'명', (n?(k.상/n*100).toFixed(1):'0.0')+'%'];
  document.querySelectorAll('.kpi .v').forEach((el,i)=>el.textContent=v[i]);
  const d=document.querySelectorAll('.kpi .d'); ['상','중','하','미분류'].forEach((g,i)=>d[i+2].textContent=(n?(k[g]/n*100).toFixed(1):'0.0')+'%');
  $('#kpiScope').textContent = n===D.emp.length ? '전체 인원 기준' : `필터 적용: ${n}명 / 전체 ${D.emp.length}명 (점수·등급은 그대로)`;
}
function renderTable(list){
  const A=D.avg, rows=list.slice().sort((a,b)=>(a.rank??1e9)-(b.rank??1e9)).slice(0,shown).map(e=>{
    const n=notes[e.id]||{};
    return `<tr><td class="n">${fmt(e.rank)}</td><td>${esc(e.id)}</td><td>${esc(e.team)}<div class="muted">${esc(e.title)} · ${fmt(e.tenure,'년')}</div></td>
    <td><span class="badge g-${e.grade}">${e.grade}</span></td><td class="n">${fmt(e.score)}</td>
    <td>${cmp(e.ot,A.ot,A.otMax,'h')}</td>
    <td>${e.rating?esc(e.rating):'-'} <span class="muted">← ${e.ratingPrev?esc(e.ratingPrev):'-'}</span></td>
    <td>${cmp(e.raise,A.raise,A.raiseMax,'%')}</td>
    <td class="reason">${esc(e.reason)}<div>${esc(e.action)}</div></td>
    <td class="memo"><input data-id="${e.id}" data-f="owner" placeholder="담당자" value="${esc(n.owner||'')}"></td>
    <td class="memo"><select data-id="${e.id}" data-f="status">${['미확인','확인중','완료'].map(s=>`<option${st(e.id)===s?' selected':''}>${s}</option>`).join('')}</select></td>
    <td class="memo"><input type="date" data-id="${e.id}" data-f="next" value="${esc(n.next||'')}"></td></tr>`}).join('');
  $('#empBody').innerHTML = rows || '<tr><td colspan="12"><div class="empty">필터에 맞는 직원이 없습니다.</div></td></tr>';
  $('#more').style.display = list.length>shown ? '' : 'none';
  $('#empCount').textContent = `${Math.min(shown,list.length)} / ${list.length}명 표시`;
}
function renderHeat(){
  const t=$('#fTeam').value;
  document.querySelectorAll('#heat tbody tr').forEach(tr=>tr.classList.toggle('dim', !!t && tr.dataset.team!==t));
}
function renderDist(list){
  const teams=[...new Set(D.emp.map(e=>e.team))].sort(), t=$('#fTeam').value, C={상:'var(--hi)',중:'var(--mid)',하:'var(--lo)',미분류:'var(--na)'};
  const html=teams.filter(x=>!t||x===t).map(team=>{
    const L=list.filter(e=>e.team===team), n=L.length; if(!n) return '';
    const seg=['상','중','하','미분류'].map(g=>{const c=L.filter(e=>e.grade===g).length; return c?`<span style="width:${c/n*100}%;background:${C[g]}" data-tip="${esc(team)} · ${g} ${c}명 (${(c/n*100).toFixed(0)}%)"></span>`:''}).join('');
    return `<div class="row"><span>${esc(team)}</span><div class="stack">${seg}</div><span class="muted">${n}명</span></div>`}).join('');
  $('#dist').innerHTML = html || '<div class="empty">필터에 맞는 인원이 없습니다.</div>';
}
function renderTrend(){
  const box=$('#trend');
  if(!D.trend){box.innerHTML=`<div class="empty">원본 데이터 없음 — ${esc(D.trendWhy)}</div>`;return}
  const T=D.trend, t=$('#fTeam').value, M=T.months;
  let pick = t ? [t] : D.topTeams; pick=pick.filter(x=>T.teams[x]).slice(0,3);
  const series=[{name:'전사 평균',v:T.total,c:'var(--ref)',dash:'5 4'}].concat(pick.map((x,i)=>({name:x,v:T.teams[x],c:['var(--s1)','var(--s2)','var(--s3)'][i]})));
  const W=1100,H=280,l=40,r=120,tp=14,b=28, all=series.flatMap(s=>s.v).filter(v=>v!=null), ymax=Math.ceil(Math.max(...all)*1.15);
  const x=i=>l+(W-l-r)*i/(M.length-1||1), y=v=>tp+(H-tp-b)*(1-v/ymax);
  let g=''; for(let k=0;k<=4;k++){const v=ymax*k/4; g+=`<line x1="${l}" x2="${W-r}" y1="${y(v)}" y2="${y(v)}" stroke="var(--line)"/><text x="${l-6}" y="${y(v)+4}" text-anchor="end" font-size="11" fill="var(--ink2)">${v.toFixed(0)}</text>`}
  M.forEach((m,i)=>{if(i%2===0||i===M.length-1) g+=`<text x="${x(i)}" y="${H-8}" text-anchor="middle" font-size="11" fill="var(--ink2)">${m.slice(2)}</text>`});
  const lines=series.map(s=>{const pts=s.v.map((v,i)=>v==null?null:`${x(i)},${y(v)}`).filter(Boolean).join(' ');
    return `<polyline points="${pts}" fill="none" stroke="${s.c}" stroke-width="2" ${s.dash?`stroke-dasharray="${s.dash}"`:''}/>`}).join('');
  const ends=series.map(s=>({n:s.name,c:s.c,y:s.v[s.v.length-1]==null?null:y(s.v[s.v.length-1])})).filter(o=>o.y!=null).sort((a,b)=>a.y-b.y);
  for(let i=1;i<ends.length;i++) if(ends[i].y-ends[i-1].y<14) ends[i].y=ends[i-1].y+14;
  const labels=ends.map(o=>`<line x1="${W-r+2}" x2="${W-r+10}" y1="${o.y}" y2="${o.y}" stroke="${o.c}" stroke-width="2"/><text x="${W-r+14}" y="${o.y+4}" font-size="12" fill="var(--ink)">${esc(o.n)}</text>`).join('');
  box.innerHTML=`<svg viewBox="0 0 ${W} ${H}" width="100%" style="max-width:${W}px;display:block" role="img" aria-label="부서별 월평균 초과근무 추이">${g}<line x1="${l}" x2="${W-r}" y1="${y(0)}" y2="${y(0)}" stroke="var(--axis)"/>${lines}${labels}<line id="xh" y1="${tp}" y2="${H-b}" stroke="var(--ink2)" style="display:none"/><rect x="${l}" y="${tp}" width="${W-l-r}" height="${H-tp-b}" fill="transparent" id="hit"/></svg>
  <div class="legend">${series.map(s=>`<span><span class="sw" style="background:${s.c}"></span>${esc(s.name)}</span>`).join('')}<span>단위: 1인당 월평균 초과근무(h) · 기준월 이후 자료 제외</span></div>`;
  const svg=box.querySelector('svg'), hit=box.querySelector('#hit'), xh=box.querySelector('#xh');
  hit.addEventListener('mousemove',ev=>{const p=svg.createSVGPoint();p.x=ev.clientX;p.y=ev.clientY;const q=p.matrixTransform(svg.getScreenCTM().inverse());
    const i=Math.max(0,Math.min(M.length-1,Math.round((q.x-l)/((W-l-r)/(M.length-1||1)))));xh.setAttribute('x1',x(i));xh.setAttribute('x2',x(i));xh.style.display='';
    showTip(ev,`<b>${M[i]}</b><br>`+series.map(s=>`<span class="sw" style="background:${s.c}"></span>${esc(s.name)}: ${s.v[i]??'-'}h`).join('<br>'))});
  hit.addEventListener('mouseleave',()=>{xh.style.display='none';hideTip()});
}
function render(){const L=filtered();renderKpi(L);renderTable(L);renderHeat();renderDist(L);renderTrend()}
document.addEventListener('change',e=>{const el=e.target;if(el.dataset&&el.dataset.id){notes[el.dataset.id]=Object.assign(notes[el.dataset.id]||{},{[el.dataset.f]:el.value});localStorage.setItem(KEY,JSON.stringify(notes));if(el.dataset.f==='status'&&$('#fStatus').value)render()}});
['#fTeam','#fGrade','#fStatus'].forEach(s=>$(s).addEventListener('change',()=>{shown=30;render()}));
$('#fQ').addEventListener('input',()=>{shown=30;render()});
$('#reset').onclick=()=>{['#fTeam','#fGrade','#fStatus'].forEach(s=>$(s).value='');$('#fQ').value='';render()};
$('#more').onclick=()=>{shown+=30;render()};
$('#exp').onclick=()=>{const b=new Blob([JSON.stringify({asof:D.asof,notes},null,2)],{type:'application/json'});const a=document.createElement('a');a.href=URL.createObjectURL(b);a.download=`hr_기록_${D.asof}.json`;a.click()};
$('#imp').onclick=()=>$('#impFile').click();
$('#impFile').onchange=e=>{const f=e.target.files[0];if(!f)return;f.text().then(t=>{try{const j=JSON.parse(t);
  if(j.asof&&j.asof!==D.asof&&!confirm(`기준월이 다릅니다(파일 ${j.asof}, 대시보드 ${D.asof}). 그래도 불러올까요?`))return;
  notes=Object.assign(notes,j.notes||{});localStorage.setItem(KEY,JSON.stringify(notes));render();alert('HR 기록을 불러왔습니다.')}catch(err){alert('JSON 형식이 아닙니다.')}});e.target.value=''};
document.addEventListener('mouseover',e=>{const t=e.target.closest('[data-tip]');if(t)showTip(e,t.dataset.tip)});
document.addEventListener('mousemove',e=>{const t=e.target.closest('[data-tip]');if(t)showTip(e,t.dataset.tip)});
document.addEventListener('mouseout',e=>{if(e.target.closest('[data-tip]'))hideTip()});
render();
"""


def build_main(asof, summary, staff, org, org_note, details, trend, trend_why, out):
    n, k, rate = counts(staff)
    emp = employees_json(staff)
    sc = staff[staff["위험등급"] != "미분류"]

    def avg(col, nd=1):
        return num(sc[col].mean(), nd) if col in sc.columns else None

    def mx(col):
        return float(sc[col].quantile(0.98)) * 1.1 if col in sc.columns and sc[col].notna().any() else 1
    heat = heat_json(org) if org is not None and "팀" in org.columns and "상 비율(%)" in org.columns else None
    top = org.sort_values("상 비율(%)", ascending=False)["팀"].head(3).tolist() if heat else []
    data = {
        "asof": f"{asof:%Y-%m}", "asof_label": f"{asof:%Y-%m-%d}", "emp": emp,
        "avg": {"ot": avg("최근3개월 초과근무(h/월)"), "otMax": mx("최근3개월 초과근무(h/월)"),
                "raise": avg("최근 인상률(%)"), "raiseMax": mx("최근 인상률(%)")},
        "trend": trend, "trendWhy": trend_why or "", "topTeams": top,
    }
    js = JS.replace("/*__DATA__*/", json.dumps(data, ensure_ascii=False).replace("</", "<\\/"))
    teams = sorted({e["team"] for e in emp})
    lines = [txt(summary.get(f"요약 {i}")) for i in (1, 2, 3) if summary.get(f"요약 {i}")]

    if heat:
        hh = "".join(f"<th>{esc(c)}</th>" for c in heat["cols"])
        hb = "".join(
            f'<tr data-team="{esc(r["team"])}"><td>{esc(r["team"])}<div class="muted">{r["n"]}명 · {esc(r["signal"])}</div></td>'
            + (f'<td><span class="badge g-{esc(r["grade"])}">{esc(r["grade"])}</span></td>' if r["grade"] else "<td>-</td>")
            + "".join(f'<td class="c" style="background:{c["bg"]}" data-tip="{esc(r["team"])} · {esc(heat["cols"][i])}: {c["v"]}">{c["v"] if c["v"] is not None else "-"}</td>'
                      for i, c in enumerate(r["cells"])) + "</tr>" for r in heat["rows"])
        heat_html = (f'<table id="heat" class="heat"><thead><tr><th>부서</th><th>조직 등급</th>{hh}</tr></thead><tbody>{hb}</tbody></table>'
                     '<div class="legend"><span><span class="sw" style="background:rgb(220,60,61)"></span>전사 부서 평균보다 위험 쪽</span>'
                     '<span><span class="sw" style="background:rgb(56,56,56)"></span>평균</span>'
                     '<span><span class="sw" style="background:rgb(35,112,205)"></span>안전 쪽</span>'
                     '<span>인상률·평가·연차사용은 낮을수록 위험 쪽으로 칠함 · 조직 지표는 결과 엑셀 값(필터로 재계산하지 않음)</span></div>')
    else:
        heat_html = f'<div class="empty">조직별 지표 없음 — {esc(org_note or "결과 엑셀에 조직별 지표가 없습니다.")}</div>'

    page = f"""<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>HR 퇴직 위험 대시보드 {asof:%Y-%m}</title><style>{CSS}</style></head><body>
<header><h1>HR 퇴직 위험 대시보드</h1><div class="sub">기준일 {asof:%Y-%m-%d} · 예측 대상: {esc(summary.get("예측 대상", "기준일 이후 90일 이내 자발적 퇴사"))} · HR 담당자 전용(공유는 dashboard_share.html)</div></header>
<div class="filters">
<label>부서<select id="fTeam"><option value="">전체</option>{''.join(f'<option>{esc(t)}</option>' for t in teams)}</select></label>
<label>검색<input id="fQ" placeholder="가명ID·팀·근거"></label>
<label>위험등급<select id="fGrade"><option value="">전체</option>{''.join(f'<option>{g}</option>' for g in GRADES)}</select></label>
<label>확인 상태<select id="fStatus"><option value="">전체</option><option>미확인</option><option>확인중</option><option>완료</option></select></label>
<button id="reset">필터 초기화</button>
<div class="right"><button id="exp">HR 기록 내보내기(JSON)</button><button id="imp">HR 기록 불러오기</button><input type="file" id="impFile" accept="application/json" hidden></div>
</div>
<div class="wrap">
<div class="notice">위험 점수는 <b>퇴사 확률이 아니라 HR이 먼저 확인할 순서</b>입니다. 필터는 이미 계산된 결과를 걸러서 보여 줄 뿐 점수·등급을 다시 계산하지 않습니다. 유지 우선순위는 HR이 따로 정합니다.</div>
<section class="panel"><h2>1. 핵심 요약 지표 <span class="sub" id="kpiScope"></span></h2><div class="kpis">{kpi_html(asof, n, k, rate)}</div>
<ul>{''.join(f'<li>{esc(l)}</li>' for l in lines)}</ul></section>
<section class="panel"><h2>2. 직원별 현황 <span class="sub" id="empCount"></span></h2>
<div class="legend"><span>막대 = 본인 값, 흰 세로선 = 점수 대상 전체 평균</span><span>HR 기록은 이 브라우저에만 저장됩니다</span></div>
<div class="tbl"><table><thead><tr><th>순위</th><th>가명ID</th><th>팀</th><th>등급</th><th>점수</th><th>최근3개월 초과근무</th><th>평가(최근←직전)</th><th>최근 인상률</th><th>판단 근거 / 권장 조치</th><th>담당자</th><th>확인 상태</th><th>다음 확인일</th></tr></thead>
<tbody id="empBody"><tr><td colspan="12"><div class="empty">직원 목록은 브라우저 스크립트로 표시됩니다. 스크립트가 꺼져 있으면 결과 엑셀의 '직원별' 시트를 보세요.</div></td></tr></tbody></table></div>
<div style="margin-top:8px"><button id="more">30명 더 보기</button></div></section>
<div class="grid2">
<section class="panel"><h2>3-1. 부서별 HR 지표 히트맵</h2>{heat_html}</section>
<section class="panel"><h2>3-2. 부서별 위험등급 분포</h2>
<div class="legend">{''.join(f'<span><span class="sw" style="background:var(--{c})"></span>{g}</span>' for g, c in zip(GRADES, ["hi", "mid", "lo", "na"]))}</div>
<div id="dist" class="dist"></div></section>
</div>
<section class="panel"><h2>4. 월간 변화 추이 — 부서별 월평균 초과근무</h2><div class="sub">부서 필터를 고르면 그 부서와 전사 평균을, 고르지 않으면 '상' 비율 상위 3개 부서를 보여 줍니다.</div><div id="trend"></div></section>
<details><summary>5. 상세 분석 정보 (가설과 검증 · 데이터 점검 · 한계)</summary>{details_html(details)}</details>
</div><div id="tip"></div>
<script>{js}</script></body></html>"""
    (out / "dashboard.html").write_text(page, encoding="utf-8")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("result")
    ap.add_argument("--raw", default=None)
    ap.add_argument("--out", default=None)
    a = ap.parse_args()
    summary, staff, org, details = read_result(a.result)
    asof, staff = prepare(summary, staff)
    trend, why = (None, "원본 인사데이터를 함께 넣지 않아 월별 근태를 알 수 없습니다. --raw 로 같은 달 원본을 넣으면 표시됩니다.")
    if a.raw:
        trend, why = read_raw(a.raw, asof)
    org, org_note = org_rows(org, staff)
    out = Path(a.out) if a.out else Path.cwd() / "make_dashboard"
    out.mkdir(parents=True, exist_ok=True)
    build_main(asof, summary, staff, org, org_note, details, trend, why, out)
    build_share(asof, summary, staff, org, out)
    n, k, rate = counts(staff)
    print(f"dashboard.html: {out / 'dashboard.html'}")
    print(f"dashboard_share.html: {out / 'dashboard_share.html'}")
    print(f"전체 {n}명 / 미분류 {k['미분류']}명 / 고위험 {rate:.1f}% (상 {k['상']}·중 {k['중']}·하 {k['하']})")
    if trend is None:
        print("월간 추이: " + why)


if __name__ == "__main__":
    main()

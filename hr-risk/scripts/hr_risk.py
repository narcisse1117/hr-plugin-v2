"""HR 퇴직 위험 분석 (hr-risk 스킬 실행 스크립트)

사용법:
    python hr_risk.py <인사데이터.xlsx> [--out 출력폴더] [--asof YYYY-MM-DD]

규칙 (SKILL.md와 같음):
- 기준일 이후 정보는 점수 입력에서 뺀다.
- 병가, 설문 미응답, 성별, 나이 등 민감 속성은 점수 입력으로 쓰지 않는다.
- 결과 파일에는 이름·사번을 넣지 않고 가명ID를 쓴다.
- 점수는 확률이 아니라 HR이 먼저 확인할 순서다.
"""
import argparse
import math
import sys
from pathlib import Path

import numpy as np
import pandas as pd

# ── 설정 ────────────────────────────────────────────────
TOP_HIGH = 0.15   # 상위 15% = 상
TOP_MID = 0.25    # 다음 25% = 중
HORIZON_DAYS = 90
RATING_SCORE = {"S": 5, "A": 4, "B": 3, "C": 2, "D": 1}
REQUIRED = {
    "v_employees_current": ["employee_id", "org_unit_name", "employment_status", "tenure_years"],
    "v_attendance_monthly": ["employee_id", "pay_month", "overtime_hours"],
    "hr_performance_reviews": ["employee_id", "final_rating", "finalized_at"],
    "hr_compensation_history": ["employee_id", "effective_from", "change_reason", "change_pct"],
}
# 점수 입력으로 쓰지 않는 열 (민감 속성·식별 정보)
EXCLUDED_COLUMNS = ["name", "sex", "birth_date", "age", "marital_status", "nationality",
                    "residence_district", "education", "sick_days", "hr_survey_responses.status"]
HYPOTHESES = {
    "H1": ("최근 3개월 초과근무가 많다", "ot_recent", "high"),
    "H2": ("초과근무가 직전 3개월보다 늘었다", "ot_change", "high"),
    "H3": ("최근 평가가 직전보다 떨어졌다", "rating_change", "low"),
    "H4": ("최근 급여 인상률이 낮다", "raise_pct", "low"),
    "H5": ("승진 심사에서 보류됐다", "promo_hold", "flag"),
    "H6": ("근속 1~3년 구간이다", "tenure_1_3", "flag"),
    "H7": ("연차를 적게 썼다", "leave_rate", "low"),
}
ACTIONS = {
    "H1": "업무량·인력 배치 점검",
    "H2": "최근 업무 증가 원인 확인(프로젝트·결원)",
    "H3": "평가 피드백 면담, 기대 수준 재정렬",
    "H4": "보상 수준·밴드 위치 검토",
    "H5": "승진 요건과 성장 경로 논의",
    "H6": "온보딩 이후 경력 개발 1:1 면담",
    "H7": "휴가 사용 독려, 번아웃 신호 확인",
}


def fail(msg):
    print(f"[중단] {msg}", file=sys.stderr)
    sys.exit(2)


def load(path):
    p = Path(path)
    if not p.exists():
        fail(f"파일을 찾을 수 없습니다: {p}")
    if p.suffix.lower() == ".csv":
        fail("CSV 한 개로는 근태·평가·보상 이력을 받을 수 없습니다. 시트가 나뉜 엑셀을 주거나, 시트별 CSV를 알려 주세요.")
    sheets = pd.read_excel(p, sheet_name=None, dtype={"employee_id": str})
    missing = []
    for sh, cols in REQUIRED.items():
        if sh not in sheets:
            missing.append(f"시트 {sh}")
            continue
        for c in cols:
            if c not in sheets[sh].columns:
                missing.append(f"{sh}.{c}")
    if missing:
        fail("필요한 시트/열이 없습니다: " + ", ".join(missing))
    return sheets


def find_asof(sheets, override):
    if override:
        return pd.Timestamp(override)
    ov = sheets.get("개요")
    if ov is not None and ov.shape[1] >= 2:
        row = ov[ov.iloc[:, 0].astype(str).str.strip() == "기준일"]
        if len(row):
            return pd.Timestamp(row.iloc[0, 1])
    emp = sheets["v_employees_current"]
    if "as_of" in emp.columns and emp["as_of"].notna().any():
        return pd.Timestamp(emp["as_of"].dropna().iloc[0])
    fail("기준일을 찾을 수 없습니다. --asof YYYY-MM-DD 로 알려 주세요.")


def pct_rank(s, direction):
    """위험 방향 백분위(0~1). 값이 없으면 0.5(중립)."""
    if direction == "flag":
        return s.fillna(0).astype(float)
    r = s.rank(pct=True, method="average")
    if direction == "low":
        r = 1 - r + (1 / s.notna().sum() if s.notna().sum() else 0)
    return r.clip(0, 1).fillna(0.5)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("--out", default=None)
    ap.add_argument("--asof", default=None)
    args = ap.parse_args()

    sheets = load(args.input)
    asof = find_asof(sheets, args.asof)
    ym = asof.strftime("%Y%m")
    asof_month = asof.strftime("%Y-%m")
    out_dir = Path(args.out) if args.out else Path(args.input).resolve().parent
    out_dir.mkdir(parents=True, exist_ok=True)

    checks = []          # 데이터 점검
    excluded_future = [] # 기준일 이후 제외 기록

    emp = sheets["v_employees_current"].copy()
    checks.append(("직원 행 수", len(emp), ""))
    dup = emp["employee_id"].duplicated().sum()
    checks.append(("중복 사번", int(dup), "중복 행은 첫 행만 사용" if dup else ""))
    emp = emp.drop_duplicates("employee_id")
    for c in ["org_unit_name", "tenure_years", "last_rating", "annual_leave_granted", "annual_leave_used"]:
        if c in emp.columns:
            n = int(emp[c].isna().sum())
            if n:
                checks.append((f"빈 값: {c}", n, "해당 항목은 중립값(0.5)으로 처리"))

    # ── 1. 질문 정의: 대상 인원 ──
    on_leave = emp["employment_status"].astype(str).str.contains("휴직")
    emp["status_group"] = np.where(on_leave, "미분류(휴직)", "점수 대상")
    if "contract_end_date" in emp.columns:
        ced = pd.to_datetime(emp["contract_end_date"], errors="coerce")
        emp["contract_ending"] = (ced.notna() & (ced > asof) & (ced <= asof + pd.Timedelta(days=HORIZON_DAYS)))
    else:
        emp["contract_ending"] = False

    # ── 2. 데이터 이해 + 4. 검증(기준일 이후 정보 제외) ──
    att = sheets["v_attendance_monthly"].copy()
    fut = att["pay_month"].astype(str) > asof_month
    excluded_future.append(("v_attendance_monthly", "기준월 이후 근태", int(fut.sum()),
                            ", ".join(sorted(att.loc[fut, "pay_month"].astype(str).unique()))))
    att = att[~fut]
    months = sorted(att["pay_month"].astype(str).unique())
    recent3, prev3 = months[-3:], months[-6:-3]
    g = att.groupby(["employee_id", "pay_month"])["overtime_hours"].sum().unstack()
    emp = emp.set_index("employee_id")
    emp["ot_recent"] = g[recent3].mean(axis=1).reindex(emp.index) if recent3 else np.nan
    emp["ot_prev"] = g[prev3].mean(axis=1).reindex(emp.index) if prev3 else np.nan
    emp["ot_change"] = emp["ot_recent"] - emp["ot_prev"]

    rv = sheets["hr_performance_reviews"].copy()
    rv["finalized_at"] = pd.to_datetime(rv["finalized_at"], errors="coerce")
    fut = rv["finalized_at"] > asof
    excluded_future.append(("hr_performance_reviews", "기준일 이후 확정된 평가", int(fut.sum()),
                            ", ".join(sorted(rv.loc[fut, "cycle_id"].astype(str).unique())) if "cycle_id" in rv else ""))
    rv = rv[~fut & rv["finalized_at"].notna()]
    if "status" in rv.columns:
        rv = rv[rv["status"].astype(str) == "확정"]
    rv["score"] = rv["final_rating"].map(RATING_SCORE)
    rv = rv.sort_values(["employee_id", "finalized_at"])
    last = rv.groupby("employee_id").tail(1).set_index("employee_id")
    prev = rv.groupby("employee_id").nth(-2)
    prev = prev.set_index("employee_id") if "employee_id" in prev.columns else prev
    emp["rating_last"] = last["final_rating"].reindex(emp.index)
    emp["rating_prev"] = prev["final_rating"].reindex(emp.index)
    emp["rating_change"] = last["score"].reindex(emp.index) - prev["score"].reindex(emp.index)

    cp = sheets["hr_compensation_history"].copy()
    for c in ["effective_from", "effective_to", "recorded_at"]:
        if c in cp.columns:
            cp[c] = pd.to_datetime(cp[c], errors="coerce")
    if "effective_to" in cp.columns:
        bad = (cp["effective_to"].notna() & (cp["effective_to"] < cp["effective_from"])).sum()
        if bad:
            checks.append(("보상 이력 종료일<시작일", int(bad), "기간 기록 오류. 인상률 값만 사용"))
    fut = (cp["effective_from"] > asof) | (cp.get("recorded_at", cp["effective_from"]) > asof)
    excluded_future.append(("hr_compensation_history", "기준일 이후 보상 변경", int(fut.sum()), ""))
    cp = cp[~fut & (cp["change_reason"].astype(str) == "정기인상")].sort_values(["employee_id", "effective_from"])
    emp["raise_pct"] = cp.groupby("employee_id").tail(1).set_index("employee_id")["change_pct"].reindex(emp.index)
    n_noraise = int(emp["raise_pct"].isna().sum())
    if n_noraise:
        checks.append(("정기인상 기록 없음", n_noraise, "입사 1년 미만 등. 인상률 항목은 중립값"))

    pr = sheets.get("hr_promotion_reviews")
    if pr is not None and {"employee_id", "result", "decided_at"} <= set(pr.columns):
        pr = pr.copy()
        pr["decided_at"] = pd.to_datetime(pr["decided_at"], errors="coerce")
        fut = pr["decided_at"] > asof
        excluded_future.append(("hr_promotion_reviews", "기준일 이후 승진 심사", int(fut.sum()), ""))
        pr = pr[~fut & (pr["decided_at"] >= asof - pd.DateOffset(years=2))]
        holds = pr[pr["result"].astype(str) == "보류"].groupby("employee_id").size()
        emp["promo_hold"] = (holds.reindex(emp.index).fillna(0) > 0).astype(int)
    else:
        emp["promo_hold"] = np.nan
        checks.append(("승진 심사 시트 없음", 0, "H5는 중립값으로 처리"))

    emp["tenure_1_3"] = ((emp["tenure_years"] >= 1) & (emp["tenure_years"] < 3)).astype(int)
    if {"annual_leave_used", "annual_leave_granted"} <= set(emp.columns):
        emp["leave_rate"] = (emp["annual_leave_used"] / emp["annual_leave_granted"].replace(0, np.nan)) * 100
    else:
        emp["leave_rate"] = np.nan

    for sh, why in [("hr_personnel_actions", "퇴사 발령(기준일 이후 결과)"), ("퇴사라벨", "퇴사 결과(정답)")]:
        if sh in sheets:
            d = sheets[sh]
            n = len(d)
            if sh == "hr_personnel_actions" and "effective_date" in d.columns:
                n = int((pd.to_datetime(d["effective_date"], errors="coerce") > asof).sum())
            excluded_future.append((sh, why + " — 점수 입력 제외", n, "라벨은 사후 점검에만 사용" if sh == "퇴사라벨" else ""))

    # ── 3. 가설 → 점수 ──
    scored = emp[emp["status_group"] == "점수 대상"].copy()
    parts = {}
    for h, (_, col, d) in HYPOTHESES.items():
        parts[h] = pct_rank(scored[col], d)
    P = pd.DataFrame(parts)
    scored["risk_score"] = (P.mean(axis=1) * 100).round(1)
    scored["rank"] = scored["risk_score"].rank(ascending=False, method="first").astype(int)
    n = len(scored)
    n_high, n_mid = math.ceil(n * TOP_HIGH), math.ceil(n * TOP_MID)
    scored["grade"] = np.where(scored["rank"] <= n_high, "상",
                               np.where(scored["rank"] <= n_high + n_mid, "중", "하"))

    # 근거: 위험 방향 상위 25% 또는 해당 플래그
    means = {c: scored[c].mean() for _, c, d in HYPOTHESES.values() if d != "flag"}
    fmt = {
        "ot_recent": lambda v: f"초과근무 {v:.1f}h/월(전사 {means['ot_recent']:.1f}h)",
        "ot_change": lambda v: f"초과근무 {v:+.1f}h 증가(전사 {means['ot_change']:+.1f}h)",
        "rating_change": lambda v: f"평가 {int(v):+d}단계 변화",
        "raise_pct": lambda v: f"인상률 {v:.1f}%(전사 {means['raise_pct']:.1f}%)",
        "leave_rate": lambda v: f"연차 사용 {v:.0f}%(전사 {means['leave_rate']:.0f}%)",
    }
    reasons, actions, hits_all = [], [], []
    for eid, row in scored.iterrows():
        rs, ac, hs = [], [], []
        for h, (label, col, d) in HYPOTHESES.items():
            hit = P.loc[eid, h] >= 0.75 if d != "flag" else row[col] == 1
            if d == "low" and col == "rating_change":
                hit = pd.notna(row[col]) and row[col] < 0
            if hit and pd.notna(row[col]):
                if col == "promo_hold":
                    rs.append("최근 2년 승진 보류")
                elif col == "tenure_1_3":
                    rs.append(f"근속 {row['tenure_years']:.1f}년")
                else:
                    rs.append(fmt[col](row[col]))
                ac.append(ACTIONS[h])
                hs.append(h)
        hits_all.append(hs)
        if row["contract_ending"]:
            rs.append("90일 내 계약만료 예정(자발적 퇴사와 별개)")
        reasons.append(" · ".join(rs) if rs else "두드러진 신호 없음")
        actions.append(" / ".join(dict.fromkeys(ac)) if ac else "정기 모니터링")
    scored["reason"], scored["action"] = reasons, actions

    emp = emp.join(scored[["risk_score", "rank", "grade", "reason", "action"]])
    emp["grade"] = emp["grade"].fillna("미분류")
    emp.loc[emp["status_group"] != "점수 대상", "reason"] = "휴직 중 — 점수 산정 제외"
    emp.loc[emp["status_group"] != "점수 대상", "action"] = "복직 일정 확인 후 다음 달 재평가"

    # ── 가명 처리 ──
    rng = np.random.default_rng(int(ym))
    order = rng.permutation(len(emp))
    emp["pseudo_id"] = [f"R-{i + 1:04d}" for i in order]
    mapping = emp[["pseudo_id"]].reset_index().rename(columns={"employee_id": "사번", "pseudo_id": "가명ID"})

    # ── 직원별 표 ──
    def col(c):
        return emp[c] if c in emp.columns else pd.Series(np.nan, index=emp.index)
    staff = pd.DataFrame({
        "가명ID": emp["pseudo_id"],
        "본부": col("division_name"),
        "팀": emp["org_unit_name"],
        "직군": col("job_family"),
        "직급": col("grade_title"),
        "고용형태": col("employment_type"),
        "근속(년)": emp["tenure_years"].round(1),
        "위험등급": emp["grade"],
        "위험점수(순위용)": emp["risk_score"],
        "확인순위": emp["rank"],
        "최근3개월 초과근무(h/월)": emp["ot_recent"].round(1),
        "직전3개월 초과근무(h/월)": emp["ot_prev"].round(1),
        "초과근무 증감(h)": emp["ot_change"].round(1),
        "최근평가": emp["rating_last"],
        "직전평가": emp["rating_prev"],
        "최근 인상률(%)": emp["raise_pct"],
        "연차 사용률(%)": emp["leave_rate"].round(0),
        "승진보류(2년)": emp["promo_hold"].map({1: "예", 0: "아니오"}),
        "계약만료 예정(90일)": emp["contract_ending"].map({True: "예", False: ""}),
        "판단 근거": emp["reason"],
        "권장 조치": emp["action"],
    }).sort_values(["확인순위"], na_position="last").reset_index(drop=True)

    # ── 조직별 ──
    total_high_rate = (scored["grade"] == "상").mean()
    rows = []
    for team, d in emp.groupby("org_unit_name"):
        s = d[d["status_group"] == "점수 대상"]
        hr_ = (s["grade"] == "상").mean() if len(s) else 0
        g_ = "상" if hr_ >= 2 * total_high_rate else ("중" if hr_ >= total_high_rate else "하")
        rows.append({
            "본부": d["division_name"].iloc[0] if "division_name" in d else "",
            "팀": team, "인원": len(d), "점수대상": len(s),
            "상": int((s["grade"] == "상").sum()), "중": int((s["grade"] == "중").sum()),
            "하": int((s["grade"] == "하").sum()), "미분류": int((d["grade"] == "미분류").sum()),
            "상 비율(%)": round(hr_ * 100, 1), "평균 위험점수": round(s["risk_score"].mean(), 1),
            "평균 초과근무(h/월)": round(s["ot_recent"].mean(), 1),
            "평균 인상률(%)": round(s["raise_pct"].mean(), 2),
            "평균 평가점수(S5~D1)": round(s["rating_last"].map(RATING_SCORE).mean(), 2),
            "평균 연차 사용률(%)": round(s["leave_rate"].mean(), 0),
            "조직 위험등급": g_,
        })
    org = pd.DataFrame(rows).sort_values(["상 비율(%)", "평균 위험점수"], ascending=False).reset_index(drop=True)
    org["주요 신호"] = ""
    for i, r in org.iterrows():
        sig = []
        if r["평균 초과근무(h/월)"] > scored["ot_recent"].mean() * 1.15: sig.append("초과근무 높음")
        if r["평균 인상률(%)"] < scored["raise_pct"].mean() * 0.9: sig.append("인상률 낮음")
        if r["평균 평가점수(S5~D1)"] < scored["rating_last"].map(RATING_SCORE).mean() - 0.2: sig.append("평가 낮음")
        org.at[i, "주요 신호"] = ", ".join(sig) or "-"

    # ── 4. 검증: 가설별 근거 + 사후 점검 ──
    hyp_rows = []
    label = sheets.get("퇴사라벨")
    lab = None
    if label is not None and "left" in label.columns:
        lab = label.set_index(label["employee_id"].astype(str))["left"].reindex(scored.index)
    for h, (txt, c, d) in HYPOTHESES.items():
        flag = (P[h] >= 0.75) if d != "flag" else (scored[c] == 1)
        r = {"가설": h, "내용": txt, "해당 인원": int(flag.sum()),
             "해당자 평균 점수": round(scored.loc[flag, "risk_score"].mean(), 1) if flag.any() else None}
        if lab is not None:
            r["해당자 실제 퇴사율(%)"] = round(lab[flag].mean() * 100, 1) if flag.any() else None
            r["비해당자 실제 퇴사율(%)"] = round(lab[~flag].mean() * 100, 1) if (~flag).any() else None
            a, b = r["해당자 실제 퇴사율(%)"] or 0, r["비해당자 실제 퇴사율(%)"] or 0
            r["판정(사후)"] = "지지" if a > b * 1.2 else ("약함" if a >= b else "반대")
        hyp_rows.append(r)
    hyp = pd.DataFrame(hyp_rows)

    post = None
    if lab is not None:
        post = scored.assign(left=lab).groupby("grade")["left"].agg(["count", "sum", "mean"]).reindex(["상", "중", "하"])
        post = post.reset_index().rename(columns={"grade": "등급", "count": "인원", "sum": "90일 내 자발적 퇴사", "mean": "퇴사율"})
        post["퇴사율(%)"] = (post.pop("퇴사율") * 100).round(1)
        base = lab.mean() * 100
        post["전사 대비 배수"] = (post["퇴사율(%)"] / base).round(2) if base else None
    counter = {
        "상 등급인데 근속 10년 이상": int(((scored["grade"] == "상") & (scored["tenure_years"] >= 10)).sum()),
        "하 등급인데 최근 평가 하락": int(((scored["grade"] == "하") & (scored["rating_change"] < 0)).sum()),
    }
    if lab is not None:
        counter["상 등급인데 90일 내 퇴사 안 함"] = int(((scored["grade"] == "상") & (lab == 0)).sum())
        counter["하 등급인데 90일 내 자발적 퇴사"] = int(((scored["grade"] == "하") & (lab == 1)).sum())

    # ── 요약 3줄 ──
    top_orgs = [f"{r['팀']}({r['상 비율(%)']}%)" for _, r in org.head(3).iterrows()]
    strongest = hyp.sort_values("해당자 평균 점수", ascending=False)["내용"].iloc[0]
    hits = pd.Series(hits_all, index=scored.index)
    hi_hits = hits[scored["grade"] == "상"].explode().dropna().value_counts()
    common = ", ".join(f"'{HYPOTHESES[h][0]}'({c}명)" for h, c in hi_hits.head(2).items()) if len(hi_hits) else "-"
    line1 = (f"{asof:%Y-%m-%d} 기준 {len(emp)}명 중 {len(scored)}명을 평가해 상 {n_high}명 · 중 {n_mid}명 · "
             f"하 {n - n_high - n_mid}명으로 나눴습니다(휴직 {int(on_leave.sum())}명은 미분류).")
    line2 = (f"'상' 비율이 높은 팀은 {', '.join(top_orgs)}이고, "
             f"'상' 직원에게 가장 자주 보인 신호는 {common}입니다.")
    line3 = ("점수는 퇴사 확률이 아니라 HR이 먼저 확인할 순서입니다. 상위부터 1:1 면담과 업무량 점검을 권합니다.")
    if post is not None:
        hi = post.set_index("등급").loc["상"]
        line3 = (f"사후 점검에서 '상' 등급의 실제 90일 내 자발적 퇴사율은 {hi['퇴사율(%)']}%(전사 {lab.mean()*100:.1f}%의 "
                 f"{hi['전사 대비 배수']}배)였습니다. 점수는 확률이 아니라 먼저 확인할 순서입니다.")

    summary = pd.DataFrame([
        ("기준일", f"{asof:%Y-%m-%d}"), ("예측 대상", f"기준일 이후 {HORIZON_DAYS}일 이내 자발적 퇴사"),
        ("총인원", len(emp)), ("점수 대상", len(scored)), ("미분류(휴직)", int(on_leave.sum())),
        ("상", n_high), ("중", n_mid), ("하", n - n_high - n_mid),
        ("등급 기준", f"전사 상대순위: 상위 {int(TOP_HIGH*100)}% 상, 다음 {int(TOP_MID*100)}% 중, 나머지 하"),
        ("요약 1", line1), ("요약 2", line2), ("요약 3", line3),
        ("점수의 의미", "위험점수는 0~100의 순위용 값입니다. 퇴사 확률(%)이 아닙니다."),
        ("유지 우선순위", "핵심 인재 여부·유지 우선순위는 점수에 합치지 않았습니다. HR이 따로 판단합니다."),
        ("개인정보", "이름·사번은 넣지 않았습니다. 가명ID↔사번 대응표는 가명매핑 파일(HR 내부 전용)에만 있습니다."),
        ("파일 버전", "hr-risk 0.1.0"),
    ], columns=["항목", "내용"])

    check_df = pd.DataFrame(checks, columns=["점검 항목", "건수", "처리"])
    fut_df = pd.DataFrame(excluded_future, columns=["시트", "제외한 정보", "건수", "비고"])
    excl_df = pd.DataFrame({"점수 입력에서 뺀 열": EXCLUDED_COLUMNS,
                            "이유": ["식별 정보" if c == "name" else "민감 속성(차별 소지·본인이 바꿀 수 없음)" for c in EXCLUDED_COLUMNS]})
    limits = pd.DataFrame({"한계": [
        "규칙 기반 점수(7개 가설 백분위 평균)이며 학습된 예측 모델이 아니다. 가중치는 모두 같다.",
        "상/중/하는 상대 순위라 전사 위험이 모두 낮아도 '상'이 생긴다.",
        "근태·평가·보상 신호만 본다. 이직 제안, 개인 사정 등 데이터 밖 요인은 반영되지 않는다.",
        "입사 1년 미만은 인상률·직전 평가가 없어 해당 항목을 중립값으로 두었다.",
        "직원별 시트는 팀·직급·근속으로 개인이 추정될 수 있어 HR 내부에서만 본다. 공유는 조직별 시트만 한다.",
        "사후 점검(퇴사라벨)은 이번 합성 데이터에만 있다. 실제 월간 운영에서는 다음 달 실제 퇴사로 점검한다.",
    ]})
    action_df = pd.DataFrame([{"가설": h, "신호": HYPOTHESES[h][0], "권장 조치": a} for h, a in ACTIONS.items()])

    out = out_dir / f"퇴직위험_결과_{ym}.xlsx"
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        summary.to_excel(w, sheet_name="요약", index=False)
        staff.to_excel(w, sheet_name="직원별", index=False)
        org.to_excel(w, sheet_name="조직별", index=False)
        hyp.to_excel(w, sheet_name="가설과 검증", index=False, startrow=0)
        r0 = len(hyp) + 3
        if post is not None:
            pd.DataFrame([["사후 점검: 등급별 실제 퇴사율 (퇴사라벨, 점수 계산에는 미사용)"]]).to_excel(w, sheet_name="가설과 검증", index=False, header=False, startrow=r0 - 1)
            post.to_excel(w, sheet_name="가설과 검증", index=False, startrow=r0)
            r0 += len(post) + 3
        pd.DataFrame(list(counter.items()), columns=["반례 점검", "건수"]).to_excel(w, sheet_name="가설과 검증", index=False, startrow=r0)
        check_df.to_excel(w, sheet_name="데이터 점검", index=False)
        fut_df.to_excel(w, sheet_name="데이터 점검", index=False, startrow=len(check_df) + 3)
        excl_df.to_excel(w, sheet_name="데이터 점검", index=False, startrow=len(check_df) + len(fut_df) + 6)
        limits.to_excel(w, sheet_name="한계와 조치", index=False)
        action_df.to_excel(w, sheet_name="한계와 조치", index=False, startrow=len(limits) + 3)
        for ws in w.book.worksheets:
            for colcells in ws.columns:
                width = max(len(str(c.value)) if c.value is not None else 0 for c in colcells)
                ws.column_dimensions[colcells[0].column_letter].width = min(max(10, width * 1.6), 70)
            ws.freeze_panes = "A2"
    mp = out_dir / f"가명매핑_{ym}.xlsx"
    mapping.to_excel(mp, index=False)

    print(f"결과: {out}")
    print(f"가명 대응표(HR 내부 전용): {mp}")
    print("요약:")
    for l in (line1, line2, line3):
        print(" -", l)
    print("가설:", hyp.to_string(index=False))
    if post is not None:
        print(post.to_string(index=False))
    print("반례:", counter)


if __name__ == "__main__":
    main()

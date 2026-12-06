#!/usr/bin/env python3
"""outlook_master.csv 검증 → 수정폭·분기말 스냅샷·실적 오차 계산 → 엑셀·차트 생성.

사용 예:
  python build_tracker.py --master data/outlook_master.csv --actuals data/actuals.csv \
      --as-of 2026-12-31 --out-dir outputs/2026Q4
검증 오류가 있으면 오류 목록을 출력하고 종료코드 1로 끝난다 (산출물 생성 안 함).
Python 3.8+, pandas, matplotlib, openpyxl 필요.
"""
import argparse
import sys
from pathlib import Path

import pandas as pd

START = pd.Timestamp("2024-01-01")
REQUIRED = ["record_id", "institution", "inst_group", "report_name", "release_type",
            "release_date", "target_year", "period", "basis", "status", "collected_at"]
REQUIRED_IF_CONFIRMED = ["value", "source_url", "evidence_quote", "grade"]
PERIOD_BASIS = {"연간": "전년대비", "상반기": "전년동기대비", "하반기": "전년동기대비"}
STATUSES = {"확정", "미확인", "해당없음"}
GRADES = {"A", "B", "C"}
DOMESTIC = {"한국은행", "KDI"}
INTERNATIONAL = {"IMF", "OECD"}


def read_csv(path):
    return pd.read_csv(path, encoding="utf-8-sig", dtype=str).fillna("")


def validate(df, as_of):
    errs = []
    missing = [c for c in REQUIRED if c not in df.columns]
    if missing:
        return ["필수 열 없음: %s" % ", ".join(missing)]
    for c in REQUIRED_IF_CONFIRMED + ["supersedes"]:
        if c not in df.columns:
            df[c] = ""
    dup = df[df.duplicated("record_id", keep=False)]
    for rid in sorted(set(dup["record_id"])):
        errs.append("record_id 중복: %s" % rid)
    for i, r in df.iterrows():
        tag = "행 %d (%s)" % (i + 2, r["record_id"])
        for c in REQUIRED:
            if not str(r[c]).strip():
                errs.append("%s: %s 비어 있음" % (tag, c))
        d = pd.to_datetime(r["release_date"], errors="coerce")
        if pd.isna(d):
            errs.append("%s: release_date 형식 오류 '%s'" % (tag, r["release_date"]))
        elif not (START <= d <= as_of):
            errs.append("%s: release_date %s 가 수집 기간 밖 (기준일 이후 발표는 수치 입력 금지)"
                        % (tag, r["release_date"]))
        if r["status"] not in STATUSES:
            errs.append("%s: status '%s' 허용값 아님" % (tag, r["status"]))
        if r["period"] not in PERIOD_BASIS:
            errs.append("%s: period '%s' 허용값 아님" % (tag, r["period"]))
        elif r["basis"] != PERIOD_BASIS[r["period"]]:
            errs.append("%s: period=%s 이면 basis=%s 이어야 함 (현재 '%s')"
                        % (tag, r["period"], PERIOD_BASIS[r["period"]], r["basis"]))
        if not str(r["target_year"]).isdigit():
            errs.append("%s: target_year 정수 아님" % tag)
        if r["status"] == "확정":
            for c in REQUIRED_IF_CONFIRMED:
                if not str(r[c]).strip():
                    errs.append("%s: 확정 행인데 %s 비어 있음" % (tag, c))
            if r["value"] and pd.isna(pd.to_numeric(r["value"], errors="coerce")):
                errs.append("%s: value 숫자 아님 '%s'" % (tag, r["value"]))
            if r["grade"] and r["grade"] not in GRADES:
                errs.append("%s: grade '%s' 허용값 아님" % (tag, r["grade"]))
        elif r["value"].strip():
            errs.append("%s: status=%s 인데 value가 있음 (확정만 수치 기입)" % (tag, r["status"]))
        if r["status"] == "해당없음" and not r["source_url"].strip():
            errs.append("%s: 해당없음 근거 source_url 필요" % tag)
    bad_sup = set(df["supersedes"]) - set(df["record_id"]) - {""}
    for s in sorted(bad_sup):
        errs.append("supersedes 대상 없음: %s" % s)
    return errs


def confirmed(df):
    superseded = set(df["supersedes"]) - {""}
    c = df[(df["status"] == "확정") & (~df["record_id"].isin(superseded))].copy()
    c["release_date"] = pd.to_datetime(c["release_date"])
    c["target_year"] = c["target_year"].astype(int)
    c["value"] = pd.to_numeric(c["value"])
    return c.sort_values(["institution", "target_year", "period", "release_date"])


def revisions(c):
    keys = ["institution", "target_year", "period"]
    c = c.copy()
    c["prev_value"] = c.groupby(keys)["value"].shift(1)
    c["prev_release"] = c.groupby(keys)["release_date"].shift(1)
    c["revision_pp"] = (c["value"] - c["prev_value"]).round(2)
    return c


def quarter_ends(as_of):
    try:
        q = pd.date_range(START, as_of, freq="QE")  # pandas >= 2.2
    except ValueError:
        q = pd.date_range(START, as_of, freq="Q")
    return list(q) if len(q) and q[-1] == as_of.normalize() else list(q) + [as_of.normalize()]


def snapshots(c, as_of):
    rows = []
    annual = c[c["period"] == "연간"]
    for qe in quarter_ends(as_of):
        latest = (annual[annual["release_date"] <= qe]
                  .sort_values("release_date").groupby(["institution", "target_year"]).tail(1))
        for ty, g in latest.groupby("target_year"):
            for scope, gg in (("핵심", g[g["inst_group"] == "핵심"]), ("전체", g)):
                if gg.empty:
                    continue
                dom = gg[gg["institution"].isin(DOMESTIC)]["value"]
                intl = gg[gg["institution"].isin(INTERNATIONAL)]["value"]
                rows.append({
                    "quarter_end": qe.date(), "target_year": ty, "scope": scope,
                    "n_inst": len(gg), "mean": round(gg["value"].mean(), 2),
                    "min": gg["value"].min(), "max": gg["value"].max(),
                    "range": round(gg["value"].max() - gg["value"].min(), 2),
                    "domestic_mean": round(dom.mean(), 2) if len(dom) else None,
                    "intl_mean": round(intl.mean(), 2) if len(intl) else None,
                    "institutions": ", ".join("%s %.1f" % (a, v) for a, v in zip(gg["institution"], gg["value"])),
                })
    s = pd.DataFrame(rows)
    if not s.empty:
        s = s.sort_values(["scope", "target_year", "quarter_end"])
        s["mean_chg_vs_prev_q"] = s.groupby(["scope", "target_year"])["mean"].diff().round(2)
        s["dom_minus_intl"] = (s["domestic_mean"] - s["intl_mean"]).round(2)
    return s


def errors_vs_actual(c, actuals_path):
    if not actuals_path or not Path(actuals_path).exists():
        return pd.DataFrame()
    a = read_csv(actuals_path)
    a["release_date"] = pd.to_datetime(a["release_date"])
    a["target_year"] = a["target_year"].astype(int)
    a["value"] = pd.to_numeric(a["value"])
    a = a.sort_values("release_date").groupby(["target_year", "period"]).tail(1)
    a = a.rename(columns={"value": "actual", "release_date": "actual_release",
                          "estimate_type": "actual_type", "source_url": "actual_source"})
    m = c.merge(a[["target_year", "period", "actual", "actual_type", "actual_release", "actual_source"]],
                on=["target_year", "period"], how="inner")
    m["error_pp"] = (m["value"] - m["actual"]).round(2)
    return m[["institution", "report_name", "release_date", "target_year", "period", "value",
              "actual", "actual_type", "actual_release", "error_pp"]]


def coverage(df):
    df = df[~df["record_id"].isin(set(df["supersedes"]) - {""})]  # 정정으로 대체된 행 제외
    t = pd.crosstab(df["institution"], df["status"])
    for s in STATUSES:
        if s not in t.columns:
            t[s] = 0
    conf = df[df["status"] == "확정"]
    ab = conf.groupby("institution")["grade"].apply(lambda g: round((g.isin(["A", "B"])).mean() * 100, 1))
    t["AB_grade_pct"] = ab
    return t.reset_index()


def charts(c, out_dir):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib import font_manager
    for f in ("Malgun Gothic", "AppleGothic", "NanumGothic", "Noto Sans CJK KR", "WenQuanYi Zen Hei"):
        if any(f == x.name for x in font_manager.fontManager.ttflist):
            plt.rcParams["font.family"] = f
            break
    plt.rcParams["axes.unicode_minus"] = False
    paths = []
    annual = c[c["period"] == "연간"]
    for ty, g in annual.groupby("target_year"):
        fig, ax = plt.subplots(figsize=(10, 5))
        for inst, gi in g.groupby("institution"):
            gi = gi.sort_values("release_date")
            ax.step(gi["release_date"], gi["value"], where="post", marker="o", label=inst)
            last = gi.iloc[-1]
            ax.annotate("%.1f" % last["value"], (last["release_date"], last["value"]),
                        textcoords="offset points", xytext=(4, 4), fontsize=8)
        ax.set_title("%d년 한국 실질 GDP 성장률 전망 — 발표 회차별 추이" % ty)
        ax.set_ylabel("%, 전년대비")
        ax.set_xlabel("발표일")
        ax.grid(alpha=0.3)
        ax.legend(fontsize=8, ncol=4, loc="best")
        fig.autofmt_xdate()
        fig.tight_layout()
        p = Path(out_dir) / ("chart_target_%d.png" % ty)
        fig.savefig(p, dpi=150)
        plt.close(fig)
        paths.append(p)
    return paths


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--master", required=True)
    ap.add_argument("--actuals")
    ap.add_argument("--as-of", required=True, help="기준일 YYYY-MM-DD (분기말)")
    ap.add_argument("--out-dir", required=True)
    ap.add_argument("--validate-only", action="store_true")
    a = ap.parse_args()

    as_of = pd.Timestamp(a.as_of)
    df = read_csv(a.master)
    errs = validate(df, as_of)
    if errs:
        print("[검증 실패] %d건" % len(errs))
        for e in errs:
            print(" -", e)
        sys.exit(1)
    print("[검증 통과] 전체 %d행 (확정 %d / 미확인 %d / 해당없음 %d)" % (
        len(df), (df.status == "확정").sum(), (df.status == "미확인").sum(), (df.status == "해당없음").sum()))
    if a.validate_only:
        return

    out = Path(a.out_dir)
    out.mkdir(parents=True, exist_ok=True)
    c = revisions(confirmed(df))
    snap = snapshots(c, as_of)
    err = errors_vs_actual(c, a.actuals)
    cov = coverage(df)
    big = c[c["revision_pp"].abs() >= 1.0]

    xlsx = out / ("outlook_tracker_%dQ%d.xlsx" % (as_of.year, as_of.quarter))
    with pd.ExcelWriter(xlsx, engine="openpyxl") as w:
        df.to_excel(w, sheet_name="master_raw", index=False)
        c.to_excel(w, sheet_name="revisions", index=False)
        pivot = c[c["period"] == "연간"].pivot_table(
            index=["institution", "release_date", "report_name"], columns="target_year", values="value")
        pivot.to_excel(w, sheet_name="vintage_matrix")
        h = c[c["period"] != "연간"].pivot_table(
            index=["institution", "release_date", "target_year"], columns="period", values="value")
        if not h.empty:
            h.to_excel(w, sheet_name="half_year_yoy")
        if not snap.empty:
            snap.to_excel(w, sheet_name="quarter_snapshots", index=False)
        if not err.empty:
            err.to_excel(w, sheet_name="error_vs_actual", index=False)
        cov.to_excel(w, sheet_name="coverage", index=False)
        if not big.empty:
            big.to_excel(w, sheet_name="check_big_revisions", index=False)
    pngs = charts(c, out)
    print("[산출물] %s" % xlsx)
    for p in pngs:
        print("[차트]", p)
    if not big.empty:
        print("[재확인 필요] ±1.0%%p 이상 수정 %d건 → check_big_revisions 시트" % len(big))


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    main()

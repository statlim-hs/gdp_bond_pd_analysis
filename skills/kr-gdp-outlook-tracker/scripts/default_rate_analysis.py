#!/usr/bin/env python3
"""채권 등급전이 엑셀 → 연도별 부도율·등급 하향/상향 비율 → GDP 성장률과의 동행·후행 검증 → CSV·차트.

입력 엑셀 형식 (예: 채권부도율_2026.xlsx 첫 시트):
  연도 블록마다  [_, YYYY, 'AAA','AA','A','BBB','BB','B','D','sum', ...] 헤더 행 다음에
  기초등급 6행 [_, 'AAA'|..|'B', 기말 AAA..B 건수, D 건수, sum, ...] 이 이어진다.

사용 예:
  python default_rate_analysis.py --default-xlsx 채권부도율_2026.xlsx \
      --gdp data/gdp_actual_worldbank.json \
      --tracker-xlsx outputs/2026-12-03_latest/outlook_tracker_2026Q4.xlsx \
      --out-dir outputs/2026-12-03_latest
--gdp 는 세계은행 API JSON(NY.GDP.MKTP.KD.ZG) 또는 year,value CSV.
--tracker-xlsx 를 주면 build_tracker.py 의 최신 '핵심' 컨센서스를 차트에 점선으로 덧붙인다.
"""
import argparse
import json
import sys
from pathlib import Path

import numpy as np
import openpyxl
import pandas as pd

GRADES = ["AAA", "AA", "A", "BBB", "BB", "B"]
IG, SG = GRADES[:4], GRADES[4:]


def parse_transitions(path):
    ws = openpyxl.load_workbook(path, data_only=True).worksheets[0]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    recs = []
    for i, r in enumerate(rows):
        # 연도 헤더: 정수 연도 바로 오른쪽 칸이 'AAA'
        for c in range(len(r) - 1):
            if isinstance(r[c], int) and 1980 < r[c] < 2100 and r[c + 1] == "AAA":
                y, off = r[c], c
                body = {rr[off]: rr[off + 1: off + 9] for rr in rows[i + 1: i + 7]}
                if set(body) != set(GRADES):
                    raise ValueError("%d년 블록의 등급 행이 6개가 아님: %s" % (y, list(body)))
                d = {"year": y}
                for gi, g in enumerate(GRADES):
                    v = [x or 0 for x in body[g]]  # AAA..B, D, sum
                    if sum(v[:7]) != v[7]:
                        raise ValueError("%d년 %s 행 합계 불일치 (%s ≠ %s)" % (y, g, sum(v[:7]), v[7]))
                    d["n_" + g], d["d_" + g] = v[7], v[6]
                    d["up_" + g] = sum(v[:gi])
                    d["down_" + g] = sum(v[gi + 1:6]) + v[6]
                recs.append(d)
                break
    if not recs:
        raise ValueError("연도 블록을 찾지 못함")
    return pd.DataFrame(recs).set_index("year").sort_index()


def load_gdp(path):
    p = Path(path)
    if p.suffix.lower() == ".json":
        data = json.load(open(p, encoding="utf-8"))[1]
        return pd.Series({int(x["date"]): x["value"] for x in data if x["value"] is not None}).sort_index()
    s = pd.read_csv(p, encoding="utf-8-sig")
    return pd.Series(s.iloc[:, 1].values, index=s.iloc[:, 0].astype(int)).sort_index()


def latest_consensus(tracker_xlsx):
    s = pd.read_excel(tracker_xlsx, sheet_name="quarter_snapshots")
    s = s[s["scope"] == "핵심"]
    last = s["quarter_end"].max()
    s = s[(s["quarter_end"] == last) & (s["n_inst"] >= 2)]
    return pd.Series(s["mean"].values, index=s["target_year"].astype(int)), str(last)[:10]


def summarize(df, gdp):
    n = lambda gs: df[["n_" + g for g in gs]].sum(1)
    d = lambda gs: df[["d_" + g for g in gs]].sum(1)
    up = df[["up_" + g for g in GRADES]].sum(1)
    down = df[["down_" + g for g in GRADES]].sum(1)
    out = pd.DataFrame({
        "issuers": n(GRADES), "defaults": d(GRADES),
        "DR_all": d(GRADES) / n(GRADES) * 100,
        "DR_IG": d(IG) / n(IG) * 100, "DR_SG": d(SG) / n(SG) * 100,
        "DR_BBB": df.d_BBB / df.n_BBB * 100, "DR_BB": df.d_BB / df.n_BB * 100,
        "DR_B": df.d_B / df.n_B.replace(0, np.nan) * 100,
        "down_up_ratio": down / up.replace(0, np.nan),
        "SG_share": n(SG) / n(GRADES) * 100,
    })
    out["gdp"] = gdp.reindex(out.index).values
    out["gdp_lag1"] = gdp.reindex(out.index - 1).values
    longrun = {"DR_all": d(GRADES).sum() / n(GRADES).sum() * 100,
               "DR_IG": d(IG).sum() / n(IG).sum() * 100, "DR_SG": d(SG).sum() / n(SG).sum() * 100}
    return out, longrun


def lag_tests(s, start):
    s = s[s.index >= start].dropna(subset=["gdp"]).copy()
    t = np.arange(len(s))
    detr = {}
    for c in ["DR_all", "gdp", "down_up_ratio"]:
        b = np.polyfit(t, s[c].fillna(s[c].mean()), 1)
        detr[c] = s[c] - np.polyval(b, t)
        detr[c + "_slope"] = b[0]
    dDR, dg = s.DR_all.diff(), s.gdp.diff()
    rows = [
        ("원계열", "DR_all", s.DR_all.corr(s.gdp), s.DR_all.corr(s.gdp.shift(1))),
        ("추세 제거", "DR_all", detr["DR_all"].corr(detr["gdp"]), detr["DR_all"].corr(detr["gdp"].shift(1))),
        ("변화분", "ΔDR_all", dDR.corr(dg), dDR.corr(dg.shift(1))),
        ("추세 제거", "down_up_ratio", detr["down_up_ratio"].corr(detr["gdp"]),
         detr["down_up_ratio"].corr(detr["gdp"].shift(1))),
    ]
    res = pd.DataFrame(rows, columns=["method", "target", "corr_g_t", "corr_g_t-1"]).round(2)
    # 단순 회귀 R² (예측용 아님 — 설명력 확인용)
    r = s.dropna(subset=["gdp_lag1"])
    X = np.column_stack([np.ones(len(r)), r.gdp, r.gdp_lag1])
    b, *_ = np.linalg.lstsq(X, r.DR_all, rcond=None)
    r2 = 1 - ((r.DR_all - X @ b) ** 2).sum() / ((r.DR_all - r.DR_all.mean()) ** 2).sum()
    meta = {"n": len(s), "start": int(s.index.min()), "end": int(s.index.max()),
            "trend_DR_per_yr": round(detr["DR_all_slope"], 3), "trend_gdp_per_yr": round(detr["gdp_slope"], 3),
            "ols_R2": round(r2, 2), "ols_coef": [round(x, 3) for x in b]}
    return res, meta


def eras(out, bounds):
    rows = []
    for a, b in bounds:
        x = out.loc[a:b]
        if x.empty:
            continue
        rows.append({"period": "%d~%d" % (a, b), "gdp_avg": round(x.gdp.mean(), 2),
                     "DR_all": round(x.defaults.sum() / x.issuers.sum() * 100, 2),
                     "DR_SG_avg": round(x.DR_SG.mean(), 2), "down_up_avg": round(x.down_up_ratio.mean(), 2)})
    return pd.DataFrame(rows)


def chart(out, gdp, cons, cons_date, path):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib import font_manager
    for f in ("Malgun Gothic", "AppleGothic", "NanumGothic", "Noto Sans CJK KR", "WenQuanYi Zen Hei"):
        if any(f == x.name for x in font_manager.fontManager.ttflist):
            plt.rcParams["font.family"] = f
            break
    plt.rcParams["axes.unicode_minus"] = False
    fig, ax = plt.subplots(figsize=(11, 5))
    ax.bar(out.index, out.DR_SG, color="#c9d6ea", label="투기등급(BB·B) 부도율 %")
    ax.plot(out.index, out.DR_all, "o-", color="#2b5797", label="전체 부도율 %")
    ax.set_ylabel("부도율 %")
    ax2 = ax.twinx()
    g = gdp[gdp.index >= out.index.min()]
    ax2.plot(g.index, g.values, "s--", color="#d9534f", label="실질 GDP 성장률 %(우)")
    if cons is not None and len(cons):
        cx = [g.index.max()] + list(cons.index)
        cy = [g.iloc[-1]] + list(cons.values)
        ax2.plot(cx, cy, "s:", color="#d9534f", alpha=.5, label="GDP 전망 컨센서스(%s, 우)" % cons_date)
    ax2.axhline(0, color="gray", lw=.5)
    ax2.set_ylabel("GDP 성장률 %")
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper right", fontsize=8)
    ax.set_title("채권 부도율(연간 등급전이) vs 실질 GDP 성장률")
    fig.tight_layout()
    fig.savefig(path, dpi=150)
    plt.close(fig)


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--default-xlsx", required=True)
    ap.add_argument("--gdp", required=True)
    ap.add_argument("--tracker-xlsx")
    ap.add_argument("--out-dir", required=True)
    ap.add_argument("--test-start", type=int, default=2000, help="상관 검증 시작연도 (외환위기 직후 왜곡 제외용)")
    a = ap.parse_args()

    out_dir = Path(a.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    df = parse_transitions(a.default_xlsx)
    gdp = load_gdp(a.gdp)
    out, longrun = summarize(df, gdp)
    res, meta = lag_tests(out, a.test_start)
    last = int(out.index.max())
    era = eras(out, [(out.index.min(), 2007), (2008, 2015), (2016, 2020), (2021, last)])
    cons, cons_date = (latest_consensus(a.tracker_xlsx) if a.tracker_xlsx else (None, None))
    if cons is not None:
        cons = cons[cons.index > gdp.index.max()]

    out.round(2).to_csv(out_dir / "default_rate_summary.csv", encoding="utf-8-sig")
    res.to_csv(out_dir / "default_gdp_lag_tests.csv", index=False, encoding="utf-8-sig")
    era.to_csv(out_dir / "default_rate_eras.csv", index=False, encoding="utf-8-sig")
    chart(out, gdp, cons, cons_date, out_dir / "chart_default_vs_gdp.png")

    print("[부도율] %d~%d, 발행사-연 %d, 부도 %d" % (out.index.min(), last, out.issuers.sum(), out.defaults.sum()))
    print("[장기평균] 전체 %.2f%% / 투자등급 %.2f%% / 투기등급 %.2f%%" % (longrun["DR_all"], longrun["DR_IG"], longrun["DR_SG"]))
    print("[최근 3년]\n" + out.tail(3)[["issuers", "defaults", "DR_all", "DR_BB", "DR_B", "down_up_ratio", "gdp"]].round(2).to_string())
    print("[기간별]\n" + era.to_string(index=False))
    print("[동행·후행 검증] n=%(n)d (%(start)d~%(end)d), 추세 DR %(trend_DR_per_yr)+.3f%%p/년, GDP %(trend_gdp_per_yr)+.3f%%p/년" % meta)
    print(res.to_string(index=False))
    print("[회귀 설명력] R²=%.2f → %s" % (meta["ols_R2"], "예측식 사용 금지(설명력 낮음)" if meta["ols_R2"] < 0.3 else "보조 지표로만 사용"))
    if cons is not None:
        print("[컨센서스 %s] %s" % (cons_date, ", ".join("%d년 %.2f%%" % kv for kv in cons.items())))


if __name__ == "__main__":
    main()

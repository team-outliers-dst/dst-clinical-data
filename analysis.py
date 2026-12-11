#!/usr/bin/env python
"""AIRWAY-302 - Person 2: Q3, Q4, Q5 descriptive analysis.

Reads the 'Cleaned_Data' sheet of Cleaned_Data.xlsx (Person 1's output) and writes
tables (Person2_Tables.xlsx), figures (PNG) and a printed log. No hypothesis tests.
Usage:  python person2_analysis.py [path/to/Cleaned_Data.xlsx] [output_dir]
"""
import sys
from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

src = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("Cleaned_Data.xlsx")
out = Path(sys.argv[2]) if len(sys.argv) > 2 else Path(".")
out.mkdir(parents=True, exist_ok=True)

d = pd.read_excel(src, sheet_name="Cleaned_Data")
d["PEF_change"] = d["PEF_post"] - d["PEF_pre"]          # change within period
BR, PL = "Bronchavel", "Placebo"
COL = {BR: "#1f6fb5", PL: "#9a9a9a"}
R = {}                                                   # results for the report


def q1q3(s):
    return s.quantile(0.25), s.quantile(0.75)


def summ(s):
    """n, mean, SD, median, Q1, Q3, min, max of a Series (NaN dropped)."""
    s = s.dropna()
    q1, q3 = q1q3(s)
    return dict(n=len(s), mean=s.mean(), sd=s.std(ddof=1), median=s.median(),
                q1=q1, q3=q3, iqr=q3 - q1, min=s.min(), max=s.max())


# ------------------------------------------------------------------ Q3.1
subj = (d.sort_values("Period").groupby("SubjectID").first()
        .reset_index()[["SubjectID", "Sequence", "Age", "Sex"]])
p1pre = d[d.Period == 1].set_index("SubjectID")["PEF_pre"]
subj["P1_PEF_pre"] = subj["SubjectID"].map(p1pre)
rows = []
for seq in ["AB", "BA", "All"]:
    g = subj if seq == "All" else subj[subj.Sequence == seq]
    a, p = summ(g.Age), summ(g.P1_PEF_pre)
    nf = int((g.Sex == "F").sum())
    rows.append({"Sequence": seq, "n": len(g),
                 "Age mean (SD)": f"{a['mean']:.1f} ({a['sd']:.1f})",
                 "Age median (IQR)": f"{a['median']:.1f} ({a['q1']:.1f}-{a['q3']:.1f})",
                 "Female n (%)": f"{nf} ({100*nf/len(g):.1f}%)",
                 "Period 1 PEF_pre mean (SD)": f"{p['mean']:.1f} ({p['sd']:.1f})"})
t31 = pd.DataFrame(rows)

# ------------------------------------------------------------------ Q3.2
rows = []
for var, lab in [("PEF_pre", "PEF_pre (L/min)"), ("PEF_post", "PEF_post (L/min)"),
                 ("PEF_change", "Change PEF_post - PEF_pre (L/min)"),
                 ("Rescue_puffs_day", "Rescue puffs/day")]:
    for trt in [BR, PL]:
        s = summ(d.loc[d.Treatment == trt, var])
        rows.append({"Variable": lab, "Treatment": trt, "n": s["n"],
                     "Mean (SD)": f"{s['mean']:.1f} ({s['sd']:.1f})",
                     "Median (IQR)": f"{s['median']:.1f} ({s['q1']:.1f}-{s['q3']:.1f})",
                     "Min": f"{s['min']:.1f}", "Max": f"{s['max']:.1f}"})
t32 = pd.DataFrame(rows)
ae = d.groupby("Treatment")["AdverseEvent"].apply(lambda x: (x == "Yes").sum())
ae_n = d.groupby("Treatment")["AdverseEvent"].count()
t32ae = pd.DataFrame({"Treatment": [BR, PL],
                      "Periods with adverse event": [int(ae[BR]), int(ae[PL])],
                      "Periods": [int(ae_n[BR]), int(ae_n[PL])]})
t32ae["%"] = (100 * t32ae.iloc[:, 1] / t32ae.Periods).round(1)

# ------------------------------------------------------------------ Q3.3
rows = []
for seq in ["AB", "BA"]:
    for per in [1, 2]:
        g = d[(d.Sequence == seq) & (d.Period == per)]
        s = summ(g.PEF_post)
        rows.append({"Sequence": seq, "Period": per, "Treatment received": g.Treatment.iloc[0],
                     "n": s["n"], "PEF_post mean (SD)": f"{s['mean']:.1f} ({s['sd']:.1f})"})
t33 = pd.DataFrame(rows)

# ---- Q3.4 box plot
fig, ax = plt.subplots(figsize=(6, 4.5))
data = [d.loc[d.Treatment == t, "PEF_post"].dropna() for t in (PL, BR)]
bp = ax.boxplot(data, widths=0.5, patch_artist=True, showfliers=False,
                medianprops=dict(color="black"))
for patch, t in zip(bp["boxes"], (PL, BR)):
    patch.set(facecolor=COL[t], alpha=0.35)
rng = np.random.default_rng(1)
for i, (t, y) in enumerate(zip((PL, BR), data), start=1):
    ax.scatter(i + rng.uniform(-0.1, 0.1, len(y)), y, color=COL[t], s=28, zorder=3,
               edgecolor="white", linewidth=0.5)
ax.set_xticks([1, 2]); ax.set_xticklabels([f"Placebo\n(n={len(data[0])})", f"Bronchavel\n(n={len(data[1])})"])
ax.set_ylabel("Morning PEF_post (L/min)")
ax.set_title("PEF_post by treatment (all valid periods)")
ax.spines[["top", "right"]].set_visible(False)
fig.tight_layout(); fig.savefig(out / "fig_Q3_4_boxplot.png", dpi=200); plt.close(fig)

# ------------------------------------------------------------------ Q4
elig = d[d.Within_participant_eligible]
wide = elig.pivot(index="SubjectID", columns="Treatment", values="PEF_post")
wide["D"] = wide[BR] - wide[PL]
wide["Sequence"] = elig.groupby("SubjectID")["Sequence"].first()
sD = summ(wide.D)
sPost = {t: summ(d.loc[d.Treatment == t, "PEF_post"]) for t in (BR, PL)}
nD_pos, nD_20, nD_neg = int((wide.D > 0).sum()), int((wide.D >= 20).sum()), int((wide.D < 0).sum())
nD_zero = int((wide.D == 0).sum())
t41 = wide.reset_index()[["SubjectID", "Sequence", PL, BR, "D"]]
t42 = pd.DataFrame([{"n": sD["n"], "Mean": f"{sD['mean']:.1f}", "SD": f"{sD['sd']:.1f}",
                     "Median": f"{sD['median']:.1f}", "IQR": f"{sD['q1']:.1f}-{sD['q3']:.1f} ({sD['iqr']:.1f})",
                     "Min": f"{sD['min']:.1f}", "Max": f"{sD['max']:.1f}"}])

# ---- Q4.4 paired plot
fig, ax = plt.subplots(figsize=(6, 5.6))
for sid, r in wide.iterrows():
    c = "#1f6fb5" if r.D >= 20 else ("#c0392b" if r.D < 0 else "#7f8c8d")
    ax.plot([0, 1], [r[PL], r[BR]], "-o", color=c, alpha=0.8, lw=1.4, ms=4)
m = [wide[PL].mean(), wide[BR].mean()]
ax.plot([0, 1], m, "-s", color="black", lw=3, ms=8, label=f"Mean ({m[0]:.1f} to {m[1]:.1f})")
ax.set_xticks([0, 1]); ax.set_xticklabels(["Placebo", "Bronchavel"]); ax.set_xlim(-0.25, 1.25)
ax.set_ylabel("Morning PEF_post (L/min)")
ax.set_title(f"Paired PEF_post, one line per participant (n={len(wide)})")
from matplotlib.lines import Line2D
ax.legend(handles=[Line2D([0], [0], color="#1f6fb5", lw=2, label="D >= 20 L/min"),
                   Line2D([0], [0], color="#7f8c8d", lw=2, label="0 <= D < 20"),
                   Line2D([0], [0], color="#c0392b", lw=2, label="Better on placebo (D < 0)"),
                   Line2D([0], [0], color="black", lw=3, label="Group mean")], frameon=False, loc="upper center", bbox_to_anchor=(0.5, -0.08), ncol=2, fontsize=8)
ax.spines[["top", "right"]].set_visible(False)
fig.tight_layout(); fig.savefig(out / "fig_Q4_4_paired_plot.png", dpi=200); plt.close(fig)

# ---- Q4.5 outlier check on change within period under Bronchavel
chg = d[d.Treatment == BR].dropna(subset=["PEF_change"]).set_index("SubjectID")["PEF_change"]
q1, q3 = q1q3(chg); iqr = q3 - q1
lo, hi = q1 - 1.5 * iqr, q3 + 1.5 * iqr
z = (chg - chg.mean()) / chg.std(ddof=1)
flag_iqr = chg[(chg < lo) | (chg > hi)]
flag_z = z[z.abs() > 3]
out_ids = sorted(set(flag_iqr.index) | set(flag_z.index))
keep = chg.drop(out_ids)
R["q45"] = dict(n=len(chg), mean=chg.mean(), sd=chg.std(ddof=1), q1=q1, q3=q3, lo=lo, hi=hi,
                ids=out_ids, vals={i: chg[i] for i in out_ids}, z={i: z[i] for i in out_ids},
                iqr_ids=list(flag_iqr.index), z_ids=list(flag_z.index),
                mean_wo=keep.mean(), sd_wo=keep.std(ddof=1), n_wo=len(keep))
R["q45"]["rows"] = d[d.SubjectID.isin(out_ids)][["SubjectID", "Sequence", "Period", "Treatment", "PEF_pre", "PEF_post", "PEF_change"]].to_dict("records")

# ---- Q4.6 rescue use difference (same 21-participant set, both values present)
rw = elig.pivot(index="SubjectID", columns="Treatment", values="Rescue_puffs_day")
rw["Diff"] = rw[BR] - rw[PL]
rd = rw.dropna(subset=["Diff"])
sR = summ(rd.Diff)
R["q46_missing"] = sorted(set(rw.index) - set(rd.index))
# sensitivity: also allow A302-11 (rescue recorded in both periods; only PEF_post missing)
alt = d[(d.SubjectID != "A302-16")].pivot(index="SubjectID", columns="Treatment", values="Rescue_puffs_day")
alt["Diff"] = alt[BR] - alt[PL]
R["q46_alt"] = dict(n=int(alt.Diff.notna().sum()), mean=alt.Diff.mean(), sd=alt.Diff.std(ddof=1))
R["q46_pos"], R["q46_neg"] = int((rd.Diff < 0).sum()), int((rd.Diff > 0).sum())
t46 = pd.DataFrame([{"n": sR["n"], "Mean": f"{sR['mean']:.2f}", "SD": f"{sR['sd']:.2f}",
                     "Median": f"{sR['median']:.2f}", "IQR": f"{sR['q1']:.2f} to {sR['q3']:.2f}",
                     "Min": f"{sR['min']:.2f}", "Max": f"{sR['max']:.2f}"}])

# ------------------------------------------------------------------ Q5
p = elig.pivot(index="SubjectID", columns="Period", values="PEF_post")
wide["P2_minus_P1"] = p[2] - p[1]
pre = elig.pivot(index="SubjectID", columns="Period", values="PEF_pre")
wide["Pre_P1"], wide["Pre_P2"] = pre[1], pre[2]
wide["Pre_diff"] = pre[2] - pre[1]
rows = []
for seq in ["AB", "BA"]:
    s = summ(wide.loc[wide.Sequence == seq, "P2_minus_P1"])
    rows.append({"Sequence": seq, "n": s["n"], "Mean": f"{s['mean']:.1f}", "SD": f"{s['sd']:.1f}",
                 "Median": f"{s['median']:.1f}", "Min": f"{s['min']:.1f}", "Max": f"{s['max']:.1f}"})
t51 = pd.DataFrame(rows)
mAB = wide.loc[wide.Sequence == "AB", "P2_minus_P1"].mean()
mBA = wide.loc[wide.Sequence == "BA", "P2_minus_P1"].mean()
R["q52"] = dict(mAB=mAB, mBA=mBA, treat=(mBA - mAB) / 2, period=(mAB + mBA) / 2)
rows = []
for seq in ["AB", "BA"]:
    s = summ(wide.loc[wide.Sequence == seq, "D"])
    rows.append({"Sequence": seq, "n": s["n"], "Mean D": f"{s['mean']:.1f}", "SD": f"{s['sd']:.1f}",
                 "Median": f"{s['median']:.1f}", "Min": f"{s['min']:.1f}", "Max": f"{s['max']:.1f}"})
t53 = pd.DataFrame(rows)
R["q53"] = {s: wide.loc[wide.Sequence == s, "D"].mean() for s in ("AB", "BA")}
rows = []
for seq in ["AB", "BA"]:
    g = wide[wide.Sequence == seq].dropna(subset=["Pre_P1", "Pre_P2"])
    rows.append({"Sequence": seq, "n": len(g), "P1 PEF_pre mean": f"{g.Pre_P1.mean():.1f}",
                 "P2 PEF_pre mean": f"{g.Pre_P2.mean():.1f}",
                 "Mean (P2 - P1) PEF_pre": f"{g.Pre_diff.mean():.1f}", "SD": f"{g.Pre_diff.std(ddof=1):.1f}"})
    R.setdefault("q54", {})[seq] = (len(g), g.Pre_diff.mean(), g.Pre_diff.std(ddof=1))
t54 = pd.DataFrame(rows)
R["q54_missing"] = sorted(wide.index[wide.Pre_diff.isna()])
R["q55"] = d[d.SubjectID == "A302-16"][["SubjectID", "Sequence", "Period", "Treatment", "Period_start", "Period_end",
                                         "PEF_pre", "PEF_post", "PEF_change", "Rescue_puffs_day", "AdverseEvent", "Washout_days"]]
R["q55_D"] = (d[(d.SubjectID == "A302-16") & (d.Treatment == BR)].PEF_post.iloc[0]
              - d[(d.SubjectID == "A302-16") & (d.Treatment == PL)].PEF_post.iloc[0])

# ---- sensitivity (not required): effect of cleaning exclusions on D
# D if the 3 excluded participants had been kept where both PEF_post exist (only A302-16)
w_all = d.pivot(index="SubjectID", columns="Treatment", values="PEF_post")
w_all["D"] = w_all[BR] - w_all[PL]
R["D_with16"] = (w_all.D.dropna().count(), w_all.D.mean())
R["D_wo_outlier"] = wide.D.drop(out_ids, errors="ignore").agg(["mean", "std"]).to_dict()
R["sdD"], R["sdPost"] = sD["sd"], {t: sPost[t]["sd"] for t in (BR, PL)}
R["sD"] = sD
R["sR"] = sR
R["means"] = {t: sPost[t]["mean"] for t in (BR, PL)}

# ------------------------------------------------------------------ save tables
with pd.ExcelWriter(out / "Descriptive_Tables.xlsx") as xw:
    for name, t in [("Q3.1_characteristics", t31), ("Q3.2_outcomes", t32), ("Q3.2_adverse_events", t32ae),
                    ("Q3.3_2x2_cells", t33), ("Q4.1_wide_D", t41), ("Q4.2_D_summary", t42),
                    ("Q4.6_rescue_diff", t46), ("Q5.1_P2minusP1", t51), ("Q5.3_D_by_sequence", t53),
                    ("Q5.4_PEF_pre_carryover", t54), ("Q5.5_A302-16", R["q55"]),
                    ("Wide_all_columns", wide.reset_index())]:
        t.to_excel(xw, sheet_name=name[:31], index=False)
pd.to_pickle(dict(t31=t31, t32=t32, t32ae=t32ae, t33=t33, t41=t41, t42=t42, t46=t46, t51=t51, t53=t53, t54=t54,
                  R=R, wide=wide, rd=rd, chg=chg), out / "_results.pkl")

if __name__ == "__main__":
    pd.set_option("display.width", 250, "display.max_columns", 30)
    for n, t in [("Q3.1", t31), ("Q3.2", t32), ("AE", t32ae), ("Q3.3", t33), ("Q4.2 D", t42), ("Q4.6", t46),
                 ("Q5.1", t51), ("Q5.3", t53), ("Q5.4", t54)]:
        print("\n==", n); print(t.to_string(index=False))
    print("\nD>0:", nD_pos, " D>=20:", nD_20, " D<0:", nD_neg, " D==0:", nD_zero)
    print("\nSD PEF_post:", {k: round(v, 1) for k, v in R["sdPost"].items()}, " SD D:", round(sD["sd"], 1))
    print("\nQ4.5:", R["q45"]); print("\nQ4.6 missing:", R["q46_missing"], R["q46_alt"], R["q46_pos"], R["q46_neg"])
    print("\nQ5.2:", R["q52"]); print("Q5.3:", R["q53"]); print("Q5.4 missing:", R["q54_missing"])
    print("\nQ5.5:\n", R["q55"].to_string(index=False), "\nD for A302-16:", R["q55_D"])
    print("\nD incl A302-16:", R["D_with16"], " D w/o outlier:", R["D_wo_outlier"])
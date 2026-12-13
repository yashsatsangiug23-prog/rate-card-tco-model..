import sys, re, warnings
warnings.filterwarnings("ignore")
import pandas as pd

d = sys.argv[1]
raw = pd.concat([pd.read_csv(f"{d}/{f}") for f in ["gsa_calc_raw.csv","gsa_calc_raw_qa.csv","gsa_calc_raw_extra.csv","gsa_calc_raw_pm_desc.csv"]], ignore_index=True).drop_duplicates(subset=["role","id"])

pat = {
    "Software Developer": r"\b(software|application)s? (developer|engineer)\b",
    "Business Analyst": r"\bbusiness (systems? )?analyst\b",
    "Project Manager": r"\b(it |information technology |technical |software )?project manager\b",
    "QA / Test Analyst": r"\b(quality assurance|qa|test|testing|software test)\w* (analyst|engineer|specialist)\b|\bsoftware tester\b|\btester\b",
    "Database Administrator": r"\bdatabase (administrator|admin)\b|\bdba\b",
}
excl = r"intern|apprentice|trainee|\bsme\b|subject matter|executive|director|principal|program manager|clearance|cleared|ts/sci"

df = raw.copy()
df["lc"] = df["labor_category"].astype(str).str.lower()
keep = pd.Series(False, index=df.index)
for role, p in pat.items():
    keep |= (df["role"] == role) & df["lc"].str.contains(p, regex=True)
df = df[keep & ~df["lc"].str.contains(excl, regex=True)]
df = df[df["security_clearance"].astype(str).str.lower() != "true"]
df = df[(df["current_price"] >= 20) & (df["current_price"] <= 350)]
df = df[df["min_years_experience"].between(0, 30)]
df = df.drop_duplicates(subset=["role", "vendor_name", "labor_category", "current_price", "min_years_experience"])

def band(y):
    return "Junior (0-3 yrs)" if y <= 3 else ("Mid (4-7 yrs)" if y <= 7 else "Senior (8+ yrs)")
df["band"] = df["min_years_experience"].apply(band)

order_role = list(pat.keys())
order_band = ["Junior (0-3 yrs)", "Mid (4-7 yrs)", "Senior (8+ yrs)"]
df["role"] = pd.Categorical(df["role"], order_role, ordered=True)
df["band"] = pd.Categorical(df["band"], order_band, ordered=True)
df = df.sort_values(["role", "band", "current_price"]).reset_index(drop=True)
cols = ["role", "band", "labor_category", "vendor_name", "min_years_experience", "education_level", "worksite", "business_size", "schedule", "sin", "contract_end", "current_price", "id"]
df[cols].to_csv(f"{d}/gsa_clean.csv", index=False)

g = df.groupby(["role", "band"], observed=True)["current_price"]
summ = g.agg(n="count", p25=lambda s: s.quantile(.25), p50="median", p75=lambda s: s.quantile(.75)).round(2)
print(summ.to_string())
print("total", len(df))

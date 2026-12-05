"""
make_sample_data.py
Creates a practice data file: data/test_data.csv
(120 structural tests on 3 aerospace materials, with a few deliberate
data problems - missing values and duplicates - so the cleaning step has work to do)

Run:  python src/make_sample_data.py
"""
import os
import numpy as np
import pandas as pd

os.makedirs("data", exist_ok=True)
rng = np.random.default_rng(42)

materials = {
    # name: (average stress MPa, spread MPa)
    "Ti-6Al-4V": (520, 60),
    "Inconel 718": (600, 70),
    "Al 7075": (290, 35),
}

rows = []
for i in range(1, 121):
    mat = rng.choice(list(materials.keys()))
    mean, sd = materials[mat]
    temp = int(rng.integers(20, 401))                       # test temperature, deg C
    stress = rng.normal(mean, sd) + 0.15 * (temp - 20)       # stress rises a bit with temperature
    rows.append({
        "test_id": f"T{i:03d}",
        "date": (pd.Timestamp("2026-09-01") + pd.Timedelta(days=int(i // 4))).date(),
        "material": mat,
        "temperature_C": temp,
        "load_kN": round(float(rng.uniform(10, 60)), 1),
        "max_stress_MPa": round(float(stress), 1),
        "deflection_mm": round(float(stress * 0.004 + rng.normal(0, 0.1)), 3),
    })

df = pd.DataFrame(rows)

# Deliberate data problems (real data is always messy)
df.loc[[5, 40, 77], "max_stress_MPa"] = np.nan
df.loc[[12, 90], "deflection_mm"] = np.nan
df = pd.concat([df, df.iloc[[3, 60]]], ignore_index=True)   # 2 duplicate rows

df.to_csv("data/test_data.csv", index=False)
print("Created data/test_data.csv with", len(df), "rows")

import os
import numpy as np
import pandas as pd
from skimage.measure import regionprops_table

df_split = pd.read_csv("data/split.csv")
MASK_DIR = "data/masks"

particle_rows = []
batch_rows = []

for _, row in df_split.iterrows():
    img_name = row["image_name"]
    base = os.path.splitext(img_name)[0]
    mask_path = os.path.join(MASK_DIR, f"{base}.npy")
    
    if not os.path.exists(mask_path):
        continue
        
    mask = np.load(mask_path)
    props = regionprops_table(
        mask,
        properties=("label", "area", "perimeter", "major_axis_length", "minor_axis_length", "solidity", "eccentricity")
    )
    pdf = pd.DataFrame(props)
    
    # Filter tiny pixel noise (< 25 px) & zero-perimeter artifacts
    pdf = pdf[(pdf["area"] >= 25) & (pdf["perimeter"] > 0) & (pdf["minor_axis_length"] > 0)].copy()
    
    if len(pdf) == 0:
        # Heavily caked/agglomerated powder with zero discrete spheres
        batch_rows.append({
            "image_name": img_name, "split": row["split"], "flow_label": row["flow_label"],
            "particle_count": 0, "d10": 0.0, "d50": 0.0, "d90": 0.0, "span": 0.0,
            "mean_circularity": 0.0, "mean_solidity": 0.0, "mean_aspect_ratio": 0.0, "fines_ratio": 1.0
        })
        continue

    # Metallurgical Shape Descriptors
    pdf["d_eq"] = np.sqrt(4.0 * pdf["area"] / np.pi)
    pdf["circularity"] = np.clip((4.0 * np.pi * pdf["area"]) / (pdf["perimeter"] ** 2), 0.0, 1.0)
    pdf["aspect_ratio"] = pdf["major_axis_length"] / pdf["minor_axis_length"]
    
    # Volume-weighted PSD quantiles (D_eq^3) matching laser diffraction standards
    sorted_pdf = pdf.sort_values("d_eq")
    vol_weights = sorted_pdf["d_eq"] ** 3
    cum_vol = np.cumsum(vol_weights) / np.sum(vol_weights)
    
    d10 = np.interp(0.10, cum_vol, sorted_pdf["d_eq"])
    d50 = np.interp(0.50, cum_vol, sorted_pdf["d_eq"])
    d90 = np.interp(0.90, cum_vol, sorted_pdf["d_eq"])
    span = (d90 - d10) / d50 if d50 > 0 else 0.0
    
    pdf["d_norm"] = pdf["d_eq"] / d50 if d50 > 0 else 1.0
    pdf["image_name"] = img_name
    pdf["split"] = row["split"]
    particle_rows.append(pdf)
    
    fines_ratio = np.mean(pdf["d_eq"] < (0.5 * d50))
    batch_rows.append({
        "image_name": img_name,
        "split": row["split"],
        "flow_label": row["flow_label"],
        "particle_count": len(pdf),
        "d10": d10,
        "d50": d50,
        "d90": d90,
        "span": span,
        "mean_circularity": pdf["circularity"].mean(),
        "mean_solidity": pdf["solidity"].mean(),
        "mean_aspect_ratio": pdf["aspect_ratio"].mean(),
        "fines_ratio": fines_ratio
    })

particles_df = pd.concat(particle_rows, ignore_index=True)
batches_df = pd.DataFrame(batch_rows)

particles_df.to_csv("data/particles_df.csv", index=False)
batches_df.to_csv("data/batches_df.csv", index=False)

print(f"Extracted {len(particles_df)} total particles across {len(batches_df)} batches.")
print("\nBatch Feature Averages by Flow Regime (0 = Poor Flow, 1 = Good Flow):")
print(batches_df.groupby("flow_label")[["particle_count", "mean_circularity", "mean_solidity", "span"]].mean().round(3))
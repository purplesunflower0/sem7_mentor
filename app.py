import os
import cv2
import joblib
import numpy as np
import pandas as pd
import streamlit as st
import matplotlib.pyplot as plt
from skimage.measure import regionprops_table

st.set_page_config(page_title="PowderSight | SEM Flowability Inspector", layout="wide")
st.title("🔬 PowderSight: Automated SEM Powder Morphology & Flowability System")
st.caption("Instance-segmented metallurgical inspection (ASTM B213 Hall Flowmeter Proxy)")

@st.cache_resource
def load_assets():
    tier_a = joblib.load("models/tier_a_particle_xgb.pkl")
    tier_b = joblib.load("models/tier_b_flow_rf.pkl")
    batches = pd.read_csv("data/batches_df.csv")
    return tier_a, tier_b, batches

tier_a, tier_b, batches_df = load_assets()

# Sidebar: Select unseen test batch or any curated sample
st.sidebar.header("1. Select Powder Batch")
split_filter = st.sidebar.radio("Dataset Split", ["test", "train"], index=0)
subset = batches_df[batches_df["split"] == split_filter]
selected_img = st.sidebar.selectbox("SEM Micrograph", subset["image_name"].tolist())

st.sidebar.markdown("---")
st.sidebar.info("**Color Legend (Tier A)**\n- 🟢 **Green:** Spherical (Free-flowing)\n- 🟡 **Amber:** Elongated\n- 🔴 **Red:** Irregular / Satellited")

# Load image & mask
img_path = os.path.join("data/cropped_sem", selected_img)
mask_path = os.path.join("data/masks", f"{os.path.splitext(selected_img)[0]}.npy")
img = cv2.imread(img_path, cv2.IMREAD_GRAYSCALE)
mask = np.load(mask_path)

# Extract per-particle features & run Tier A + Tier B live inference
props = regionprops_table(
    mask,
    properties=("label", "area", "perimeter", "major_axis_length", "minor_axis_length", "solidity", "eccentricity")
)
pdf = pd.DataFrame(props)
pdf = pdf[(pdf["area"] >= 25) & (pdf["perimeter"] > 0) & (pdf["minor_axis_length"] > 0)].copy()

if len(pdf) > 0:
    pdf["d_eq"] = np.sqrt(4.0 * pdf["area"] / np.pi)
    pdf["circularity"] = np.clip((4.0 * np.pi * pdf["area"]) / (pdf["perimeter"] ** 2), 0.0, 1.0)
    pdf["aspect_ratio"] = pdf["major_axis_length"] / pdf["minor_axis_length"]

    sorted_pdf = pdf.sort_values("d_eq")
    cum_vol = np.cumsum(sorted_pdf["d_eq"] ** 3) / np.sum(sorted_pdf["d_eq"] ** 3)
    d10 = float(np.interp(0.10, cum_vol, sorted_pdf["d_eq"]))
    d50 = float(np.interp(0.50, cum_vol, sorted_pdf["d_eq"]))
    d90 = float(np.interp(0.90, cum_vol, sorted_pdf["d_eq"]))
    span = (d90 - d10) / d50 if d50 > 0 else 0.0
    pdf["d_norm"] = pdf["d_eq"] / d50 if d50 > 0 else 1.0

    # Tier A inference
    pdf["morph_pred"] = tier_a["model"].predict(pdf[tier_a["features"]])

    batch_row = pd.DataFrame([{
        "mean_circularity": pdf["circularity"].mean(),
        "mean_solidity": pdf["solidity"].mean(),
        "mean_aspect_ratio": pdf["aspect_ratio"].mean(),
        "span": span,
        "fines_ratio": np.mean(pdf["d_eq"] < (0.5 * d50)),
        "particle_count": len(pdf)
    }])
else:
    d10 = d50 = d90 = span = 0.0
    batch_row = pd.DataFrame([{
        "mean_circularity": 0.0, "mean_solidity": 0.0, "mean_aspect_ratio": 0.0,
        "span": 0.0, "fines_ratio": 1.0, "particle_count": 0
    }])

# Tier B inference
flow_prob = float(tier_b["model"].predict_proba(batch_row[tier_b["features"]])[0, 1])
flow_pred = "GOOD FLOW (Free-Flowing)" if flow_prob >= 0.5 else "POOR FLOW (Cohesive / Caked)"
actual_label = "Good Flow" if subset.loc[subset["image_name"] == selected_img, "flow_label"].values[0] == 1 else "Poor Flow"

# Top KPI Row
k1, k2, k3, k4, k5 = st.columns(5)
k1.metric("Flowability Verdict", "GOOD" if flow_prob >= 0.5 else "POOR", f"{max(flow_prob, 1-flow_prob)*100:.1f}% conf (Actual: {actual_label})")
k2.metric("Detected Grains", f"{len(pdf)}")
k3.metric("Mean Circularity", f"{batch_row['mean_circularity'].values[0]:.3f}")
k4.metric("Mean Solidity", f"{batch_row['mean_solidity'].values[0]:.3f}")
k5.metric("PSD Span (D90-D10)/D50", f"{span:.2f}")

# Visual Inspection Row
col1, col2 = st.columns(2)
with col1:
    st.subheader("Preprocessed SEM Micrograph")
    st.image(img, use_container_width=True, clamp=True)

with col2:
    st.subheader("Morphology-Classified Instance Overlay")
    overlay = cv2.cvtColor(img, cv2.COLOR_GRAY2RGB)
    color_map = {0: (46, 204, 113), 1: (241, 196, 15), 2: (231, 76, 60)}  # RGB: Green, Amber, Red
    if len(pdf) > 0:
        label_to_class = dict(zip(pdf["label"], pdf["morph_pred"]))
        color_mask = np.zeros_like(overlay)
        for lbl, cls_id in label_to_class.items():
            color_mask[mask == lbl] = color_map[cls_id]
        blended = np.where(mask[..., None] > 0, cv2.addWeighted(overlay, 0.55, color_mask, 0.45, 0), overlay)
    else:
        blended = overlay
    st.image(blended, use_container_width=True)

# Bottom Analytics Row: PSD Curve + Morphology Composition
if len(pdf) > 0:
    c1, c2 = st.columns(2)
    with c1:
        st.subheader("Volume-Weighted Particle Size Distribution (PSD)")
        fig, ax = plt.subplots(figsize=(6, 3.2))
        ax.plot(sorted_pdf["d_eq"], cum_vol * 100, color="#1f77b4", linewidth=2.2)
        for val, lbl, col in [(d10, f"D10: {d10:.1f}px", "#2ca02c"), (d50, f"D50: {d50:.1f}px", "#ff7f0e"), (d90, f"D90: {d90:.1f}px", "#d62728")]:
            ax.axvline(val, color=col, linestyle="--", label=lbl)
        ax.set_xlabel("Equivalent Circle Diameter D_eq (pixels)")
        ax.set_ylabel("Cumulative Volume (%)")
        ax.grid(alpha=0.3)
        ax.legend()
        plt.tight_layout()
        st.pyplot(fig)

    with c2:
        st.subheader("Particle Morphology Breakdown")
        counts = pdf["morph_pred"].map({0: "Spherical", 1: "Elongated", 2: "Irregular/Satellited"}).value_counts()
        fig2, ax2 = plt.subplots(figsize=(6, 3.2))
        counts.plot(kind="bar", color=["#2ecc71", "#f1c40f", "#e74c3c"][:len(counts)], ax=ax2)
        ax2.set_ylabel("Particle Count")
        ax2.set_xticklabels(ax2.get_xticklabels(), rotation=0)
        ax2.grid(axis="y", alpha=0.3)
        plt.tight_layout()
        st.pyplot(fig2)
import os
import joblib
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
from xgboost import XGBClassifier
from sklearn.ensemble import RandomForestClassifier
from sklearn.metrics import accuracy_score, f1_score, roc_auc_score, classification_report

os.makedirs("models", exist_ok=True)
os.makedirs("outputs", exist_ok=True)

particles_df = pd.read_csv("data/particles_df.csv")
batches_df = pd.read_csv("data/batches_df.csv")

# --- TIER A: Particle Morphology Classifier (37,112 particles) ---
# Assign physics-based morphological class: 0 = Spherical, 1 = Elongated, 2 = Irregular/Satellited
conds = [
    (particles_df["circularity"] >= 0.78) & (particles_df["solidity"] >= 0.90) & (particles_df["aspect_ratio"] <= 1.35),
    (particles_df["aspect_ratio"] > 1.35) & (particles_df["solidity"] >= 0.85)
]
particles_df["morph_class"] = np.select(conds, [0, 1], default=2)

tier_a_feats = ["circularity", "aspect_ratio", "solidity", "eccentricity", "d_norm"]
train_p = particles_df[particles_df["split"] == "train"]
test_p = particles_df[particles_df["split"] == "test"]

clf_a = XGBClassifier(n_estimators=150, max_depth=4, learning_rate=0.08, random_state=42, eval_metric="mlogloss")
clf_a.fit(train_p[tier_a_feats], train_p["morph_class"])

pred_a = clf_a.predict(test_p[tier_a_feats])
print("=== TIER A: Particle Morphology Classifier (Test Set) ===")
print(f"Accuracy: {accuracy_score(test_p['morph_class'], pred_a):.4f} | Macro F1: {f1_score(test_p['morph_class'], pred_a, average='macro'):.4f}")
print(classification_report(test_p["morph_class"], pred_a, target_names=["Spherical", "Elongated", "Irregular/Satellited"]))

# --- TIER B: Batch Flowability Classifier (120 batches) ---
tier_b_feats = ["mean_circularity", "mean_solidity", "mean_aspect_ratio", "span", "fines_ratio", "particle_count"]
train_b = batches_df[batches_df["split"] == "train"]
test_b = batches_df[batches_df["split"] == "test"]

clf_b = RandomForestClassifier(n_estimators=200, max_depth=5, random_state=42)
clf_b.fit(train_b[tier_b_feats], train_b["flow_label"])

pred_b = clf_b.predict(test_b[tier_b_feats])
prob_b = clf_b.predict_proba(test_b[tier_b_feats])[:, 1]
print("=== TIER B: Batch Flowability Predictor (Test Set: 24 Unseen Batches) ===")
print(f"Accuracy: {accuracy_score(test_b['flow_label'], pred_b):.4f} | ROC-AUC: {roc_auc_score(test_b['flow_label'], prob_b):.4f}")
print(classification_report(test_b["flow_label"], pred_b, target_names=["Poor Flow", "Good Flow"]))

# Save models & feature importance chart
joblib.dump({"model": clf_a, "features": tier_a_feats}, "models/tier_a_particle_xgb.pkl")
joblib.dump({"model": clf_b, "features": tier_b_feats}, "models/tier_b_flow_rf.pkl")

imp = pd.Series(clf_b.feature_importances_, index=tier_b_feats).sort_values()
plt.figure(figsize=(7, 4))
imp.plot(kind="barh", color="#2b6cb0")
plt.title("Tier B Flowability Predictor: Metallurgical Feature Importance")
plt.xlabel("Relative Importance")
plt.tight_layout()
plt.savefig("outputs/feature_importance.png", dpi=200)
print("Saved models/tier_a_particle_xgb.pkl, models/tier_b_flow_rf.pkl, and outputs/feature_importance.png")
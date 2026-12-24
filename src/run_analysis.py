"""End-to-end analysis for the UCI wine-quality project.

Data level -> method level -> analysis level -> validation level.
All numbers written to results/ and figures/ are produced by this script.
Run:  python src/run_analysis.py
"""
from __future__ import annotations

import hashlib
import json
import platform
import sys
import time
import warnings
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
# Local, project-scoped dependency folder (optional; ignored by git).
if (ROOT / ".pydeps").exists():
    sys.path.insert(0, str(ROOT / ".pydeps"))

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import scipy
import sklearn
from scipy import stats
from sklearn.dummy import DummyClassifier, DummyRegressor
from sklearn.ensemble import (
    HistGradientBoostingClassifier,
    HistGradientBoostingRegressor,
    RandomForestClassifier,
    RandomForestRegressor,
)
from sklearn.inspection import PartialDependenceDisplay, permutation_importance
from sklearn.linear_model import LogisticRegression, Ridge
from sklearn.metrics import (
    accuracy_score,
    average_precision_score,
    cohen_kappa_score,
    confusion_matrix,
    f1_score,
    matthews_corrcoef,
    mean_absolute_error,
    mean_squared_error,
    r2_score,
    roc_auc_score,
    roc_curve,
)
from sklearn.calibration import calibration_curve
from sklearn.model_selection import (
    GroupShuffleSplit,
    KFold,
    StratifiedKFold,
    cross_val_predict,
    cross_validate,
    train_test_split,
)
from sklearn.pipeline import make_pipeline
from sklearn.preprocessing import StandardScaler

warnings.filterwarnings("ignore")
RANDOM_STATE = 42
np.random.seed(RANDOM_STATE)

DATA_DIR = ROOT / "data"
FIG_DIR = ROOT / "figures"
RES_DIR = ROOT / "results"
for d in (DATA_DIR, FIG_DIR, RES_DIR):
    d.mkdir(parents=True, exist_ok=True)

FEATURES = [
    "fixed acidity", "volatile acidity", "citric acid", "residual sugar",
    "chlorides", "free sulfur dioxide", "total sulfur dioxide", "density",
    "pH", "sulphates", "alcohol",
]


def dump_json(obj, name):
    def conv(o):
        if isinstance(o, (np.integer,)):
            return int(o)
        if isinstance(o, (np.floating,)):
            return float(o)
        if isinstance(o, (np.bool_,)):
            return bool(o)
        if isinstance(o, np.ndarray):
            return o.tolist()
        raise TypeError(f"not serializable: {type(o)}")

    path = RES_DIR / name
    path.write_text(json.dumps(obj, ensure_ascii=False, indent=2, default=conv), encoding="utf-8")
    print(f"[saved] {path.relative_to(ROOT)}")


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    h.update(path.read_bytes())
    return h.hexdigest()


def rmse(y_true, y_pred):
    return float(np.sqrt(mean_squared_error(y_true, y_pred)))


def savefig(fig, name):
    path = FIG_DIR / name
    fig.tight_layout()
    fig.savefig(path, dpi=150, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print(f"[figure] {path.relative_to(ROOT)}")


def load_data():
    red = pd.read_csv(DATA_DIR / "winequality-red.csv", sep=";")
    white = pd.read_csv(DATA_DIR / "winequality-white.csv", sep=";")
    red["wine_type"] = "red"
    white["wine_type"] = "white"
    df = pd.concat([red, white], ignore_index=True)
    df["is_white"] = (df["wine_type"] == "white").astype(int)
    return red, white, df


def data_audit(red, white, df):
    print("=" * 70)
    print("DATA LEVEL")
    print("=" * 70)
    audit = {
        "dataset": "UCI Wine Quality (red + white)",
        "source": "https://archive.ics.uci.edu/dataset/186/wine+quality",
        "license": "CC BY 4.0",
        "red_rows": int(len(red)),
        "white_rows": int(len(white)),
        "rows": int(len(df)),
        "columns": int(df.shape[1]),
        "missing_values_total": int(df.isna().sum().sum()),
        "red_duplicates": int(red.duplicated().sum()),
        "white_duplicates": int(white.duplicated().sum()),
        "duplicates_total": int(df.duplicated(subset=FEATURES).sum()),
        "quality_distribution": {
            "red": {str(k): int(v) for k, v in red["quality"].value_counts().sort_index().items()},
            "white": {str(k): int(v) for k, v in white["quality"].value_counts().sort_index().items()},
            "all": {str(k): int(v) for k, v in df["quality"].value_counts().sort_index().items()},
        },
        "quality_summary": df.groupby("wine_type")["quality"].describe().round(3).to_dict(),
        "file_sha256": {
            "winequality-red.csv": sha256(DATA_DIR / "winequality-red.csv"),
            "winequality-white.csv": sha256(DATA_DIR / "winequality-white.csv"),
        },
        "environment": {
            "python": platform.python_version(),
            "pandas": pd.__version__,
            "numpy": np.__version__,
            "scikit-learn": sklearn.__version__,
            "scipy": scipy.__version__,
            "matplotlib": matplotlib.__version__,
        },
    }
    # duplicate group structure
    group = pd.util.hash_pandas_object(df[FEATURES], index=False)
    audit["unique_feature_vectors"] = int(group.nunique())
    audit["duplicate_groups"] = int((group.value_counts() > 1).sum())
    audit["rows_in_duplicate_groups"] = int(group.duplicated(keep=False).sum())
    audit["max_duplicate_group_size"] = int(group.value_counts().max())
    dump_json(audit, "data_audit.json")

    # ---- descriptive stats by type
    desc = df.groupby("wine_type")[FEATURES + ["quality"]].agg(["mean", "std"]).round(3)
    desc.to_csv(RES_DIR / "descriptive_stats_by_type.csv", encoding="utf-8-sig")

    # standardized mean difference (white - red)
    rows = []
    for f in FEATURES + ["quality"]:
        r, w = red[f], white[f]
        smd = (w.mean() - r.mean()) / np.sqrt((w.var(ddof=1) + r.var(ddof=1)) / 2)
        rows.append({"feature": f, "red_mean": r.mean(), "white_mean": w.mean(), "smd_white_minus_red": smd})
    diff = pd.DataFrame(rows).sort_values("smd_white_minus_red", key=lambda s: s.abs())
    diff.round(3).to_csv(RES_DIR / "type_mean_difference.csv", index=False, encoding="utf-8-sig")
    print(diff.round(2).to_string(index=False))

    # ---- Figure 1: quality distribution
    fig, ax = plt.subplots(figsize=(7.5, 4.2))
    qs = sorted(df["quality"].unique())
    width = 0.38
    for i, (t, color) in enumerate([("red", "#c0392b"), ("white", "#2e86c1")]):
        sub = df[df.wine_type == t]["quality"].value_counts().reindex(qs, fill_value=0)
        ax.bar(np.array(qs) - width / 2 + i * width, sub.values, width, label=t.title(), color=color)
    ax.set_xlabel("Quality score")
    ax.set_ylabel("Number of samples")
    ax.set_title("Quality score distribution by wine type")
    ax.set_xticks(qs)
    ax.legend()
    ax.grid(axis="y", alpha=0.3)
    savefig(fig, "fig01_quality_distribution.png")

    # ---- Figure 2: correlation heatmap (all data)
    corr = df[FEATURES + ["quality"]].corr()
    fig, ax = plt.subplots(figsize=(10.5, 8.5))
    im = ax.imshow(corr.values, cmap="coolwarm", vmin=-1, vmax=1)
    ax.set_xticks(range(len(corr)))
    ax.set_yticks(range(len(corr)))
    ax.set_xticklabels(corr.columns, rotation=45, ha="right", fontsize=8)
    ax.set_yticklabels(corr.columns, fontsize=8)
    for i in range(len(corr)):
        for j in range(len(corr)):
            ax.text(j, i, f"{corr.values[i, j]:.2f}", ha="center", va="center", fontsize=6.5)
    fig.colorbar(im, ax=ax, shrink=0.8, label="Pearson correlation")
    ax.set_title("Correlation matrix (red + white)")
    savefig(fig, "fig02_correlation_heatmap.png")

    # ---- Figure 3: standardized mean difference
    fig, ax = plt.subplots(figsize=(7.5, 4.5))
    d = diff.sort_values("smd_white_minus_red")
    colors = ["#c0392b" if v < 0 else "#2e86c1" for v in d["smd_white_minus_red"]]
    ax.barh(d["feature"], d["smd_white_minus_red"], color=colors)
    ax.axvline(0, color="black", lw=0.8)
    ax.set_xlabel("Standardized mean difference (white − red)")
    ax.set_title("Feature shift between wine types")
    ax.grid(axis="x", alpha=0.3)
    savefig(fig, "fig03_type_shift.png")

    return audit


def build_features(df):
    df = df.copy()
    # Domain-motivated ratio features used only in the ablation experiment.
    df["total_acidity"] = df["fixed acidity"] + df["volatile acidity"] + df["citric acid"]
    df["bound_so2"] = df["total sulfur dioxide"] - df["free sulfur dioxide"]
    df["free_so2_ratio"] = df["free sulfur dioxide"] / df["total sulfur dioxide"].clip(lower=1e-6)
    df["alcohol_density"] = df["alcohol"] / df["density"]
    return df


def regression_experiments(df):
    print("=" * 70)
    print("METHOD LEVEL - regression")
    print("=" * 70)
    base_X = df[FEATURES + ["is_white"]].copy()
    y = df["quality"].to_numpy()

    strat = df["wine_type"] + "_" + df["quality"].astype(str)
    X_tr, X_te, y_tr, y_te, idx_tr, idx_te = train_test_split(
        base_X, y, np.arange(len(df)), test_size=0.2, random_state=RANDOM_STATE, stratify=strat
    )
    split_info = {
        "n_train": int(len(idx_tr)), "n_test": int(len(idx_te)),
        "test_rows": int(len(idx_te)),
        "test_quality_distribution": {str(k): int(v) for k, v in pd.Series(y_te).value_counts().sort_index().items()},
        "test_type_counts": df.iloc[idx_te]["wine_type"].value_counts().to_dict(),
    }
    dump_json(split_info, "split_info.json")

    models = {
        "Dummy (mean)": DummyRegressor(strategy="mean"),
        "Ridge": make_pipeline(StandardScaler(), Ridge(alpha=1.0)),
        "RandomForest": RandomForestRegressor(
            n_estimators=300, min_samples_leaf=2, max_features=1.0,
            random_state=RANDOM_STATE, n_jobs=-1,
        ),
        "HistGradientBoosting": HistGradientBoostingRegressor(
            max_iter=300, learning_rate=0.05, max_leaf_nodes=31,
            l2_regularization=1.0, random_state=RANDOM_STATE,
        ),
    }

    cv = KFold(n_splits=5, shuffle=True, random_state=RANDOM_STATE)
    scoring = {"rmse": "neg_root_mean_squared_error", "mae": "neg_mean_absolute_error", "r2": "r2"}
    rows = []
    fold_rows = []
    fitted = {}
    for name, model in models.items():
        res = cross_validate(model, base_X, y, cv=cv, scoring=scoring, return_train_score=False, n_jobs=1)
        rows.append({
            "model": name,
            "rmse_mean": -res["test_rmse"].mean(),
            "rmse_std": res["test_rmse"].std(),
            "mae_mean": -res["test_mae"].mean(),
            "mae_std": res["test_mae"].std(),
            "r2_mean": res["test_r2"].mean(),
        })
        for k in range(5):
            fold_rows.append({"model": name, "fold": k + 1,
                              "rmse": -res["test_rmse"][k], "mae": -res["test_mae"][k], "r2": res["test_r2"][k]})
        model.fit(X_tr, y_tr)
        fitted[name] = model
    cv_df = pd.DataFrame(rows).sort_values("rmse_mean")
    cv_df.round(4).to_csv(RES_DIR / "regression_cv.csv", index=False, encoding="utf-8-sig")
    pd.DataFrame(fold_rows).round(4).to_csv(RES_DIR / "regression_cv_folds.csv", index=False, encoding="utf-8-sig")
    print(cv_df.round(3).to_string(index=False))

    # paired t-test: best CV model vs Ridge on fold RMSE
    best_name = str(cv_df.iloc[0]["model"])
    folds = pd.DataFrame(fold_rows)
    best_r = folds[folds.model == best_name]["rmse"].to_numpy()
    ridge_r = folds[folds.model == "Ridge"]["rmse"].to_numpy()
    t_stat, p_val = stats.ttest_rel(best_r, ridge_r)
    dump_json({"comparison": f"{best_name} vs Ridge", "metric": "fold RMSE",
               "t_statistic": float(t_stat), "p_value_two_sided": float(p_val)},
              "paired_ttest.json")

    best_model = fitted[best_name]
    pred = best_model.predict(X_te)
    test_metrics = {
        "model": best_name,
        "rmse": rmse(y_te, pred),
        "mae": float(mean_absolute_error(y_te, pred)),
        "r2": float(r2_score(y_te, pred)),
        "spearman": float(stats.spearmanr(y_te, pred).statistic),
        "by_type": {},
    }
    for t in ["red", "white"]:
        m = df.iloc[idx_te]["wine_type"].to_numpy() == t
        test_metrics["by_type"][t] = {
            "n": int(m.sum()),
            "rmse": rmse(y_te[m], pred[m]),
            "mae": float(mean_absolute_error(y_te[m], pred[m])),
            "r2": float(r2_score(y_te[m], pred[m])),
        }
    dump_json(test_metrics, "test_regression_metrics.json")
    print(test_metrics)

    # ---- Figure 4: CV comparison
    fig, ax = plt.subplots(figsize=(7.8, 4.3))
    order = cv_df.sort_values("rmse_mean")
    colors = ["#1f77b4", "#7fb3d5", "#f39c12", "#27ae60"][:len(order)]
    ax.barh(order["model"], order["rmse_mean"], xerr=order["rmse_std"], color=colors[: len(order)], capsize=3)
    ax.set_xlabel("5-fold CV RMSE (lower is better)")
    ax.set_title("Regression model comparison")
    ax.grid(axis="x", alpha=0.3)
    savefig(fig, "fig04_model_comparison.png")

    # ---- Figure 5: residuals
    resid = y_te - pred
    fig, axes = plt.subplots(1, 2, figsize=(10, 4))
    axes[0].hist(resid, bins=40, color="#5dade2", edgecolor="white")
    axes[0].axvline(0, color="black", lw=1)
    axes[0].set_xlabel("Residual (true − predicted)")
    axes[0].set_ylabel("Count")
    axes[0].set_title("Residual distribution (test set)")
    for t, color in [("red", "#c0392b"), ("white", "#2e86c1")]:
        m = df.iloc[idx_te]["wine_type"].to_numpy() == t
        axes[1].hist(resid[m], bins=30, alpha=0.6, label=f"{t} (RMSE={np.sqrt(np.mean(resid[m] ** 2)):.3f})", color=color)
    axes[1].axvline(0, color="black", lw=1)
    axes[1].set_xlabel("Residual")
    axes[1].set_title("Residuals by wine type")
    axes[1].legend(fontsize=8)
    savefig(fig, "fig05_residuals.png")

    # residuals by true quality
    bias = []
    for q in sorted(np.unique(y_te)):
        m = y_te == q
        bias.append({"quality": int(q), "n": int(m.sum()), "mean_residual": float(resid[m].mean()),
                     "mae": float(np.mean(np.abs(resid[m])))})
    pd.DataFrame(bias).round(3).to_csv(RES_DIR / "residual_by_quality.csv", index=False, encoding="utf-8-sig")

    # worst errors
    err_df = df.iloc[idx_te][["wine_type", "quality"] + FEATURES].copy()
    err_df["predicted"] = pred
    err_df["abs_error"] = np.abs(resid)
    err_df.sort_values("abs_error", ascending=False).head(10).round(3).to_csv(
        RES_DIR / "worst_errors.csv", index=False, encoding="utf-8-sig"
    )

    return base_X, y, idx_tr, idx_te, fitted, (X_tr, X_te, y_tr, y_te), best_model


def classification_experiments(df):
    print("=" * 70)
    print("METHOD LEVEL - classification (quality >= 7 = good)")
    print("=" * 70)
    X = df[FEATURES + ["is_white"]].copy()
    y_bin = (df["quality"] >= 7).astype(int).to_numpy()
    strat = df["wine_type"] + "_" + y_bin.astype(str)
    X_tr, X_te, y_tr, y_te = train_test_split(
        X, y_bin, test_size=0.2, random_state=RANDOM_STATE, stratify=strat
    )
    models = {
        "Dummy (prior)": DummyClassifier(strategy="prior"),
        "LogisticRegression": make_pipeline(StandardScaler(), LogisticRegression(max_iter=2000)),
        "RandomForest": RandomForestClassifier(
            n_estimators=300, min_samples_leaf=2, random_state=RANDOM_STATE, n_jobs=-1
        ),
        "HistGradientBoosting": HistGradientBoostingClassifier(
            max_iter=300, learning_rate=0.05, max_leaf_nodes=31,
            l2_regularization=1.0, random_state=RANDOM_STATE,
        ),
    }
    cv = StratifiedKFold(n_splits=5, shuffle=True, random_state=RANDOM_STATE)
    rows = []
    for name, model in models.items():
        res = cross_validate(
            model, X, y_bin, cv=cv, n_jobs=1,
            scoring={"roc_auc": "roc_auc", "pr_auc": "average_precision", "f1": "f1", "accuracy": "accuracy"},
        )
        rows.append({
            "model": name,
            "roc_auc": res["test_roc_auc"].mean(),
            "roc_auc_std": res["test_roc_auc"].std(),
            "pr_auc": res["test_pr_auc"].mean(),
            "f1": res["test_f1"].mean(),
            "accuracy": res["test_accuracy"].mean(),
        })
    clf_df = pd.DataFrame(rows).sort_values("roc_auc", ascending=False)
    clf_df.round(4).to_csv(RES_DIR / "classification_cv.csv", index=False, encoding="utf-8-sig")
    print(clf_df.round(3).to_string(index=False))

    # ---- final binary model: best CV ROC-AUC model
    final = models[str(clf_df.iloc[0]["model"])]
    final.fit(X_tr, y_tr)
    prob = final.predict_proba(X_te)[:, 1]
    pred05 = (prob >= 0.5).astype(int)
    bin_metrics = {
        "model": str(clf_df.iloc[0]["model"]),
        "positive_rate_train": float(y_tr.mean()),
        "positive_rate_test": float(y_te.mean()),
        "roc_auc": float(roc_auc_score(y_te, prob)),
        "pr_auc": float(average_precision_score(y_te, prob)),
        "f1@0.5": float(f1_score(y_te, pred05)),
        "accuracy@0.5": float(accuracy_score(y_te, pred05)),
        "mcc@0.5": float(matthews_corrcoef(y_te, pred05)),
        "confusion_matrix@0.5": confusion_matrix(y_te, pred05).tolist(),
    }

    # threshold selection with out-of-fold probabilities on the training set
    oof = cross_val_predict(
        RandomForestClassifier(
            n_estimators=300, min_samples_leaf=2, random_state=RANDOM_STATE, n_jobs=-1,
        ),
        X_tr, y_tr, cv=cv, method="predict_proba", n_jobs=1,
    )[:, 1]
    thresholds = np.linspace(0.05, 0.95, 91)
    f1s = [f1_score(y_tr, (oof >= t).astype(int)) for t in thresholds]
    best_t = float(thresholds[int(np.argmax(f1s))])
    pred_t = (prob >= best_t).astype(int)
    bin_metrics["oof_best_threshold"] = best_t
    bin_metrics["f1@oof_best_threshold"] = float(f1_score(y_te, pred_t))
    bin_metrics["mcc@oof_best_threshold"] = float(matthews_corrcoef(y_te, pred_t))
    bin_metrics["confusion_matrix@oof_best_threshold"] = confusion_matrix(y_te, pred_t).tolist()
    dump_json(bin_metrics, "test_classification_metrics.json")
    print(bin_metrics)

    # ROC curve + threshold curve
    fig, axes = plt.subplots(1, 2, figsize=(10, 4))
    fpr, tpr, _ = roc_curve(y_te, prob)
    axes[0].plot(fpr, tpr, color="#2e86c1", lw=2, label=f"ROC AUC = {bin_metrics['roc_auc']:.3f}")
    axes[0].plot([0, 1], [0, 1], "--", color="grey", lw=1)
    axes[0].set_xlabel("False positive rate")
    axes[0].set_ylabel("True positive rate")
    axes[0].set_title(f"ROC curve (test set, {bin_metrics['model']})")
    axes[0].legend(loc="lower right")
    axes[1].plot(thresholds, f1s, color="#27ae60")
    axes[1].axvline(best_t, ls="--", color="#c0392b", label=f"best OOF threshold = {best_t:.2f}")
    axes[1].axvline(0.5, ls=":", color="black", label="0.5")
    axes[1].set_xlabel("Threshold")
    axes[1].set_ylabel("F1 score")
    axes[1].set_title("F1 vs probability threshold (training OOF)")
    axes[1].legend(fontsize=8)
    savefig(fig, "fig06_roc_threshold.png")

    # calibration
    frac_pos, mean_pred = calibration_curve(y_te, prob, n_bins=10, strategy="quantile")
    fig, ax = plt.subplots(figsize=(5.2, 4.6))
    ax.plot(mean_pred, frac_pos, "o-", color="#2e86c1", label=str(bin_metrics["model"]))
    ax.plot([0, 1], [0, 1], "--", color="grey", label="Perfect calibration")
    ax.set_xlabel("Mean predicted probability")
    ax.set_ylabel("Observed fraction of good wines")
    ax.set_title("Calibration curve (test set)")
    ax.legend(fontsize=8)
    savefig(fig, "fig07_calibration.png")

    # ordinal classification (6 classes)
    y_ord = df["quality"].to_numpy()
    labels = sorted(np.unique(y_ord))
    strat_ord = df["wine_type"] + "_" + df["quality"].astype(str)
    Xo_tr, Xo_te, yo_tr, yo_te = train_test_split(
        X, y_ord, test_size=0.2, random_state=RANDOM_STATE, stratify=strat_ord
    )
    ord_model = RandomForestClassifier(
        n_estimators=300, min_samples_leaf=2, random_state=RANDOM_STATE, n_jobs=-1,
    )
    ord_model.fit(Xo_tr, yo_tr)
    ord_pred = ord_model.predict(Xo_te)
    ord_metrics = {
        "model": "RandomForestClassifier",
        "quadratic_weighted_kappa": float(cohen_kappa_score(yo_te, ord_pred, weights="quadratic")),
        "accuracy": float(accuracy_score(yo_te, ord_pred)),
        "macro_f1": float(f1_score(yo_te, ord_pred, average="macro")),
        "labels": [int(v) for v in labels],
        "confusion_matrix": confusion_matrix(yo_te, ord_pred, labels=labels).tolist(),
    }
    dump_json(ord_metrics, "ordinal_classification_metrics.json")
    print(ord_metrics)

    cm = np.array(ord_metrics["confusion_matrix"])
    fig, ax = plt.subplots(figsize=(6.2, 5.2))
    im = ax.imshow(cm, cmap="Blues")
    ax.set_xticks(range(len(labels)))
    ax.set_yticks(range(len(labels)))
    ax.set_xticklabels(labels)
    ax.set_yticklabels(labels)
    ax.set_xlabel("Predicted quality")
    ax.set_ylabel("True quality")
    ax.set_title("Ordinal quality confusion matrix (test set)")
    for i in range(len(labels)):
        for j in range(len(labels)):
            ax.text(j, i, str(cm[i, j]), ha="center", va="center", fontsize=8,
                    color="white" if cm[i, j] > cm.max() * 0.55 else "black")
    fig.colorbar(im, ax=ax, shrink=0.8)
    savefig(fig, "fig08_ordinal_confusion.png")

    return bin_metrics


def cross_type_transfer(df):
    print("=" * 70)
    print("ANALYSIS LEVEL - cross-type transfer")
    print("=" * 70)
    rows = []
    parts = {}
    for t in ["red", "white"]:
        d = df[df.wine_type == t]
        parts[t] = train_test_split(d, test_size=0.2, random_state=RANDOM_STATE)
    train_red, test_red = parts["red"]
    train_white, test_white = parts["white"]
    train_combined = pd.concat([train_red, train_white], ignore_index=True)

    def fit_eval(train_df, test_df, tag, use_type_feature):
        cols = FEATURES + (["is_white"] if use_type_feature else [])
        model = RandomForestRegressor(
            n_estimators=300, min_samples_leaf=2, random_state=RANDOM_STATE, n_jobs=-1,
        )
        model.fit(train_df[cols], train_df["quality"])
        p = model.predict(test_df[cols])
        rows.append({
            "train": tag[0], "test": tag[1],
            "train_n": int(len(train_df)), "test_n": int(len(test_df)),
            "rmse": rmse(test_df["quality"], p),
            "mae": float(mean_absolute_error(test_df["quality"], p)),
            "r2": float(r2_score(test_df["quality"], p)),
        })

    # within-type baselines on a fixed 20% hold-out per wine type
    fit_eval(train_red, test_red, ("red", "red"), use_type_feature=False)
    fit_eval(train_white, test_white, ("white", "white"), use_type_feature=False)
    # cross-type transfer on the same hold-out sets
    fit_eval(train_red, test_white, ("red", "white"), use_type_feature=False)
    fit_eval(train_white, test_red, ("white", "red"), use_type_feature=False)
    # combined model, with wine type as an explicit feature
    fit_eval(train_combined, test_red, ("combined", "red"), use_type_feature=True)
    fit_eval(train_combined, test_white, ("combined", "white"), use_type_feature=True)

    transfer = pd.DataFrame(rows).sort_values(["train", "test"])
    transfer.round(4).to_csv(RES_DIR / "cross_type_transfer.csv", index=False, encoding="utf-8-sig")
    print(transfer.round(3).to_string(index=False))

    # matrix for plot (train red/white/combined x test red/white)
    matrix = np.full((3, 2), np.nan)
    train_order = ["red", "white", "combined"]
    test_order = ["red", "white"]
    for _, r in transfer.iterrows():
        matrix[train_order.index(r["train"]), test_order.index(r["test"])] = r["rmse"]
    fig, ax = plt.subplots(figsize=(5.8, 4.4))
    im = ax.imshow(matrix, cmap="YlOrRd", aspect="auto")
    ax.set_xticks(range(2))
    ax.set_xticklabels(["Red test", "White test"])
    ax.set_yticks(range(3))
    ax.set_yticklabels(["Trained red", "Trained white", "Trained combined (+type)"])
    for i in range(3):
        for j in range(2):
            ax.text(j, i, f"{matrix[i, j]:.3f}", ha="center", va="center",
                    color="black" if matrix[i, j] < np.nanmax(matrix) * 0.75 else "white")
    ax.set_title("RMSE under cross-type transfer")
    fig.colorbar(im, ax=ax, label="RMSE")
    savefig(fig, "fig09_transfer_matrix.png")
    return transfer


def leakage_audit(df):
    print("=" * 70)
    print("VALIDATION LEVEL - duplicate leakage")
    print("=" * 70)
    X = df[FEATURES + ["is_white"]].copy()
    y = df["quality"].to_numpy()
    groups = pd.util.hash_pandas_object(df[FEATURES], index=False).to_numpy()

    model_params = dict(n_estimators=300, min_samples_leaf=2, random_state=RANDOM_STATE, n_jobs=-1)
    res = []
    for seed in [0, 1, 2, 3, 4]:
        # random split
        tr_idx, te_idx = train_test_split(np.arange(len(df)), test_size=0.2, random_state=seed)
        m = RandomForestRegressor(**model_params)
        m.fit(X.iloc[tr_idx], y[tr_idx])
        p = m.predict(X.iloc[te_idx])
        train_groups = set(groups[tr_idx])
        leak_rate = float(np.mean([g in train_groups for g in groups[te_idx]]))
        res.append({"seed": seed, "scheme": "random", "rmse": rmse(y[te_idx], p), "leak_rate": leak_rate})
        # group split
        gss = GroupShuffleSplit(n_splits=1, test_size=0.2, random_state=seed)
        gtr, gte = next(gss.split(X, y, groups))
        m2 = RandomForestRegressor(**model_params)
        m2.fit(X.iloc[gtr], y[gtr])
        p2 = m2.predict(X.iloc[gte])
        train_groups2 = set(groups[gtr])
        leak2 = float(np.mean([g in train_groups2 for g in groups[gte]]))
        res.append({"seed": seed, "scheme": "group", "rmse": rmse(y[gte], p2), "leak_rate": leak2})

    res_df = pd.DataFrame(res)
    res_df.round(4).to_csv(RES_DIR / "leakage_audit.csv", index=False, encoding="utf-8-sig")
    summary = res_df.groupby("scheme").agg(rmse_mean=("rmse", "mean"), rmse_std=("rmse", "std"),
                                           leak_rate_mean=("leak_rate", "mean")).round(4).to_dict()
    dump_json({"per_seed": res, "summary": summary,
               "note": "leak_rate = share of test rows whose exact feature vector also appears in training"},
              "leakage_audit.json")
    print(summary)

    fig, ax = plt.subplots(figsize=(6.2, 4.2))
    plot_df = res_df.groupby("scheme")["rmse"].agg(["mean", "std"])
    plot_df = plot_df.loc[["random", "group"]]
    ax.bar(["Random split", "Duplicate-group split"], plot_df["mean"], yerr=plot_df["std"],
           color=["#e67e22", "#27ae60"], capsize=4)
    ax.set_ylabel("Test RMSE (mean ± sd over 5 seeds)")
    ax.set_title("Effect of duplicate leakage on test RMSE")
    ax.grid(axis="y", alpha=0.3)
    savefig(fig, "fig10_leakage.png")
    return res_df


def feature_ablation(df):
    print("=" * 70)
    print("ANALYSIS LEVEL - feature ablation")
    print("=" * 70)
    df = build_features(df)
    y = df["quality"].to_numpy()
    cv = KFold(n_splits=5, shuffle=True, random_state=RANDOM_STATE)
    configs = {
        "physical features only": FEATURES + ["is_white"],
        "+ domain ratio features": FEATURES + ["is_white", "total_acidity", "bound_so2", "free_so2_ratio", "alcohol_density"],
    }
    rows = []
    for name, cols in configs.items():
        model = RandomForestRegressor(
            n_estimators=300, min_samples_leaf=2, random_state=RANDOM_STATE, n_jobs=-1,
        )
        res = cross_validate(model, df[cols], y, cv=cv, scoring="neg_root_mean_squared_error", n_jobs=1)
        rows.append({"feature_set": name, "n_features": len(cols),
                     "rmse_mean": float(-res["test_score"].mean()), "rmse_std": float(res["test_score"].std())})
    abl = pd.DataFrame(rows)
    abl.round(4).to_csv(RES_DIR / "feature_ablation.csv", index=False, encoding="utf-8-sig")
    dump_json(abl.round(4).to_dict(orient="records"), "feature_ablation.json")
    print(abl.round(3).to_string(index=False))
    return abl


def interpretability(df, X_te, y_te, model):
    print("=" * 70)
    print("ANALYSIS LEVEL - interpretability")
    print("=" * 70)
    pi = permutation_importance(
        model, X_te, y_te, scoring="neg_root_mean_squared_error",
        n_repeats=10, random_state=RANDOM_STATE, n_jobs=-1,
    )
    imp = pd.DataFrame({
        "feature": X_te.columns,
        "importance_mean": pi.importances_mean,
        "importance_std": pi.importances_std,
    }).sort_values("importance_mean", ascending=False)
    imp.round(4).to_csv(RES_DIR / "permutation_importance.csv", index=False, encoding="utf-8-sig")
    print(imp.round(3).to_string(index=False))

    fig, ax = plt.subplots(figsize=(8, 5))
    top = imp.head(10).iloc[::-1]
    ax.barh(top["feature"], top["importance_mean"], xerr=top["importance_std"], color="#2e86c1", capsize=3)
    ax.set_xlabel("Increase in RMSE when feature is permuted")
    ax.set_title("Permutation importance (test set, combined model)")
    ax.grid(axis="x", alpha=0.3)
    savefig(fig, "fig11_permutation_importance.png")

    # per-type permutation importance
    rows = []
    for t in ["red", "white"]:
        d = df[df.wine_type == t]
        tr, te = train_test_split(d, test_size=0.2, random_state=RANDOM_STATE)
        cols = FEATURES
        m = RandomForestRegressor(
            n_estimators=300, min_samples_leaf=2, random_state=RANDOM_STATE, n_jobs=-1,
        )
        m.fit(tr[cols], tr["quality"])
        p = permutation_importance(m, te[cols], te["quality"], n_repeats=10, random_state=RANDOM_STATE,
                                   scoring="neg_root_mean_squared_error", n_jobs=-1)
        for f, v in sorted(zip(cols, p.importances_mean), key=lambda z: -z[1])[:5]:
            rows.append({"type": t, "feature": f, "importance_mean": float(v)})
    per_type = pd.DataFrame(rows)
    per_type.round(4).to_csv(RES_DIR / "permutation_importance_by_type.csv", index=False, encoding="utf-8-sig")
    print(per_type.round(3).to_string(index=False))

    # PDP
    fig, axes = plt.subplots(1, 2, figsize=(10, 4))
    PartialDependenceDisplay.from_estimator(
        model, X_te, ["alcohol", "volatile acidity"], grid_resolution=50, ax=axes,
    )
    fig.suptitle("Partial dependence (combined model)", y=1.01)
    savefig(fig, "fig12_partial_dependence.png")
    return imp


def robustness(df):
    print("=" * 70)
    print("VALIDATION LEVEL - seed robustness & deduplication")
    print("=" * 70)
    X = df[FEATURES + ["is_white"]].copy()
    y = df["quality"].to_numpy()
    rows = []
    for seed in [0, 1, 2]:
        cv = KFold(n_splits=5, shuffle=True, random_state=seed)
        for name, model in {
            "Ridge": make_pipeline(StandardScaler(), Ridge(alpha=1.0)),
            "RandomForest": RandomForestRegressor(
                n_estimators=300, min_samples_leaf=2, random_state=seed, n_jobs=-1,
            ),
            "HistGradientBoosting": HistGradientBoostingRegressor(
                max_iter=300, learning_rate=0.05, max_leaf_nodes=31,
                l2_regularization=1.0, random_state=seed,
            ),
        }.items():
            res = cross_validate(model, X, y, cv=cv, scoring="neg_root_mean_squared_error", n_jobs=1)
            rows.append({"seed": seed, "model": name, "rmse_mean": float(-res["test_score"].mean()),
                         "rmse_std": float(res["test_score"].std())})
    seed_df = pd.DataFrame(rows)
    seed_df.round(4).to_csv(RES_DIR / "seed_robustness.csv", index=False, encoding="utf-8-sig")
    dump_json(seed_df.groupby("model")["rmse_mean"].agg(["mean", "std"]).round(4).to_dict(), "seed_robustness.json")
    print(seed_df.round(3).to_string(index=False))

    # deduplicated dataset
    dedup = df.drop_duplicates(subset=FEATURES + ["wine_type"]).reset_index(drop=True)
    cv = KFold(n_splits=5, shuffle=True, random_state=RANDOM_STATE)
    m = RandomForestRegressor(
        n_estimators=300, min_samples_leaf=2, random_state=RANDOM_STATE, n_jobs=-1,
    )
    res = cross_validate(m, dedup[FEATURES + ["is_white"]], dedup["quality"], cv=cv,
                         scoring="neg_root_mean_squared_error", n_jobs=1)
    dedup_res = {
        "n_rows_after_dedup": int(len(dedup)),
        "removed_rows": int(len(df) - len(dedup)),
        "rmse_mean": float(-res["test_score"].mean()),
        "rmse_std": float(res["test_score"].std()),
    }
    dump_json(dedup_res, "dedup_robustness.json")
    print(dedup_res)
    return seed_df, dedup_res


def write_summary(audit, test_reg, bin_metrics, transfer, leak_df, imp, abl, seed_df, dedup_res):
    lines = [
        "# Run summary",
        "",
        f"- samples: {audit['rows']} (red {audit['red_rows']}, white {audit['white_rows']})",
        f"- exact duplicate feature rows: {audit['duplicates_total']}",
        f"- random-split test RMSE ({test_reg['model']}): {test_reg['rmse']:.4f}",
        f"- binary good-wine ROC-AUC: {bin_metrics['roc_auc']:.4f}, PR-AUC: {bin_metrics['pr_auc']:.4f}",
        f"- cross-type red->white RMSE: {transfer.loc[(transfer.train=='red') & (transfer.test=='white'), 'rmse'].iloc[0]:.4f}",
        f"- cross-type white->red RMSE: {transfer.loc[(transfer.train=='white') & (transfer.test=='red'), 'rmse'].iloc[0]:.4f}",
        f"- random vs group split RMSE: {leak_df.groupby('scheme')['rmse'].mean().round(4).to_dict()}",
        f"- top feature: {imp.iloc[0]['feature']} ({imp.iloc[0]['importance_mean']:.4f})",
        f"- ablation: {abl.to_dict(orient='records')}",
        f"- dedup: {dedup_res}",
        f"- seed robustness: {seed_df.groupby('model')['rmse_mean'].mean().round(4).to_dict()}",
    ]
    (RES_DIR / "run_summary.md").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print("[saved] results/run_summary.md")


def main():
    t0 = time.time()
    print(f"Python {platform.python_version()} | sklearn {sklearn.__version__}")
    red, white, df = load_data()
    audit = data_audit(red, white, df)
    base_X, y, idx_tr, idx_te, fitted, (X_tr, X_te, y_tr, y_te), best_model = regression_experiments(df)
    bin_metrics = classification_experiments(df)
    transfer = cross_type_transfer(df)
    leak_df = leakage_audit(df)
    abl = feature_ablation(df)
    imp = interpretability(df, X_te, y_te, best_model)
    seed_df, dedup_res = robustness(df)
    test_reg = json.loads((RES_DIR / "test_regression_metrics.json").read_text(encoding="utf-8"))
    write_summary(audit, test_reg, bin_metrics, transfer, leak_df, imp, abl, seed_df, dedup_res)
    print(f"done in {time.time() - t0:.1f}s")


if __name__ == "__main__":
    main()

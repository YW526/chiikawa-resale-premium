"""매물 원본으로 프리미엄율을 계산하고 탐색 표와 그림 네 장을 저장한다.

실행:
    python analysis.py
"""

from pathlib import Path

import matplotlib.pyplot as plt
import pandas as pd

ROOT = Path(__file__).resolve().parent
DATA = ROOT / "data" / "listings.csv"
CLEAN = ROOT / "data" / "listings_clean.csv"
FIG = ROOT / "figures"
OUT = ROOT / "outputs"

plt.rcParams["font.family"] = "AppleGothic"
plt.rcParams["axes.unicode_minus"] = False

CATEGORY_COLORS = {
    "키링": "#E07A5F",
    "인형": "#F2CC8F",
    "특전": "#81B29A",
    "팝콘통": "#3D5A80",
}
KEYWORD_COLORS = {
    "치이카와 9090": "#E07A5F",
    "한정선 랏코": "#E9C46A",
    "콩쿠리 마스코트": "#C17C4A",
    "트리 우사기 마스코트": "#2A9D8F",
    "라이터 우사기 마스코트": "#E76F51",
    "호박 우사기": "#F4A261",
    "우사기 데카츠요": "#6D597A",
    "움직이는 트리 우사기": "#457B9D",
    "ANA 우사기 마스코트": "#5C7AEA",
    "치이카와 한복": "#81B29A",
    "치이카와 풀백카": "#9B8EC4",
    "치이카와 팝콘통": "#3D5A80",
}
LIMITED_COLORS = ["#8ECAE6", "#E07A5F"]
HIST_COLORS = [
    (1, "#8ECAE6", "정가 미만"),
    (2, "#81B29A", "정가의 1–2배"),
    (5, "#E9C46A", "정가의 2–5배"),
    (float("inf"), "#E07A5F", "정가의 5배 이상"),
]


def style_axes(ax) -> None:
    ax.set_axisbelow(True)
    ax.yaxis.grid(True, color="#E6E8EB", linewidth=0.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#D0D5DD")
    ax.spines["bottom"].set_color("#D0D5DD")
    ax.tick_params(colors="#243042")


def paint_boxes(result, colors: list[str]) -> None:
    for box, color in zip(result["boxes"], colors):
        box.set_facecolor(color)
        box.set_edgecolor("#243042")
        box.set_linewidth(1)
        box.set_alpha(0.92)
    for median in result["medians"]:
        median.set_color("#243042")
        median.set_linewidth(1.8)
    for key in ("whiskers", "caps"):
        for line in result[key]:
            line.set_color("#243042")
            line.set_linewidth(1)
    for flier in result["fliers"]:
        flier.set(marker="o", markerfacecolor="#6B7280", markeredgecolor="white", alpha=0.9, markersize=5)


def premium_table(frame: pd.DataFrame, column: str) -> pd.DataFrame:
    grouped = frame.groupby(column, dropna=False)["프리미엄율"]
    table = grouped.agg(
        건수="size",
        평균="mean",
        중앙값="median",
        최솟값="min",
        최댓값="max",
    ).reset_index()
    table = table.rename(columns={column: "집단"})
    table.insert(0, "구분", column)
    for name in ("평균", "중앙값", "최솟값", "최댓값"):
        table[name] = table[name].round(3)
    return table.sort_values("평균", ascending=False)


def main() -> None:
    FIG.mkdir(exist_ok=True)
    OUT.mkdir(exist_ok=True)

    raw = pd.read_csv(DATA, encoding="utf-8-sig")
    raw["가격"] = pd.to_numeric(raw["가격"], errors="coerce")
    raw["정가"] = pd.to_numeric(raw["정가"], errors="coerce")
    df = raw.dropna(subset=["가격", "정가", "캐릭터", "품목"]).copy()
    df = df[df["정가"] > 0]
    df["프리미엄율"] = df["가격"] / df["정가"]

    low = df[df["프리미엄율"] < 0.2]
    df = df[df["프리미엄율"] >= 0.2].copy()
    high = df[df["프리미엄율"] > 30]
    print(f"분석 행 {len(df)}건. 프리미엄율 0.2 미만 제외 {len(low)}건. 30 초과 {len(high)}건.")

    df.to_csv(CLEAN, index=False, encoding="utf-8-sig")

    overall = pd.DataFrame(
        [
            {
                "구분": "전체",
                "집단": "전체",
                "건수": len(df),
                "평균": round(df["프리미엄율"].mean(), 3),
                "중앙값": round(df["프리미엄율"].median(), 3),
                "최솟값": round(df["프리미엄율"].min(), 3),
                "최댓값": round(df["프리미엄율"].max(), 3),
            }
        ]
    )
    by_category = premium_table(df, "품목")
    by_character = premium_table(df, "캐릭터")
    by_keyword = premium_table(df, "검색키워드")
    summary = pd.concat([overall, by_keyword, by_category, by_character], ignore_index=True)
    summary_path = OUT / "premium_summary.csv"
    summary.to_csv(summary_path, index=False, encoding="utf-8-sig")
    print(summary.to_string(index=False))

    category_order = by_category.sort_values("중앙값", ascending=False)["집단"].tolist()
    keyword_order = by_keyword.sort_values("중앙값", ascending=True)["집단"].tolist()
    keyword_counts = by_keyword.set_index("집단")["건수"]

    fig, ax = plt.subplots(figsize=(7, 4.5))
    data = [df.loc[df["품목"] == name, "프리미엄율"] for name in category_order]
    painted = ax.boxplot(
        data,
        tick_labels=category_order,
        patch_artist=True,
        showfliers=True,
    )
    paint_boxes(painted, [CATEGORY_COLORS.get(name, "#8ECAE6") for name in category_order])
    ax.set_title("품목별 프리미엄율")
    ax.set_xlabel("품목")
    ax.set_ylabel("프리미엄율 (가격 / 정가)")
    style_axes(ax)
    fig.tight_layout()
    fig.savefig(FIG / "01_category_box.png", dpi=150)
    plt.close(fig)

    fig, ax = plt.subplots(figsize=(10, 8))
    keyword_data = [df.loc[df["검색키워드"] == name, "프리미엄율"] for name in keyword_order]
    keyword_labels = [f"{name} ({int(keyword_counts[name])}건)" for name in keyword_order]
    painted = ax.boxplot(
        keyword_data,
        tick_labels=keyword_labels,
        patch_artist=True,
        showfliers=True,
        orientation="horizontal",
    )
    paint_boxes(painted, [KEYWORD_COLORS.get(name, "#8ECAE6") for name in keyword_order])
    ax.set_title("검색키워드별 프리미엄율")
    ax.set_xlabel("프리미엄율 (가격 / 정가)")
    ax.set_ylabel("검색키워드")
    style_axes(ax)
    ax.xaxis.grid(True, color="#E6E8EB", linewidth=0.8)
    ax.yaxis.grid(False)
    fig.tight_layout()
    fig.savefig(FIG / "02_keyword_box.png", dpi=150)
    plt.close(fig)

    fig, ax = plt.subplots(figsize=(10, 7.2))
    keyword_medians = by_keyword.set_index("집단")["중앙값"]
    medians = [float(keyword_medians[name]) for name in keyword_order]
    labels = [f"{name} ({int(keyword_counts[name])}건)" for name in keyword_order]
    bars = ax.barh(
        labels,
        medians,
        color=[KEYWORD_COLORS.get(name, "#8ECAE6") for name in keyword_order],
        edgecolor="#243042",
        height=0.72,
    )
    for bar, value in zip(bars, medians):
        ax.text(
            value + 0.08,
            bar.get_y() + bar.get_height() / 2,
            f"{value:.3f}",
            va="center",
            ha="left",
            color="#243042",
            fontsize=9,
        )
    ax.axvline(1, color="#243042", linestyle="--", linewidth=1.1, label="정가와 같음 (1)")
    ax.set_xlim(0, max(medians) + 1.6)
    ax.set_title("검색키워드별 프리미엄율 중앙값")
    ax.set_xlabel("프리미엄율 중앙값 (가격 / 정가)")
    ax.legend(frameon=False, loc="lower right")
    style_axes(ax)
    ax.xaxis.grid(True, color="#E6E8EB", linewidth=0.8)
    ax.yaxis.grid(False)
    fig.tight_layout()
    fig.savefig(FIG / "08_keyword_median.png", dpi=150)
    plt.close(fig)

    fig, ax = plt.subplots(figsize=(7, 4.5))
    limited_order = [("0", "한정 아님"), ("1", "한정")]
    limited_data = []
    limited_labels = []
    for code, label in limited_order:
        part = df.loc[df["한정여부"].astype(str) == code, "프리미엄율"]
        if len(part):
            limited_data.append(part)
            limited_labels.append(f"{label} ({len(part)}건)")
    painted = ax.boxplot(
        limited_data,
        tick_labels=limited_labels,
        patch_artist=True,
        showfliers=True,
    )
    paint_boxes(painted, LIMITED_COLORS[: len(limited_data)])
    ax.set_title("한정 여부에 따른 프리미엄율")
    ax.set_xlabel("한정여부")
    ax.set_ylabel("프리미엄율 (가격 / 정가)")
    style_axes(ax)
    fig.tight_layout()
    fig.savefig(FIG / "03_limited_box.png", dpi=150)
    plt.close(fig)

    fig, ax = plt.subplots(figsize=(7, 4.5))
    _, bins, patches = ax.hist(
        df["프리미엄율"],
        bins=15,
        edgecolor="white",
        linewidth=0.6,
    )
    for patch, left, right in zip(patches, bins[:-1], bins[1:]):
        mid = (left + right) / 2
        color = next(item[1] for item in HIST_COLORS if mid < item[0])
        patch.set_facecolor(color)
    ax.axvline(1, color="#243042", linestyle="--", linewidth=1.1, label="정가와 같음 (1)")
    handles = [
        plt.Rectangle((0, 0), 1, 1, color=color, label=label)
        for _, color, label in HIST_COLORS
    ]
    handles.append(plt.Line2D([0], [0], color="#243042", linestyle="--", label="정가와 같음 (1)"))
    ax.legend(handles=handles, frameon=False, fontsize=8)
    ax.set_title("프리미엄율 분포")
    ax.set_xlabel("프리미엄율 (가격 / 정가)")
    ax.set_ylabel("매물 수")
    style_axes(ax)
    fig.tight_layout()
    fig.savefig(FIG / "04_premium_hist.png", dpi=150)
    plt.close(fig)

    print(f"표 저장: {summary_path}")
    print(f"그림 저장: {FIG}")
    fit_models(df)


def fit_models(df: pd.DataFrame) -> None:
    from sklearn.compose import ColumnTransformer
    from sklearn.ensemble import RandomForestClassifier, RandomForestRegressor
    from sklearn.linear_model import LinearRegression, LogisticRegression
    from sklearn.metrics import (
        accuracy_score,
        mean_squared_error,
        precision_score,
        recall_score,
    )
    from sklearn.model_selection import train_test_split
    from sklearn.pipeline import Pipeline
    from sklearn.preprocessing import OneHotEncoder
    from xgboost import XGBClassifier, XGBRegressor

    features = ["캐릭터", "품목", "한정여부", "콜라보여부", "구성"]
    cat = ["캐릭터", "품목", "구성"]
    num = ["한정여부", "콜라보여부"]
    model_df = df.copy()
    for column in num:
        model_df[column] = pd.to_numeric(model_df[column], errors="coerce").fillna(0)
    X = model_df[features]
    y = model_df["프리미엄율"]
    X_train, X_test, y_train, y_test, idx_train, idx_test = train_test_split(
        X, y, model_df.index, test_size=0.2, random_state=42
    )
    pre = ColumnTransformer(
        [
            ("cat", OneHotEncoder(handle_unknown="ignore"), cat),
            ("num", "passthrough", num),
        ]
    )
    regressors = {
        "Linear Regression": LinearRegression(),
        "Random Forest": RandomForestRegressor(n_estimators=300, random_state=42),
        "XGBoost": XGBRegressor(
            n_estimators=300, max_depth=3, learning_rate=0.05, random_state=42
        ),
    }
    fitted = {}
    metric_rows = []
    for name, model in regressors.items():
        pipe = Pipeline([("pre", pre), ("model", model)])
        pipe.fit(X_train, y_train)
        pred_test = pipe.predict(X_test)
        pred_train = pipe.predict(X_train)
        test_rmse = mean_squared_error(y_test, pred_test) ** 0.5
        train_rmse = mean_squared_error(y_train, pred_train) ** 0.5
        fitted[name] = (pipe, pred_test)
        metric_rows.append(
            {
                "task": "regression",
                "model": name,
                "RMSE": round(test_rmse, 3),
                "train_RMSE": round(train_rmse, 3),
            }
        )
    metrics = pd.DataFrame(metric_rows).sort_values("RMSE")
    tree_metrics = metrics[metrics["model"] != "Linear Regression"]
    best_name = tree_metrics.sort_values("RMSE").iloc[0]["model"]
    best_pipe, best_pred = fitted[best_name]

    encoder = best_pipe.named_steps["pre"]
    names = list(encoder.get_feature_names_out())
    importances = best_pipe.named_steps["model"].feature_importances_
    importance = (
        pd.DataFrame({"변수": names, "중요도": importances})
        .sort_values("중요도", ascending=False)
        .reset_index(drop=True)
    )
    importance["중요도"] = importance["중요도"].round(3)
    importance.to_csv(OUT / "feature_importance.csv", index=False, encoding="utf-8-sig")

    linear = fitted["Linear Regression"][0]
    linear_names = list(linear.named_steps["pre"].get_feature_names_out())
    coefficients = pd.DataFrame(
        {
            "변수": linear_names,
            "계수": linear.named_steps["model"].coef_,
        }
    )
    coefficients["계수"] = coefficients["계수"].round(3)
    coefficients.to_csv(OUT / "linear_coefficients.csv", index=False, encoding="utf-8-sig")

    y_cls = (model_df["프리미엄율"] >= 1.5).astype(int)
    Xc_train, Xc_test, yc_train, yc_test = train_test_split(
        X, y_cls, test_size=0.2, random_state=42
    )
    classifiers = {
        "Logistic Regression": LogisticRegression(max_iter=1000),
        "Random Forest": RandomForestClassifier(n_estimators=300, random_state=42),
        "XGBoost": XGBClassifier(
            n_estimators=300,
            max_depth=3,
            learning_rate=0.05,
            random_state=42,
            eval_metric="logloss",
        ),
    }
    class_rows = []
    for name, model in classifiers.items():
        pipe = Pipeline([("pre", pre), ("model", model)])
        pipe.fit(Xc_train, yc_train)
        pred = pipe.predict(Xc_test)
        class_rows.append(
            {
                "task": "classification",
                "model": name,
                "Accuracy": round(accuracy_score(yc_test, pred), 3),
                "Precision": round(precision_score(yc_test, pred, zero_division=0), 3),
                "Recall": round(recall_score(yc_test, pred, zero_division=0), 3),
            }
        )
    class_metrics = pd.DataFrame(class_rows)
    all_metrics = pd.concat([metrics, class_metrics], ignore_index=True)
    all_metrics.to_csv(OUT / "metrics.csv", index=False, encoding="utf-8-sig")

    order = ["Linear Regression", "Random Forest", "XGBoost"]
    plot_metrics = metrics.set_index("model").loc[order]
    fig, ax = plt.subplots(figsize=(7, 4.5))
    colors = ["#3D5A80", "#E9C46A", "#E07A5F"]
    ax.bar(order, plot_metrics["RMSE"], color=colors, edgecolor="white", width=0.72)
    ax.set_title("모델별 검증 RMSE")
    ax.set_xlabel("모델")
    ax.set_ylabel("검증 RMSE")
    style_axes(ax)
    fig.tight_layout()
    fig.savefig(FIG / "05_model_rmse.png", dpi=150)
    plt.close(fig)

    top = importance.head(8).iloc[::-1]
    labels = top["변수"].str.replace("cat__", "", regex=False).str.replace("num__", "", regex=False)
    fig, ax = plt.subplots(figsize=(8, 5))
    ax.barh(labels, top["중요도"], color="#E07A5F", edgecolor="white")
    ax.set_title(f"변수 중요도 ({best_name})")
    ax.set_xlabel("중요도")
    ax.set_ylabel("변수")
    style_axes(ax)
    fig.tight_layout()
    fig.savefig(FIG / "06_feature_importance.png", dpi=150)
    plt.close(fig)

    fig, ax = plt.subplots(figsize=(6.2, 6))
    ax.scatter(y_test, best_pred, color="#3D5A80", alpha=0.85, edgecolor="white")
    limit = max(float(y_test.max()), float(best_pred.max()), 1)
    ax.plot([0, limit], [0, limit], color="#E07A5F", linestyle="--", label="실제 = 예측")
    ax.set_title(f"실제 프리미엄율과 예측값 ({best_name})")
    ax.set_xlabel("실제 프리미엄율")
    ax.set_ylabel("예측 프리미엄율")
    ax.legend(frameon=False)
    style_axes(ax)
    fig.tight_layout()
    fig.savefig(FIG / "07_pred_vs_actual.png", dpi=150)
    plt.close(fig)

    residual = (best_pred - y_test.to_numpy())
    worst_pos = abs(residual).argmax()
    worst_index = idx_test[worst_pos]
    worst = model_df.loc[worst_index]
    print(metrics.to_string(index=False))
    print(class_metrics.to_string(index=False))
    print(importance.head(5).to_string(index=False))
    print(
        "worst",
        worst["상품명"],
        "actual",
        round(float(y_test.iloc[worst_pos]), 3),
        "pred",
        round(float(best_pred[worst_pos]), 3),
        "keyword",
        worst["검색키워드"],
    )
    print("best_tree", best_name)


if __name__ == "__main__":
    main()

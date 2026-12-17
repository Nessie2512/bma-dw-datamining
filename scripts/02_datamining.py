#!/usr/bin/env python3
"""Cluster anonymized student payment profiles with deterministic K-Means."""

from __future__ import annotations

import argparse
import json
from pathlib import Path

import pandas as pd
from sklearn.compose import ColumnTransformer
from sklearn.cluster import KMeans
from sklearn.preprocessing import OneHotEncoder, StandardScaler


ROOT = Path(__file__).resolve().parents[1]
DEFAULT_INPUT = ROOT / "data" / "processed"
DEFAULT_OUTPUT = DEFAULT_INPUT
NUMERIC_FEATURES = [
    "total_meses_pagos",
    "pagou_setembro",
    "pagou_trimestre_1",
    "tem_telefone",
]
CATEGORICAL_FEATURES = ["nivel_ensino", "nacionalidade", "genero"]
ID_COLUMNS = ["aluno_sk", "turma_sk", "student_code"]


def build_student_features(processed_dir: Path) -> pd.DataFrame:
    students = pd.read_csv(processed_dir / "Dim_Aluno.csv")
    classes = pd.read_csv(processed_dir / "Dim_Turma.csv")
    facts = pd.read_csv(processed_dir / "Fato_Pagamento_Mensal.csv")
    months = pd.read_csv(processed_dir / "Dim_Mes.csv")

    required_months = {"Sept.", "Oct.", "Nov."}
    actual_months = set(months["mes_nome"])
    if not required_months.issubset(actual_months):
        raise ValueError("Dim_Mes.csv is missing one or more first-term months.")
    if facts.duplicated(["aluno_sk", "mes_sk"]).any():
        raise ValueError("Fact table contains duplicate student/month records.")

    paid_by_student = facts.pivot(
        index="aluno_sk", columns="mes_sk", values="flag_paid"
    ).fillna(0)
    paid_by_student.columns = [
        months.set_index("mes_sk").loc[column, "mes_nome"]
        for column in paid_by_student.columns
    ]
    for month in months["mes_nome"]:
        if month not in paid_by_student:
            paid_by_student[month] = 0

    features = students.merge(
        facts[["aluno_sk", "turma_sk"]].drop_duplicates(),
        on="aluno_sk",
        validate="one_to_one",
    )
    features = features.merge(
        classes[["turma_sk", "nivel_ensino"]],
        on="turma_sk",
        validate="many_to_one",
    )
    paid_by_student = paid_by_student.reindex(features["aluno_sk"]).reset_index(drop=True)
    features = features.reset_index(drop=True)

    features["total_meses_pagos"] = paid_by_student[months["mes_nome"].tolist()].sum(axis=1).astype(int)
    features["pagou_setembro"] = paid_by_student["Sept."].astype(int)
    features["pagou_trimestre_1"] = (
        paid_by_student[["Sept.", "Oct.", "Nov."]].max(axis=1).astype(int)
    )
    features = features[
        ID_COLUMNS
        + [
            "nivel_ensino",
            "genero",
            "nacionalidade",
            "tem_telefone",
            *NUMERIC_FEATURES[:3],
        ]
    ]
    return features


def mine_profiles(features: pd.DataFrame, output_dir: Path, n_clusters: int = 4) -> dict:
    if features.empty:
        raise ValueError("No student profiles were available for clustering.")
    if n_clusters < 2:
        raise ValueError("n_clusters must be at least 2.")
    if len(features) < n_clusters:
        raise ValueError(
            f"Need at least {n_clusters} student profiles, found {len(features)}."
        )

    transformer = ColumnTransformer(
        [
            ("numeric", StandardScaler(), NUMERIC_FEATURES),
            (
                "categorical",
                OneHotEncoder(handle_unknown="ignore"),
                CATEGORICAL_FEATURES,
            ),
        ]
    )
    encoded = transformer.fit_transform(features)
    model = KMeans(n_clusters=n_clusters, random_state=42, n_init=20)
    labels = model.fit_predict(encoded)

    output_dir.mkdir(parents=True, exist_ok=True)
    clustered = features[["aluno_sk", "turma_sk"] + NUMERIC_FEATURES + CATEGORICAL_FEATURES].copy()
    clustered["cluster"] = labels
    clustered.to_csv(output_dir / "alunos_clusters.csv", index=False)
    students = pd.read_csv(output_dir / "Dim_Aluno.csv")
    students.merge(
        clustered[
            ["aluno_sk", "cluster", "nivel_ensino", *NUMERIC_FEATURES]
        ],
        on="aluno_sk",
        validate="one_to_one",
    ).to_csv(output_dir / "Dim_Aluno_Minerado.csv", index=False)

    summary = (
        clustered.groupby("cluster", as_index=False)
        .agg(
            quantidade_alunos=("aluno_sk", "count"),
            media_meses_pagos=("total_meses_pagos", "mean"),
            taxa_pago_setembro=("pagou_setembro", "mean"),
            taxa_pago_trimestre_1=("pagou_trimestre_1", "mean"),
            proporcao_com_telefone=("tem_telefone", "mean"),
        )
        .round(3)
    )
    summary.to_csv(output_dir / "resumo_clusters.csv", index=False)

    metadata = {
        "algorithm": "KMeans",
        "n_clusters": n_clusters,
        "random_state": 42,
        "n_init": 20,
        "records_clustered": len(clustered),
        "numeric_features": NUMERIC_FEATURES,
        "categorical_features": CATEGORICAL_FEATURES,
        "interpretation": (
            "Exploratory groups only; a blank monthly cell does not establish "
            "delinquency."
        ),
    }
    (output_dir / "modelo_clusters.json").write_text(
        json.dumps(metadata, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    return metadata


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input-dir", type=Path, default=DEFAULT_INPUT)
    parser.add_argument("--output-dir", type=Path, default=DEFAULT_OUTPUT)
    parser.add_argument("--clusters", type=int, default=4)
    args = parser.parse_args()

    features = build_student_features(args.input_dir)
    metadata = mine_profiles(features, args.output_dir, args.clusters)
    print(
        f"Clustered {metadata['records_clustered']} student profiles into "
        f"{metadata['n_clusters']} groups using K-Means (random_state=42)."
    )


if __name__ == "__main__":
    main()

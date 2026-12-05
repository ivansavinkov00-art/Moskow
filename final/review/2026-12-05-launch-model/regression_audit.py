"""Reproduce the Wordstat OLS diagnostics from the original Excel workbook."""
import argparse
import re
from collections import Counter

import numpy as np
from openpyxl import load_workbook
from scipy.stats import f as f_distribution


def load_source(path):
    workbook = load_workbook(path, read_only=True, data_only=True)
    source = list(workbook["Регрессионная модель"].values)
    dated_rows = [
        row for row in source[53:]
        if len(row) >= 19 and isinstance(row[1], int)
        and isinstance(row[3], str) and re.fullmatch(r"20\d\d-\d\d", row[3])
    ]
    history = [row for row in dated_rows if isinstance(row[18], (int, float))]
    assert len(history) == 972
    counts = Counter(row[1] for row in history)
    assert len(counts) == 81 and set(counts.values()) == {12}
    assert len({(row[1], row[3]) for row in history}) == len(history)
    brand = {
        row[1]: (row[2], np.asarray(row[5:29], dtype=float))
        for row in workbook["Динамика"].values
        if len(row) >= 29 and row[3] == "Q21" and row[1] in counts
    }
    assert len(brand) == 81 and all(np.isfinite(values).all() for _, values in brand.values())
    workbook.close()
    return source, history, brand


def fit(rows, source_coefficients):
    y = np.log1p([row[18] for row in rows])
    x = np.column_stack((np.ones(len(rows)), [row[5:13] for row in rows]))
    coefficients, _, rank, _ = np.linalg.lstsq(x, y, rcond=None)
    n, k = x.shape
    assert rank == k and np.allclose(coefficients, source_coefficients)
    residual = y - x @ coefficients
    error_ss = residual @ residual
    centered_y = y - y.mean()
    total_ss = centered_y @ centered_y
    r_squared = 1 - error_ss / total_ss
    residual_df = n - k

    auxiliary = x[:, :2]
    auxiliary_beta = np.linalg.lstsq(auxiliary, y, rcond=None)[0]
    auxiliary_ss = np.sum((y - auxiliary @ auxiliary_beta) ** 2)
    groups = np.array([row[1] for row in rows])
    scores = np.vstack([x[groups == g].T @ residual[groups == g] for g in np.unique(groups)])
    g = len(scores)
    bread = np.linalg.inv(x.T @ x)
    covariance = (g / (g - 1)) * ((n - 1) / residual_df) * bread @ (scores.T @ scores) @ bread

    result = {
        "n": n, "r_squared": r_squared,
        "adjusted_r_squared": 1 - (1 - r_squared) * (n - 1) / residual_df,
        "total_ss": total_ss, "error_ss": error_ss,
    }
    for name, numerator_df, denom_df, statistic in (
        ("overall", k - 1, residual_df, ((total_ss - error_ss) / (k - 1)) / (error_ss / residual_df)),
        ("partial", k - 2, residual_df, ((auxiliary_ss - error_ss) / (k - 2)) / (error_ss / residual_df)),
        ("cluster_overall", k - 1, g - 1, coefficients[1:] @ np.linalg.solve(covariance[1:, 1:], coefficients[1:]) / (k - 1)),
        ("cluster_partial", k - 2, g - 1, coefficients[2:] @ np.linalg.solve(covariance[2:, 2:], coefficients[2:]) / (k - 2)),
    ):
        result[name] = (statistic, numerator_df, denom_df, f_distribution.sf(statistic, numerator_df, denom_df))
    return result


def compare_brand_baselines(brand):
    history = np.vstack([values for _, values in brand.values()])
    actual = history[:, 20:24]
    seasonal = history[:, 8:12]
    year_ratio = (history[:, 12:20].sum(axis=1) + 1) / (history[:, :8].sum(axis=1) + 1)
    return {
        "seasonal": np.abs(actual - seasonal).sum() / actual.sum(),
        "seasonal_times_growth": np.abs(actual - seasonal * year_ratio[:, None]).sum() / actual.sum(),
    }


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", help="Path to EkoNiva_Regional_Priorities_2026.xlsx")
    source, history, brand = load_source(parser.parse_args().source)
    for title, rows, coefficient_row in (
        ("2025-10 / 2026-09", history, 7),
        ("2025-10 / 2026-05", [row for row in history if row[3] < "2026-06"], 6),
    ):
        print(title, fit(rows, source[coefficient_row][2:11]))
    print("Q21 holdout (2026-06 / 2026-09)", compare_brand_baselines(brand))

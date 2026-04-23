"""
Persistent data store using a local Parquet file (or CSV fallback).
Handles deduplication: same (date, marketplace, format, sku, campaign_id) is overwritten.
"""
import os
import pandas as pd
from pathlib import Path

STORE_PATH = Path("data/store.parquet")
STORE_PATH_CSV = Path("data/store.csv")
KEY_COLS = ["date", "marketplace", "format", "sku", "campaign_id"]


def _ensure_dir():
    STORE_PATH.parent.mkdir(parents=True, exist_ok=True)


def load() -> pd.DataFrame:
    _ensure_dir()
    if STORE_PATH.exists():
        try:
            return pd.read_parquet(STORE_PATH)
        except Exception:
            pass
    if STORE_PATH_CSV.exists():
        try:
            df = pd.read_csv(STORE_PATH_CSV, parse_dates=["date"])
            return df
        except Exception:
            pass
    return pd.DataFrame()


def save(df: pd.DataFrame):
    _ensure_dir()
    try:
        df.to_parquet(STORE_PATH, index=False)
    except Exception:
        df.to_csv(STORE_PATH_CSV, index=False)


def upsert(new_rows: list[dict]) -> tuple[int, int]:
    """Merge new_rows into store. Returns (added, updated)."""
    if not new_rows:
        return 0, 0

    new_df = pd.DataFrame(new_rows)
    # Ensure date column
    if "date" in new_df.columns:
        new_df["date"] = pd.to_datetime(new_df["date"])

    existing = load()
    if existing.empty:
        save(new_df)
        return len(new_df), 0

    if "date" in existing.columns:
        existing["date"] = pd.to_datetime(existing["date"])

    # Build composite key
    def key(df):
        cols = [c for c in KEY_COLS if c in df.columns]
        return df[cols].astype(str).apply(lambda r: "|".join(r), axis=1)

    existing_keys = set(key(existing))
    new_keys = key(new_df)
    is_update = new_keys.isin(existing_keys)
    added = int((~is_update).sum())
    updated = int(is_update.sum())

    # Drop old versions of updated rows
    if updated:
        existing = existing[~key(existing).isin(new_keys[is_update])]

    combined = pd.concat([existing, new_df], ignore_index=True)
    save(combined)
    return added, updated


def clear():
    if STORE_PATH.exists():
        STORE_PATH.unlink()
    if STORE_PATH_CSV.exists():
        STORE_PATH_CSV.unlink()

from __future__ import annotations

import json
import math
import os
import re
from collections import Counter, defaultdict
from typing import Dict, Iterable, List, Tuple

import pandas as pd

# Lightweight tokenizer and tag indexer for per-Module keyword/bigram hints.

_WORD_RE = re.compile(r"[a-z]{2,}", re.IGNORECASE)

# Small English stopword list; extend as needed for your domain.
STOPWORDS = {
    "the", "a", "an", "and", "or", "but",
    "to", "of", "in", "on", "at", "by", "for", "from", "as", "with",
    "is", "are", "was", "were", "be", "been", "being",
    "this", "that", "these", "those",
    "it", "its", "they", "them", "their",
    "we", "us", "our", "you", "your", "i", "me", "my",
    "not", "no", "yes",
    "can", "could", "may", "might", "should", "would", "will",
    "if", "then", "else", "when", "while", "where",
    "do", "did", "done", "does",
    "have", "has", "had",
    "there", "here", "also", "etc",
    "error", "issue", "problem", "failed", "failing", "failure", 
}

def _tokens(text: str) -> List[str]:
    if not text:
        return []
    toks = [t.lower() for t in _WORD_RE.findall(text)]
    toks = [t for t in toks if t not in STOPWORDS]
    return toks

def _bigrams(tokens: List[str]) -> List[str]:
    return [f"{tokens[i]}_{tokens[i+1]}" for i in range(len(tokens)-1)] if len(tokens) >= 2 else []

def _text_to_terms(text: str) -> List[str]:
    toks = _tokens(text or "")
    return toks + _bigrams(toks)

def _series_to_terms(series: Iterable[str]) -> List[str]:
    out: List[str] = []
    for s in series:
        out.extend(_text_to_terms(str(s or "")))
    return out

def build_module_tag_index(
    details_df: pd.DataFrame,
    *,
    col_module: str,
    col_description: str,
    col_submodule: str | None = None,
    col_subject: str | None = None,
    per_module_limit: int = 30,
) -> Dict[str, List[Tuple[str, float]]]:
    """
    Build a per-Module tag index using simple TF * IDF across modules.
      - Terms: unigrams + bigrams from description + submodule (+ subject if provided)
      - Weight(term, module) = tf(term,module) * ln(1 + M / df(term))
    Returns: { module: [(term, weight), ...] } with up to per_module_limit tags sorted by weight desc.
    """
    # Collect per-module term frequencies and document-frequency across modules
    tf_per_module: Dict[str, Counter] = {}
    df_across_modules: Counter = Counter()

    modules = [str(x).strip() for x in details_df[col_module].dropna().astype(str).tolist()]
    unique_modules = sorted(set(m for m in modules if m))
    M = max(1, len(unique_modules))

    for module in unique_modules:
        # Select rows for this module
        sub = details_df[details_df[col_module].astype(str).str.strip() == module]
        # Gather text sources
        terms: List[str] = []
        if col_description in sub.columns:
            terms.extend(_series_to_terms(sub[col_description].astype(str)))
        if col_submodule and col_submodule in sub.columns:
            terms.extend(_series_to_terms(sub[col_submodule].astype(str)))
        if col_subject and col_subject in sub.columns:
            terms.extend(_series_to_terms(sub[col_subject].astype(str)))

        c = Counter(terms)
        tf_per_module[module] = c

        # DF increments once per module if the term appears in that module
        df_across_modules.update(set(c.keys()))

    # Compute weights
    out: Dict[str, List[Tuple[str, float]]] = {}
    for module, counter in tf_per_module.items():
        weighted: List[Tuple[str, float]] = []
        for term, tf in counter.items():
            df = max(1, df_across_modules.get(term, 1))
            idf = math.log(1.0 + (M / df))
            w = float(tf) * idf
            if "_" not in term and len(term) <= 3:
                w *= 0.5
            weighted.append((term, w))
        # Keep top-N by weight
        weighted.sort(key=lambda x: x[1], reverse=True)
        if per_module_limit > 0:
            weighted = weighted[:per_module_limit]
        out[module] = weighted
    return out

def save_tag_index(path: str, index: Dict[str, List[Tuple[str, float]]]) -> None:
    os.makedirs(os.path.dirname(path), exist_ok=True)
    to_save = {m: [{"term": t, "w": w} for (t, w) in lst] for m, lst in index.items()}
    with open(path, "w", encoding="utf-8") as f:
        json.dump(to_save, f, ensure_ascii=False, indent=2)

def load_tag_index(path: str) -> Dict[str, List[Tuple[str, float]]]:
    with open(path, "r", encoding="utf-8") as f:
        raw = json.load(f)
    out: Dict[str, List[Tuple[str, float]]] = {}
    for m, lst in raw.items():
        out[m] = [(d["term"], float(d.get("w", 0.0))) for d in lst]
    return out

def suggest_modules(
    description: str,
    tag_index: Dict[str, List[Tuple[str, float]]],
    *,
    top_k: int = 5,
    tags_per_module: int = 6,
) -> Dict:
    """
    Compute a HINTS JSON block containing:
      {
        "suggested_modules": ["M1", "M2", ...],
        "module_tag_clues": { "M1": ["tag1","tag2",...], ... }
      }
    Scoring: sum of weights for terms present in the description (unigrams + bigrams).
    """
    desc_terms = set(_text_to_terms(description or ""))

    scores: List[Tuple[str, float]] = []
    for module, tags in tag_index.items():
        s = 0.0
        for term, w in tags:
            if term in desc_terms:
                s += w
        scores.append((module, s))

    # Sort by score desc, then by module name for stability
    scores.sort(key=lambda x: (x[1], x[0]), reverse=True)
    candidates = [m for (m, _) in scores[:max(1, top_k)] if m in tag_index]

    module_tag_clues: Dict[str, List[str]] = {}
    for m in candidates:
        tags = tag_index.get(m, [])
        # Prefer tags that matched the description first
        matched = [t for (t, _) in tags if t in desc_terms]
        unmatched = [t for (t, _) in tags if t not in desc_terms]
        ordered = matched + unmatched
        module_tag_clues[m] = ordered[:max(1, tags_per_module)]

    return {
        "suggested_modules": candidates,
        "module_tag_clues": module_tag_clues,
    }

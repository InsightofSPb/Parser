#!/usr/bin/env python3
from __future__ import annotations

import argparse
import csv
import json
import math
import os
import re
import sys
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any, Dict, Iterator, List, Optional, Sequence, Tuple

import pandas as pd
from docx import Document
from docx.document import Document as _Document
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.table import Table
from docx.text.paragraph import Paragraph
from tqdm.auto import tqdm


# ============================================================
# Data model
# ============================================================

@dataclass
class CandidateRecord:
    article_id: int
    article_title: str
    original_en: str
    system: str
    variant_label: str
    is_corrected: bool
    summary_ru: str


# ============================================================
# DOCX parsing
# ============================================================

def iter_block_items(parent: _Document) -> Iterator[Paragraph | Table]:
    """Yield paragraphs and tables in document order."""
    body = parent.element.body
    for child in body.iterchildren():
        if isinstance(child, CT_P):
            yield Paragraph(child, parent)
        elif isinstance(child, CT_Tbl):
            yield Table(child, parent)


def clean_spaces(text: str) -> str:
    if not text:
        return ""
    text = text.replace("\u00a0", " ")
    text = text.replace("\u2009", " ")
    text = text.replace("\u202f", " ")
    text = text.replace("\xad", "")
    text = text.replace("-", "-").replace("–", "-").replace("—", "-")
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def is_url(text: str) -> bool:
    return bool(re.match(r"^https?://", text.strip(), re.I))


def is_table_caption(text: str) -> bool:
    return text.strip().lower().startswith("таблица")


def normalize_variant_label(raw: str) -> Tuple[str, bool, str]:
    label = clean_spaces(raw)
    lower = label.lower()
    is_corrected = "скорректирован" in lower or "corrected" in lower

    if "perplexity" in lower:
        system = "Perplexity"
    elif "яндекс" in lower or "yandex" in lower:
        system = "YandexGPT"
    else:
        system = "Unknown"

    return system, is_corrected, label


def extract_records_from_docx(docx_path: str | Path) -> List[CandidateRecord]:
    doc = Document(str(docx_path))
    records: List[CandidateRecord] = []
    current_title: Optional[str] = None
    article_id = 0

    for block in iter_block_items(doc):
        if isinstance(block, Paragraph):
            text = clean_spaces(block.text)
            if not text:
                continue
            if is_url(text) or is_table_caption(text):
                continue
            current_title = text
            continue

        table = block
        if current_title is None:
            current_title = f"article_{article_id + 1}"

        row_texts: List[Tuple[str, str]] = []
        for row in table.rows:
            if len(row.cells) < 2:
                continue
            left = clean_spaces(row.cells[0].text)
            right = clean_spaces(row.cells[1].text)
            row_texts.append((left, right))

        if not row_texts:
            continue

        source = None
        for left, right in row_texts:
            if "оригин" in left.lower():
                source = right
                break
        if not source:
            continue

        article_id += 1
        for left, right in row_texts:
            if "оригин" in left.lower():
                continue
            system, is_corrected, label = normalize_variant_label(left)
            records.append(
                CandidateRecord(
                    article_id=article_id,
                    article_title=current_title,
                    original_en=source,
                    system=system,
                    variant_label=label,
                    is_corrected=is_corrected,
                    summary_ru=right,
                )
            )

    return records


# ============================================================
# Text helpers
# ============================================================

_WORD_RE = re.compile(
    r"[A-Za-zА-Яа-яЁё0-9]+(?:[-/][A-Za-zА-Яа-яЁё0-9]+)*|CO₂|CO2|0D|1D|2D|3D",
    re.U,
)
_SENT_RE = re.compile(r"(?<=[.!?…])\s+")
_NUM_RE = re.compile(
    r"(?<!\w)"
    r"(?:\d{1,3}(?:[ \u00A0]\d{3})+|\d+)"
    r"(?:[.,]\d+)?"
    r"(?:\s?(?:%|rpm|kg/s|kg|g|m/s|bar|pa|kpa|mpa|co2|co₂|re|d))?"
    r"(?!\w)",
    re.I | re.U,
)
_NUM_WITH_UNIT_RE = re.compile(
    r"(?<!\w)"
    r"(?P<num>(?:\d{1,3}(?:[ \u00A0]\d{3})+|\d+)(?:[.,]\d+)?)"
    r"\s*"
    r"(?P<unit>%|rpm|kg/s|kg|g|m/s|bar|pa|kpa|mpa|co2|co₂|re|d|°c|c)?"
    r"(?!\w)",
    re.I | re.U,
)


def tokenize(text: str) -> List[str]:
    return _WORD_RE.findall(clean_spaces(text).lower())


def split_sentences(text: str) -> List[str]:
    text = clean_spaces(text)
    if not text:
        return []
    parts = _SENT_RE.split(text)
    parts = [p.strip() for p in parts if p.strip()]
    return parts or [text]


def lcs_len(a: Sequence[str], b: Sequence[str]) -> int:
    if not a or not b:
        return 0
    prev = [0] * (len(b) + 1)
    for i in range(1, len(a) + 1):
        curr = [0] * (len(b) + 1)
        ai = a[i - 1]
        for j in range(1, len(b) + 1):
            if ai == b[j - 1]:
                curr[j] = prev[j - 1] + 1
            else:
                curr[j] = max(prev[j], curr[j - 1])
        prev = curr
    return prev[-1]


def rouge_l_f1(reference: str, candidate: str) -> float:
    ref_toks = tokenize(reference)
    cand_toks = tokenize(candidate)
    if not ref_toks or not cand_toks:
        return 0.0
    lcs = lcs_len(ref_toks, cand_toks)
    prec = lcs / len(cand_toks)
    rec = lcs / len(ref_toks)
    if prec + rec == 0:
        return 0.0
    return 2 * prec * rec / (prec + rec)


def extract_numbers(text: str) -> List[str]:
    nums: List[str] = []
    for m in _NUM_RE.finditer(clean_spaces(text)):
        token = m.group(0).lower().strip()
        token = token.replace(" ", "").replace(",", ".")
        token = token.replace("−", "-").replace("–", "-")
        nums.append(token)
    return nums


def extract_number_unit_pairs(text: str) -> List[str]:
    pairs: List[str] = []
    for m in _NUM_WITH_UNIT_RE.finditer(clean_spaces(text)):
        num = m.group("num").lower().replace(" ", "").replace(",", ".")
        unit = (m.group("unit") or "").lower().replace("co₂", "co2")
        if not num:
            continue
        pairs.append(f"{num}|{unit}")
    return pairs


def _multiset_f1(src: List[str], cand: List[str], prefix: str) -> Dict[str, float]:
    if not src and not cand:
        return {
            f"{prefix}_src_count": 0.0,
            f"{prefix}_cand_count": 0.0,
            f"{prefix}_precision": 1.0,
            f"{prefix}_recall": 1.0,
            f"{prefix}_f1": 1.0,
        }

    src_multiset: Dict[str, int] = {}
    for x in src:
        src_multiset[x] = src_multiset.get(x, 0) + 1

    matched = 0
    for x in cand:
        if src_multiset.get(x, 0) > 0:
            matched += 1
            src_multiset[x] -= 1

    precision = matched / len(cand) if cand else 0.0
    recall = matched / len(src) if src else 0.0
    f1 = 2 * precision * recall / (precision + recall) if (precision + recall) else 0.0
    return {
        f"{prefix}_src_count": float(len(src)),
        f"{prefix}_cand_count": float(len(cand)),
        f"{prefix}_precision": precision,
        f"{prefix}_recall": recall,
        f"{prefix}_f1": f1,
    }


def number_fidelity(source_text: str, candidate_text: str) -> Dict[str, float]:
    src = extract_numbers(source_text)
    cand = extract_numbers(candidate_text)
    return _multiset_f1(src, cand, "num")


def number_unit_fidelity(source_text: str, candidate_text: str) -> Dict[str, float]:
    src = extract_number_unit_pairs(source_text)
    cand = extract_number_unit_pairs(candidate_text)
    return _multiset_f1(src, cand, "num_unit")


def extract_anchor_terms(source_text: str) -> List[str]:
    anchors = set()
    for token in re.findall(r"\b[A-Za-z0-9][A-Za-z0-9+\-*/]*\b|CO₂|CO2", source_text):
        if (
            any(ch.isdigit() for ch in token)
            or "-" in token
            or token.isupper()
            or token.lower() in {"cfd", "ai", "ga", "re", "lscc", "ccs", "eor", "nasa", "rpm"}
        ):
            anchors.add(token.lower())
    return sorted(anchors)


def anchor_term_recall(source_text: str, candidate_text: str) -> Dict[str, float]:
    anchors = extract_anchor_terms(source_text)
    cand = clean_spaces(candidate_text).lower().replace("co₂", "co2")
    if not anchors:
        return {"anchor_count": 0.0, "anchor_recall": 1.0}
    hit = 0
    for a in anchors:
        if a.replace("co₂", "co2") in cand:
            hit += 1
    return {"anchor_count": float(len(anchors)), "anchor_recall": hit / len(anchors)}


def length_metrics(source_text: str, candidate_text: str) -> Dict[str, float]:
    src_tokens = tokenize(source_text)
    cand_tokens = tokenize(candidate_text)
    src_len = len(src_tokens)
    cand_len = len(cand_tokens)
    ratio = cand_len / src_len if src_len else 0.0
    return {
        "src_tokens": float(src_len),
        "cand_tokens": float(cand_len),
        "compression_ratio": ratio,
    }


# ============================================================
# Optional glossary metric
# ============================================================

def load_glossary(path: str | Path) -> List[Tuple[str, str]]:
    path = Path(path)
    text = path.read_text(encoding="utf-8-sig")
    delimiter = "\t" if "\t" in text.splitlines()[0] else ","
    items: List[Tuple[str, str]] = []
    reader = csv.DictReader(text.splitlines(), delimiter=delimiter)
    cols = {c.lower().strip(): c for c in reader.fieldnames or []}
    if "en" not in cols or "ru" not in cols:
        raise ValueError("Glossary file must have columns: en, ru")
    for row in reader:
        en = clean_spaces(row[cols["en"]])
        ru = clean_spaces(row[cols["ru"]])
        if en and ru:
            items.append((en, ru))
    return items


def glossary_fidelity(source_en: str, candidate_ru: str, glossary: List[Tuple[str, str]]) -> Dict[str, float]:
    src = clean_spaces(source_en).lower()
    cand = clean_spaces(candidate_ru).lower()

    expected: List[Tuple[str, str]] = []
    for en, ru in glossary:
        if en.lower() in src:
            expected.append((en, ru))

    if not expected:
        return {
            "glossary_expected_count": 0.0,
            "glossary_hit_count": 0.0,
            "glossary_recall": 1.0,
        }

    hits = 0
    for _, ru in expected:
        ru_low = ru.lower()
        if ru_low in cand:
            hits += 1

    return {
        "glossary_expected_count": float(len(expected)),
        "glossary_hit_count": float(hits),
        "glossary_recall": hits / len(expected),
    }


# ============================================================
# Optional heavy metrics
# ============================================================

def maybe_import_bertscore():
    try:
        from bert_score import score as bertscore_score
    except Exception as e:
        raise RuntimeError(
            "BERTScore is unavailable. Install: pip install bert-score transformers sentencepiece"
        ) from e
    return bertscore_score


def infer_bertscore_num_layers(model_type: str) -> Optional[int]:
    """
    bert-score internally expects either a known model key or an explicit num_layers.
    When model_type is a local path, we infer num_layers from the basename when possible.
    """
    name = clean_spaces(str(model_type))
    basename = Path(name).name.lower().rstrip("/\\")
    known = {
        "xlm-roberta-large": 17,
    }
    return known.get(basename)


def score_bertscore(
    references: List[str],
    candidates: List[str],
    *,
    model_type: str = "xlm-roberta-large",
    lang: str = "ru",
    idf: bool = False,
    device: Optional[str] = None,
    batch_size: int = 8,
    num_layers: Optional[int] = None,
) -> List[float]:
    bertscore_score = maybe_import_bertscore()
    try:
        P, R, F = bertscore_score(
            candidates,
            references,
            model_type=model_type,
            lang=lang,
            idf=idf,
            batch_size=batch_size,
            device=device,
            num_layers=num_layers,
            rescale_with_baseline=False,
        )
    except KeyError as e:
        raise RuntimeError(
            f"BERTScore could not infer num_layers for model_type={model_type!r}. "
            f"If you pass a local path, also pass --bert-num-layers explicitly. "
            f"For xlm-roberta-large use 17."
        ) from e
    return [float(x) for x in F.cpu().tolist()]


def maybe_import_transformers():
    try:
        import torch
        from transformers import (
            AutoModelForCausalLM,
            AutoModelForSeq2SeqLM,
            AutoModelForSequenceClassification,
            AutoTokenizer,
            BitsAndBytesConfig,
        )
    except ImportError:
        BitsAndBytesConfig = None
        try:
            import torch
            from transformers import (
                AutoModelForCausalLM,
                AutoModelForSeq2SeqLM,
                AutoModelForSequenceClassification,
                AutoTokenizer,
            )
        except Exception as e:
            raise RuntimeError(
                "transformers is unavailable. Install: pip install transformers sentencepiece"
            ) from e
    except Exception as e:
        raise RuntimeError(
            "transformers is unavailable. Install: pip install transformers sentencepiece"
        ) from e
    return (
        torch,
        AutoTokenizer,
        AutoModelForSeq2SeqLM,
        AutoModelForSequenceClassification,
        AutoModelForCausalLM,
        BitsAndBytesConfig,
    )


def predownload_models(
    *,
    mt_model_name: Optional[str],
    bert_model_name: Optional[str],
    nli_model_name: Optional[str],
    local_llm_model: Optional[str],
    cache_dir: Optional[str] = None,
) -> None:
    (
        _torch,
        AutoTokenizer,
        AutoModelForSeq2SeqLM,
        AutoModelForSequenceClassification,
        AutoModelForCausalLM,
        _BitsAndBytesConfig,
    ) = maybe_import_transformers()
    from transformers import AutoModel

    jobs: List[Tuple[str, str]] = []
    if mt_model_name:
        jobs.append(("mt", mt_model_name))
    if bert_model_name:
        jobs.append(("bert", bert_model_name))
    if nli_model_name:
        jobs.append(("nli", nli_model_name))
    if local_llm_model:
        jobs.append(("local_llm", local_llm_model))

    if not jobs:
        print("No models selected for pre-download.")
        return

    for kind, model_name in jobs:
        print(f"[download] {kind}: {model_name}")
        if kind == "mt":
            AutoTokenizer.from_pretrained(model_name, cache_dir=cache_dir)
            AutoModelForSeq2SeqLM.from_pretrained(model_name, cache_dir=cache_dir)
        elif kind == "bert":
            AutoTokenizer.from_pretrained(model_name, cache_dir=cache_dir)
            AutoModel.from_pretrained(model_name, cache_dir=cache_dir)
        elif kind == "nli":
            AutoTokenizer.from_pretrained(model_name, cache_dir=cache_dir)
            AutoModelForSequenceClassification.from_pretrained(model_name, cache_dir=cache_dir)
        elif kind == "local_llm":
            AutoTokenizer.from_pretrained(model_name, cache_dir=cache_dir)
            AutoModelForCausalLM.from_pretrained(model_name, cache_dir=cache_dir)
    print("Model pre-download completed.")


def translate_en_to_ru(
    texts: List[str],
    *,
    model_name: str = "Helsinki-NLP/opus-mt-en-ru",
    device: Optional[str] = None,
    batch_size: int = 4,
    max_new_tokens: int = 384,
    progress: Optional[tqdm] = None,
) -> List[str]:
    torch, AutoTokenizer, AutoModelForSeq2SeqLM, _, _, _ = maybe_import_transformers()
    tokenizer = AutoTokenizer.from_pretrained(model_name)
    model = AutoModelForSeq2SeqLM.from_pretrained(model_name)
    if device is None:
        device = "cuda" if torch.cuda.is_available() else "cpu"
    model.to(device)
    model.eval()

    outputs: List[str] = []
    for start in range(0, len(texts), batch_size):
        batch = texts[start : start + batch_size]
        enc = tokenizer(
            batch,
            return_tensors="pt",
            padding=True,
            truncation=True,
            max_length=512,
        )
        enc = {k: v.to(device) for k, v in enc.items()}
        with torch.no_grad():
            gen = model.generate(**enc, max_new_tokens=max_new_tokens)
        dec = tokenizer.batch_decode(gen, skip_special_tokens=True)
        outputs.extend([clean_spaces(x) for x in dec])
        if progress is not None:
            progress.update(len(batch))
    return outputs


def score_multilingual_nli(
    sources_en: List[str],
    candidates_ru: List[str],
    *,
    model_name: str = "MoritzLaurer/mDeBERTa-v3-base-mnli-xnli",
    device: Optional[str] = None,
    batch_size: int = 8,
    progress: Optional[tqdm] = None,
) -> List[Dict[str, float]]:
    torch, AutoTokenizer, _, AutoModelForSequenceClassification, _, _ = maybe_import_transformers()
    tokenizer = AutoTokenizer.from_pretrained(model_name)
    model = AutoModelForSequenceClassification.from_pretrained(model_name)
    if device is None:
        device = "cuda" if torch.cuda.is_available() else "cpu"
    model.to(device)
    model.eval()

    id2label = {int(k): str(v).lower() for k, v in model.config.id2label.items()}
    entail_id = next((k for k, v in id2label.items() if "entail" in v), None)
    contra_id = next((k for k, v in id2label.items() if "contrad" in v), None)
    neutral_id = next((k for k, v in id2label.items() if "neutral" in v), None)
    if entail_id is None or contra_id is None:
        raise RuntimeError(f"Unexpected label mapping for NLI model: {id2label}")

    results: List[Dict[str, float]] = []
    for source, cand in zip(sources_en, candidates_ru):
        sents = split_sentences(cand)
        if not sents:
            results.append(
                {
                    "nli_entail_mean": 0.0,
                    "nli_contradiction_mean": 0.0,
                    "nli_contradiction_max": 0.0,
                    "nli_neutral_mean": 0.0,
                }
            )
            if progress is not None:
                progress.update(1)
            continue

        entail_probs: List[float] = []
        contra_probs: List[float] = []
        neutral_probs: List[float] = []

        for start in range(0, len(sents), batch_size):
            batch_sents = sents[start : start + batch_size]
            premises = [source] * len(batch_sents)
            enc = tokenizer(
                premises,
                batch_sents,
                return_tensors="pt",
                padding=True,
                truncation=True,
                max_length=512,
            )
            enc = {k: v.to(device) for k, v in enc.items()}
            with torch.no_grad():
                logits = model(**enc).logits
                probs = torch.softmax(logits, dim=-1).cpu().numpy()

            entail_probs.extend(probs[:, entail_id].tolist())
            contra_probs.extend(probs[:, contra_id].tolist())
            if neutral_id is not None:
                neutral_probs.extend(probs[:, neutral_id].tolist())
            else:
                neutral_probs.extend([0.0] * len(batch_sents))

        results.append(
            {
                "nli_entail_mean": float(sum(entail_probs) / len(entail_probs)),
                "nli_contradiction_mean": float(sum(contra_probs) / len(contra_probs)),
                "nli_contradiction_max": float(max(contra_probs)),
                "nli_neutral_mean": float(sum(neutral_probs) / len(neutral_probs)),
            }
        )
        if progress is not None:
            progress.update(1)

    return results


# ============================================================
# LLM helpers
# ============================================================

class BaseLLMClient:
    def chat_json(self, messages: List[Dict[str, str]], *, temperature: float = 0.0, max_tokens: int = 1200) -> Dict[str, Any]:
        raise NotImplementedError


class OpenAICompatLLMClient(BaseLLMClient):
    def __init__(self, *, endpoint: str, api_key: str, model: str, timeout: int = 180):
        self.endpoint = endpoint
        self.api_key = api_key
        self.model = model
        self.timeout = timeout

    def chat_json(self, messages: List[Dict[str, str]], *, temperature: float = 0.0, max_tokens: int = 1200) -> Dict[str, Any]:
        try:
            import requests
        except Exception as e:
            raise RuntimeError("requests is required for LLM-based metrics") from e

        headers = {"Content-Type": "application/json"}
        if self.api_key:
            headers["Authorization"] = f"Bearer {self.api_key}"

        payload = {
            "model": self.model,
            "messages": messages,
            "temperature": temperature,
            "max_tokens": max_tokens,
            "response_format": {"type": "json_object"},
        }

        resp = requests.post(self.endpoint, headers=headers, json=payload, timeout=self.timeout)
        resp.raise_for_status()
        data = resp.json()
        content = data["choices"][0]["message"]["content"]
        return extract_json_object(content)


class LocalTransformersLLMClient(BaseLLMClient):
    def __init__(
        self,
        *,
        model_name: str,
        device: Optional[str] = None,
        load_in_4bit: bool = False,
        dtype: str = "auto",
    ):
        (
            self.torch,
            AutoTokenizer,
            _,
            _,
            AutoModelForCausalLM,
            BitsAndBytesConfig,
        ) = maybe_import_transformers()

        self.model_name = model_name
        self.device = device or ("cuda" if self.torch.cuda.is_available() else "cpu")
        self.tokenizer = AutoTokenizer.from_pretrained(model_name)
        model_kwargs: Dict[str, Any] = {}

        if self.device == "cuda":
            model_kwargs["device_map"] = "auto"
            if dtype == "auto":
                model_kwargs["torch_dtype"] = "auto"
            elif hasattr(self.torch, dtype):
                model_kwargs["torch_dtype"] = getattr(self.torch, dtype)
            if load_in_4bit:
                if BitsAndBytesConfig is None:
                    raise RuntimeError(
                        "4-bit loading requested, but BitsAndBytesConfig is unavailable. "
                        "Install bitsandbytes and a recent transformers build."
                    )
                model_kwargs["quantization_config"] = BitsAndBytesConfig(
                    load_in_4bit=True,
                    bnb_4bit_quant_type="nf4",
                    bnb_4bit_compute_dtype=self.torch.bfloat16 if hasattr(self.torch, "bfloat16") else self.torch.float16,
                    bnb_4bit_use_double_quant=True,
                )
        else:
            if dtype == "auto":
                model_kwargs["torch_dtype"] = self.torch.float32
            elif hasattr(self.torch, dtype):
                model_kwargs["torch_dtype"] = getattr(self.torch, dtype)

        self.model = AutoModelForCausalLM.from_pretrained(model_name, **model_kwargs)
        if self.device == "cpu":
            self.model.to("cpu")
        self.model.eval()

    def _render_prompt(self, messages: List[Dict[str, str]]) -> str:
        if hasattr(self.tokenizer, "apply_chat_template"):
            try:
                return self.tokenizer.apply_chat_template(
                    messages,
                    tokenize=False,
                    add_generation_prompt=True,
                )
            except Exception:
                pass

        parts = []
        for m in messages:
            role = m.get("role", "user").upper()
            content = m.get("content", "")
            parts.append(f"[{role}]\n{content}")
        parts.append("[ASSISTANT]\n")
        return "\n\n".join(parts)

    def chat_json(self, messages: List[Dict[str, str]], *, temperature: float = 0.0, max_tokens: int = 1200) -> Dict[str, Any]:
        prompt = self._render_prompt(messages)
        inputs = self.tokenizer(prompt, return_tensors="pt")
        if self.device == "cpu":
            inputs = {k: v.to("cpu") for k, v in inputs.items()}
        else:
            inputs = {k: v.to(self.model.device) for k, v in inputs.items()}

        do_sample = temperature > 0
        generation_kwargs: Dict[str, Any] = {
            "max_new_tokens": max_tokens,
            "do_sample": do_sample,
            "temperature": max(temperature, 1e-5) if do_sample else None,
            "pad_token_id": self.tokenizer.eos_token_id,
            "eos_token_id": self.tokenizer.eos_token_id,
        }
        generation_kwargs = {k: v for k, v in generation_kwargs.items() if v is not None}

        with self.torch.no_grad():
            output_ids = self.model.generate(**inputs, **generation_kwargs)
        new_ids = output_ids[0][inputs["input_ids"].shape[1] :]
        text = self.tokenizer.decode(new_ids, skip_special_tokens=True)
        return extract_json_object(text)


def extract_json_object(text: str) -> Dict[str, Any]:
    text = text.strip()
    if text.startswith("```"):
        text = re.sub(r"^```(?:json)?\s*", "", text)
        text = re.sub(r"\s*```$", "", text)
    try:
        return json.loads(text)
    except Exception:
        pass

    match = re.search(r"\{.*\}", text, flags=re.S)
    if not match:
        raise ValueError(f"Could not find JSON object in model output:\n{text}")
    return json.loads(match.group(0))


def build_llm_client(
    *,
    llm_endpoint: Optional[str],
    llm_api_key: Optional[str],
    llm_model: Optional[str],
    local_llm_model: Optional[str],
    local_llm_load_in_4bit: bool,
    local_llm_dtype: str,
    device: Optional[str],
) -> Optional[BaseLLMClient]:
    if local_llm_model:
        return LocalTransformersLLMClient(
            model_name=local_llm_model,
            device=device,
            load_in_4bit=local_llm_load_in_4bit,
            dtype=local_llm_dtype,
        )
    if llm_endpoint and llm_model:
        return OpenAICompatLLMClient(
            endpoint=llm_endpoint,
            api_key=llm_api_key or "",
            model=llm_model,
        )
    return None


def llm_generate_qas(
    source_en: str,
    *,
    client: BaseLLMClient,
    qa_count: int = 6,
) -> List[Dict[str, str]]:
    prompt = f"""
You are evaluating a Russian summary of an English technical abstract.

Generate exactly {qa_count} atomic factual QA pairs from the English source abstract.
Rules:
- Prefer objective facts: studied object, method, data, numeric values, result, limitation.
- Questions must be answerable from the source abstract alone.
- Answers must be short, factual, and unambiguous.
- Avoid yes/no questions.
- Return JSON: {{"qas":[{{"question":"...","answer":"...","type":"method|result|number|object|claim"}}]}}.

Source abstract:
{source_en}
""".strip()

    data = client.chat_json(
        messages=[
            {"role": "system", "content": "Return only valid JSON."},
            {"role": "user", "content": prompt},
        ],
        temperature=0.0,
        max_tokens=1200,
    )
    qas = data.get("qas", [])
    if not isinstance(qas, list):
        raise ValueError(f"Unexpected QA payload: {data}")
    return qas


def llm_score_qa_consistency(
    source_en: str,
    summary_ru: str,
    qas: List[Dict[str, str]],
    *,
    client: BaseLLMClient,
) -> Dict[str, Any]:
    prompt = f"""
You are evaluating whether a Russian summary preserves factual information from an English technical abstract.

Given:
1) the English source abstract,
2) the Russian summary,
3) factual QA pairs extracted from the source,

decide for each QA pair whether the summary preserves the answer.

Scoring:
- 1.0 = preserved correctly
- 0.5 = partially preserved or underspecified
- 0.0 = missing, contradicted, or wrong

Return JSON with the schema:
{{
  "items": [
    {{
      "question": "...",
      "answer": "...",
      "score": 0.0,
      "reason": "..."
    }}
  ],
  "qa_score": 0.0
}}

Source:
{source_en}

Summary:
{summary_ru}

QA pairs:
{json.dumps(qas, ensure_ascii=False, indent=2)}
""".strip()

    return client.chat_json(
        messages=[
            {"role": "system", "content": "Return only valid JSON."},
            {"role": "user", "content": prompt},
        ],
        temperature=0.0,
        max_tokens=1600,
    )


def llm_as_judge(
    source_en: str,
    summary_ru: str,
    *,
    client: BaseLLMClient,
) -> Dict[str, Any]:
    prompt = f"""
You are an expert evaluator of cross-lingual technical summarization.
Evaluate a Russian summary against an English technical abstract.

Use these dimensions, each from 1 to 5:
- faithfulness: no hallucinations, no contradictions
- completeness: preserves the important points
- terminology: technical terms are rendered appropriately
- numbers: numeric values and units are preserved correctly
- fluency: the Russian text is clear and well-formed
- overall: overall usefulness for a technically literate reader

Return JSON only:
{{
  "faithfulness": 1,
  "completeness": 1,
  "terminology": 1,
  "numbers": 1,
  "fluency": 1,
  "overall": 1,
  "brief_reason": "..."
}}

Source:
{source_en}

Summary:
{summary_ru}
""".strip()

    return client.chat_json(
        messages=[
            {"role": "system", "content": "Return only valid JSON."},
            {"role": "user", "content": prompt},
        ],
        temperature=0.0,
        max_tokens=1000,
    )


# ============================================================
# Progress helpers
# ============================================================

def build_mode_list(
    *,
    glossary: Optional[List[Tuple[str, str]]],
    mt_model_name: Optional[str],
    do_rouge_l: bool,
    do_bertscore: bool,
    do_bertscore_idf: bool,
    do_nli: bool,
    do_qa: bool,
    do_llm_judge: bool,
) -> List[str]:
    modes = ["base"]
    if glossary is not None:
        modes.append("glossary")
    if mt_model_name:
        modes.append("translate_ref")
    if do_rouge_l:
        modes.append("rouge_l")
    if do_bertscore:
        modes.append("bertscore")
    if do_bertscore_idf:
        modes.append("bertscore_idf")
    if do_nli:
        modes.append("nli")
    if do_qa:
        modes.append("qa")
    if do_llm_judge:
        modes.append("llm_judge")
    return modes


# ============================================================
# Evaluation
# ============================================================

def evaluate_records(
    records: List[CandidateRecord],
    *,
    do_rouge_l: bool = False,
    do_bertscore: bool = False,
    do_bertscore_idf: bool = False,
    do_nli: bool = False,
    do_qa: bool = False,
    do_llm_judge: bool = False,
    glossary: Optional[List[Tuple[str, str]]] = None,
    mt_model_name: Optional[str] = None,
    bert_model_name: str = "xlm-roberta-large",
    bert_num_layers: Optional[int] = None,
    nli_model_name: str = "MoritzLaurer/mDeBERTa-v3-base-mnli-xnli",
    llm_endpoint: Optional[str] = None,
    llm_api_key: Optional[str] = None,
    llm_model: Optional[str] = None,
    local_llm_model: Optional[str] = None,
    local_llm_load_in_4bit: bool = False,
    local_llm_dtype: str = "auto",
    qa_count: int = 6,
    device: Optional[str] = None,
    show_progress: bool = True,
) -> pd.DataFrame:
    modes = build_mode_list(
        glossary=glossary,
        mt_model_name=mt_model_name,
        do_rouge_l=do_rouge_l,
        do_bertscore=do_bertscore,
        do_bertscore_idf=do_bertscore_idf,
        do_nli=do_nli,
        do_qa=do_qa,
        do_llm_judge=do_llm_judge,
    )

    mode_bar = None
    item_bar = None
    if show_progress:
        mode_bar = tqdm(total=len(modes), desc="Modes", position=0, leave=True)
        item_bar = tqdm(total=len(records), desc="Records | base", position=1, leave=False)

    rows = []
    for rec in records:
        row = asdict(rec)
        row.update(length_metrics(rec.original_en, rec.summary_ru))
        row.update(number_fidelity(rec.original_en, rec.summary_ru))
        row.update(number_unit_fidelity(rec.original_en, rec.summary_ru))
        row.update(anchor_term_recall(rec.original_en, rec.summary_ru))
        rows.append(row)
        if item_bar is not None:
            item_bar.update(1)
    df = pd.DataFrame(rows)
    if mode_bar is not None:
        mode_bar.update(1)

    if glossary is not None:
        if item_bar is not None:
            item_bar.reset(total=len(records))
            item_bar.set_description("Records | glossary")
        vals = []
        for rec in records:
            vals.append(glossary_fidelity(rec.original_en, rec.summary_ru, glossary))
            if item_bar is not None:
                item_bar.update(1)
        for key in vals[0].keys() if vals else []:
            df[key] = [r[key] for r in vals]
        if mode_bar is not None:
            mode_bar.update(1)

    ref_ru: Optional[List[str]] = None
    if mt_model_name:
        unique_sources = list(dict.fromkeys(df["original_en"].tolist()))
        if item_bar is not None:
            item_bar.reset(total=len(unique_sources))
            item_bar.set_description("Records | translate_ref")
        translated = translate_en_to_ru(
            unique_sources,
            model_name=mt_model_name,
            device=device,
            progress=item_bar,
        )
        src2ru = dict(zip(unique_sources, translated))
        df["reference_ru"] = df["original_en"].map(src2ru)
        ref_ru = df["reference_ru"].tolist()
        if mode_bar is not None:
            mode_bar.update(1)

    effective_bert_num_layers = bert_num_layers
    if effective_bert_num_layers is None:
        inferred = infer_bertscore_num_layers(bert_model_name)
        if inferred is not None:
            effective_bert_num_layers = inferred

    if do_rouge_l:
        if item_bar is not None:
            item_bar.reset(total=len(records))
            item_bar.set_description("Records | rouge_l")
        if ref_ru is None:
            df["rouge_l_f1"] = math.nan
            print(
                "[WARN] ROUGE-L skipped: no Russian reference. Pass --mt-model to create a pseudo-reference.",
                file=sys.stderr,
            )
            if item_bar is not None:
                item_bar.update(len(records))
        else:
            scores = []
            for ref, cand in zip(df["reference_ru"], df["summary_ru"]):
                scores.append(rouge_l_f1(ref, cand))
                if item_bar is not None:
                    item_bar.update(1)
            df["rouge_l_f1"] = scores
        if mode_bar is not None:
            mode_bar.update(1)

    if do_bertscore or do_bertscore_idf:
        if ref_ru is None:
            if do_bertscore:
                df["bertscore_f1"] = math.nan
            if do_bertscore_idf:
                df["bertscore_idf_f1"] = math.nan
            print(
                "[WARN] BERTScore skipped: no Russian reference. Pass --mt-model to create a pseudo-reference.",
                file=sys.stderr,
            )
            if do_bertscore and mode_bar is not None:
                if item_bar is not None:
                    item_bar.reset(total=len(records))
                    item_bar.set_description("Records | bertscore")
                    item_bar.update(len(records))
                mode_bar.update(1)
            if do_bertscore_idf and mode_bar is not None:
                if item_bar is not None:
                    item_bar.reset(total=len(records))
                    item_bar.set_description("Records | bertscore_idf")
                    item_bar.update(len(records))
                mode_bar.update(1)
        else:
            if do_bertscore:
                if item_bar is not None:
                    item_bar.reset(total=len(records))
                    item_bar.set_description("Records | bertscore")
                df["bertscore_f1"] = score_bertscore(
                    df["reference_ru"].tolist(),
                    df["summary_ru"].tolist(),
                    model_type=bert_model_name,
                    lang="ru",
                    idf=False,
                    device=device,
                    num_layers=effective_bert_num_layers,
                )
                if item_bar is not None:
                    item_bar.update(len(records))
                if mode_bar is not None:
                    mode_bar.update(1)
            if do_bertscore_idf:
                if item_bar is not None:
                    item_bar.reset(total=len(records))
                    item_bar.set_description("Records | bertscore_idf")
                df["bertscore_idf_f1"] = score_bertscore(
                    df["reference_ru"].tolist(),
                    df["summary_ru"].tolist(),
                    model_type=bert_model_name,
                    lang="ru",
                    idf=True,
                    device=device,
                    num_layers=effective_bert_num_layers,
                )
                if item_bar is not None:
                    item_bar.update(len(records))
                if mode_bar is not None:
                    mode_bar.update(1)

    if do_nli:
        if item_bar is not None:
            item_bar.reset(total=len(records))
            item_bar.set_description("Records | nli")
        nli_rows = score_multilingual_nli(
            df["original_en"].tolist(),
            df["summary_ru"].tolist(),
            model_name=nli_model_name,
            device=device,
            progress=item_bar,
        )
        for key in nli_rows[0].keys():
            df[key] = [r[key] for r in nli_rows]
        if mode_bar is not None:
            mode_bar.update(1)

    llm_client = build_llm_client(
        llm_endpoint=llm_endpoint,
        llm_api_key=llm_api_key,
        llm_model=llm_model,
        local_llm_model=local_llm_model,
        local_llm_load_in_4bit=local_llm_load_in_4bit,
        local_llm_dtype=local_llm_dtype,
        device=device,
    )

    if do_qa:
        if item_bar is not None:
            item_bar.reset(total=len(records))
            item_bar.set_description("Records | qa")
        if llm_client is None:
            df["qa_score"] = math.nan
            print(
                "[WARN] QA-based metric skipped: no LLM backend configured.",
                file=sys.stderr,
            )
            if item_bar is not None:
                item_bar.update(len(records))
        else:
            article_qas: Dict[str, List[Dict[str, str]]] = {}
            qa_scores: List[float] = []
            qa_details: List[str] = []
            for _, row in df.iterrows():
                source = row["original_en"]
                if source not in article_qas:
                    article_qas[source] = llm_generate_qas(
                        source,
                        client=llm_client,
                        qa_count=qa_count,
                    )
                scored = llm_score_qa_consistency(
                    source,
                    row["summary_ru"],
                    article_qas[source],
                    client=llm_client,
                )
                qa_scores.append(float(scored.get("qa_score", math.nan)))
                qa_details.append(json.dumps(scored, ensure_ascii=False))
                if item_bar is not None:
                    item_bar.update(1)
            df["qa_score"] = qa_scores
            df["qa_details_json"] = qa_details
        if mode_bar is not None:
            mode_bar.update(1)

    if do_llm_judge:
        if item_bar is not None:
            item_bar.reset(total=len(records))
            item_bar.set_description("Records | llm_judge")
        if llm_client is None:
            for col in [
                "judge_faithfulness",
                "judge_completeness",
                "judge_terminology",
                "judge_numbers",
                "judge_fluency",
                "judge_overall",
            ]:
                df[col] = math.nan
            print(
                "[WARN] LLM-as-a-judge skipped: no LLM backend configured.",
                file=sys.stderr,
            )
            if item_bar is not None:
                item_bar.update(len(records))
        else:
            outs = []
            for _, row in df.iterrows():
                data = llm_as_judge(
                    row["original_en"],
                    row["summary_ru"],
                    client=llm_client,
                )
                outs.append(data)
                if item_bar is not None:
                    item_bar.update(1)

            df["judge_faithfulness"] = [float(x.get("faithfulness", math.nan)) for x in outs]
            df["judge_completeness"] = [float(x.get("completeness", math.nan)) for x in outs]
            df["judge_terminology"] = [float(x.get("terminology", math.nan)) for x in outs]
            df["judge_numbers"] = [float(x.get("numbers", math.nan)) for x in outs]
            df["judge_fluency"] = [float(x.get("fluency", math.nan)) for x in outs]
            df["judge_overall"] = [float(x.get("overall", math.nan)) for x in outs]
            df["judge_reason"] = [str(x.get("brief_reason", "")) for x in outs]
        if mode_bar is not None:
            mode_bar.update(1)

    if item_bar is not None:
        item_bar.close()
    if mode_bar is not None:
        mode_bar.close()

    return df


def make_summary_table(df: pd.DataFrame) -> pd.DataFrame:
    numeric_cols = df.select_dtypes(include="number").columns.tolist()
    numeric_cols = [c for c in numeric_cols if c != "article_id"]
    group_cols = ["system", "is_corrected"]
    summary = (
        df[group_cols + numeric_cols]
        .groupby(group_cols, dropna=False)
        .mean(numeric_only=True)
        .reset_index()
        .sort_values(group_cols)
    )
    return summary


def make_winrate_table(
    df: pd.DataFrame,
    score_cols: Optional[List[str]] = None,
) -> pd.DataFrame:
    if score_cols is None:
        score_cols = [
            c
            for c in [
                "num_f1",
                "num_unit_f1",
                "anchor_recall",
                "glossary_recall",
                "rouge_l_f1",
                "bertscore_f1",
                "bertscore_idf_f1",
                "nli_entail_mean",
                "qa_score",
                "judge_overall",
            ]
            if c in df.columns
        ]
    if not score_cols:
        return pd.DataFrame()

    rows: List[Dict[str, Any]] = []
    for score_col in score_cols:
        for article_id, group in df.groupby("article_id"):
            valid = group[["system", "is_corrected", score_col]].dropna()
            if valid.empty:
                continue
            best = valid[score_col].max()
            winners = valid[valid[score_col] == best]
            for _, row in winners.iterrows():
                rows.append(
                    {
                        "metric": score_col,
                        "article_id": article_id,
                        "system": row["system"],
                        "is_corrected": row["is_corrected"],
                        "win": 1.0 / len(winners),
                    }
                )
    if not rows:
        return pd.DataFrame()

    wins = pd.DataFrame(rows)
    out = (
        wins.groupby(["metric", "system", "is_corrected"], dropna=False)["win"]
        .sum()
        .reset_index()
        .rename(columns={"win": "win_count"})
    )
    total_articles = df["article_id"].nunique()
    out["win_rate"] = out["win_count"] / total_articles
    return out.sort_values(["metric", "system", "is_corrected"]).reset_index(drop=True)


# ============================================================
# CLI
# ============================================================

def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(
        description="Evaluate Russian technical summaries stored in the provided DOCX format."
    )
    p.add_argument("--input", required=False, help="Path to the .docx file")
    p.add_argument("--output-csv", default="evaluation_results.csv")
    p.add_argument("--summary-csv", default="evaluation_summary.csv")
    p.add_argument("--wins-csv", default="evaluation_winrates.csv")
    p.add_argument("--parsed-csv", default="parsed_records.csv")
    p.add_argument("--device", default=None, help="cuda or cpu; auto-detected if omitted")
    p.add_argument("--no-progress", action="store_true", help="Disable tqdm progress bars")
    p.add_argument(
        "--download-models-only",
        action="store_true",
        help="Download selected model weights/tokenizers to cache and exit",
    )
    p.add_argument(
        "--cache-dir",
        default=None,
        help="Optional custom Hugging Face cache directory",
    )

    p.add_argument("--do-rouge-l", action="store_true")
    p.add_argument("--do-bertscore", action="store_true")
    p.add_argument("--do-bertscore-idf", action="store_true")
    p.add_argument("--do-nli", action="store_true")
    p.add_argument("--do-qa", action="store_true")
    p.add_argument("--do-llm-judge", action="store_true")

    p.add_argument(
        "--mt-model",
        default=None,
        help=(
            "Optional MT model to translate English originals into Russian for reference-based metrics. "
            "Example: Helsinki-NLP/opus-mt-en-ru"
        ),
    )
    p.add_argument("--bert-model", default="xlm-roberta-large")
    p.add_argument(
        "--bert-num-layers",
        type=int,
        default=None,
        help=(
            "Optional explicit num_layers for bert-score. "
            "Useful when --bert-model is a local path. "
            "For xlm-roberta-large use 17."
        ),
    )
    p.add_argument("--nli-model", default="MoritzLaurer/mDeBERTa-v3-base-mnli-xnli")
    p.add_argument("--qa-count", type=int, default=6)
    p.add_argument(
        "--glossary",
        default=None,
        help="Optional CSV/TSV with columns en,ru for glossary-based terminology recall",
    )

    p.add_argument("--llm-endpoint", default=os.getenv("OPENAI_BASE_URL", ""))
    p.add_argument("--llm-api-key", default=os.getenv("OPENAI_API_KEY", ""))
    p.add_argument("--llm-model", default=os.getenv("OPENAI_MODEL", ""))

    p.add_argument(
        "--local-llm-model",
        default=None,
        help="Optional local Hugging Face causal LM for QA and LLM-as-a-judge. Example: Qwen/Qwen3-4B-Instruct-2507",
    )
    p.add_argument(
        "--local-llm-load-in-4bit",
        action="store_true",
        help="Load the local LLM in 4-bit mode via bitsandbytes when available",
    )
    p.add_argument(
        "--local-llm-dtype",
        default="auto",
        help="torch dtype for local LLM: auto, float16, bfloat16, float32",
    )

    return p.parse_args()


def main() -> None:
    args = parse_args()
    if args.download_models_only:
        predownload_models(
            mt_model_name=args.mt_model,
            bert_model_name=args.bert_model if (args.do_bertscore or args.do_bertscore_idf) else None,
            nli_model_name=args.nli_model if args.do_nli else None,
            local_llm_model=args.local_llm_model,
            cache_dir=args.cache_dir,
        )
        return

    if not args.input:
        raise SystemExit("--input is required unless --download-models-only is set.")

    records = extract_records_from_docx(args.input)
    if not records:
        raise SystemExit("No candidate summaries were found in the DOCX file.")

    glossary = load_glossary(args.glossary) if args.glossary else None

    parsed_df = pd.DataFrame([asdict(r) for r in records])
    parsed_df.to_csv(args.parsed_csv, index=False, encoding="utf-8-sig")

    df = evaluate_records(
        records,
        do_rouge_l=args.do_rouge_l,
        do_bertscore=args.do_bertscore,
        do_bertscore_idf=args.do_bertscore_idf,
        do_nli=args.do_nli,
        do_qa=args.do_qa,
        do_llm_judge=args.do_llm_judge,
        glossary=glossary,
        mt_model_name=args.mt_model,
        bert_model_name=args.bert_model,
        bert_num_layers=args.bert_num_layers,
        nli_model_name=args.nli_model,
        llm_endpoint=args.llm_endpoint or None,
        llm_api_key=args.llm_api_key or None,
        llm_model=args.llm_model or None,
        local_llm_model=args.local_llm_model or None,
        local_llm_load_in_4bit=args.local_llm_load_in_4bit,
        local_llm_dtype=args.local_llm_dtype,
        qa_count=args.qa_count,
        device=args.device,
        show_progress=not args.no_progress,
    )

    summary = make_summary_table(df)
    wins = make_winrate_table(df)
    df.to_csv(args.output_csv, index=False, encoding="utf-8-sig")
    summary.to_csv(args.summary_csv, index=False, encoding="utf-8-sig")
    if not wins.empty:
        wins.to_csv(args.wins_csv, index=False, encoding="utf-8-sig")

    print(f"Parsed records: {len(df)}")
    print(f"Parsed items saved to: {args.parsed_csv}")
    print(f"Detailed results saved to: {args.output_csv}")
    print(f"Aggregated summary saved to: {args.summary_csv}")
    if not wins.empty:
        print(f"Win-rate table saved to: {args.wins_csv}")
    print()
    print(summary.to_string(index=False))
    if not wins.empty:
        print()
        print("Win-rates by article:")
        print(wins.to_string(index=False))


if __name__ == "__main__":
    main()

"""Core address cleaning, parsing, validation, and exception handling."""

from __future__ import annotations

import logging
import re
from dataclasses import asdict, dataclass, field
from typing import Any

import pandas as pd

from .reference_data import (
    ABBREVIATION_EXPANSIONS,
    CITY_DIRECTORY,
    PIN_PREFIX_STATES,
    PLACEHOLDER_PATTERNS,
    STATE_LOOKUP,
    UPPERCASE_TOKENS,
)

logger = logging.getLogger(__name__)

# Matches a 6-digit Indian PIN code, optionally preceded by PIN/Postal label
# and optionally separated by a single space or hyphen (e.g. "560 038", "380-015").
PIN_LABELED_RE = re.compile(
    r"(?:pin(?:\s*code)?|postal(?:\s*code)?)\s*[:\-]?\s*(\d{3}[\s\-]?\d{3})(?!\d)",
    re.IGNORECASE,
)
PIN_STRICT_RE = re.compile(r"(?<!\d)([1-9]\d{2}[\s\-]?\d{3})(?!\d)")
PIN_ANY_BAD_RE = re.compile(
    r"(?<!\d)(0{6}|\d{5}|\d{7,})(?!\d)"
)  # invalid lengths or 000000

ORDINAL_RE = re.compile(r"^(\d+)(St|Nd|Rd|Th)$")
COMPOUND_UNIT_RE = re.compile(r"^\d+[A-Za-z]?([/\-][A-Za-z0-9]+)*$")
COUNTRY_SUFFIX_RE = re.compile(r",?\s*\bindia\b\.?\s*$", re.IGNORECASE)
# Recognizes short 2-letter state codes strictly as standalone tail/comma tokens
STATE_KEYS_SORTED = sorted(STATE_LOOKUP.keys(), key=len, reverse=True)
CITY_KEYS_SORTED = sorted(CITY_DIRECTORY.keys(), key=len, reverse=True)
PLACEHOLDER_RE = re.compile("|".join(PLACEHOLDER_PATTERNS), re.IGNORECASE)


@dataclass
class AddressCleanupResult:
    """Structured result for a single raw address."""

    raw_address: str
    cleaned_address: str = ""
    street_line: str = ""
    locality: str = ""
    landmark: str = ""
    city: str = ""
    state: str = ""
    pin_code: str = ""
    country: str = "India"
    status: str = "Needs Review"
    needs_review: bool = True
    review_reasons: list[str] = field(default_factory=list)
    confidence_score: int = 0

    def to_dict(self) -> dict[str, Any]:
        """Serialize to a flat dict suitable for a pandas DataFrame row."""
        data = asdict(self)
        data["review_reasons"] = "; ".join(self.review_reasons)
        data["needs_review"] = "Yes" if self.needs_review else "No"
        return data


def _smart_title_case(text: str) -> str:
    """Apply title casing while preserving acronyms, ordinals, and unit codes."""
    if not text:
        return ""

    def format_word(token: str) -> str:
        # Preserve punctuation around token
        m = re.match(r"^([^A-Za-z0-9]*)(.*?)([^A-Za-z0-9]*)$", token)
        if not m:
            return token
        prefix, core, suffix = m.groups()
        if not core:
            return token

        upper_core = core.upper()
        if upper_core in UPPERCASE_TOKENS:
            return f"{prefix}{upper_core}{suffix}"

        # Handle slash/hyphen unit codes like 12/B, B-204, 17-E, 78-A
        if COMPOUND_UNIT_RE.match(core) and any(ch.isdigit() for ch in core):
            return f"{prefix}{core.upper()}{suffix}"

        # Keep single-letter directional markers uppercase like (W), (E)
        if len(core) == 1 and core.isalpha():
            return f"{prefix}{core.upper()}{suffix}"

        titled = core.title()
        # Fix ordinals like 1St -> 1st, 3Rd -> 3rd, 7Th -> 7th
        ord_match = ORDINAL_RE.match(titled)
        if ord_match:
            return f"{prefix}{ord_match.group(1)}{ord_match.group(2).lower()}{suffix}"

        return f"{prefix}{titled}{suffix}"

    return " ".join(format_word(tok) for tok in text.split())


def _normalize_whitespace_and_punct(text: str) -> str:
    """Collapse repeated whitespace/commas and strip stray trailing punctuation."""
    text = text.replace("\u00a0", " ").replace("\n", ", ").replace("\r", " ")
    text = text.replace(";", ", ")
    text = re.sub(r"\s+", " ", text)
    text = re.sub(r"\s*,\s*", ", ", text)
    text = re.sub(r"(,\s*){2,}", ", ", text)
    text = re.sub(r"\s*-\s*", "-", text)
    # Restore spaced separator " - " only between multi-letter state/word and PIN (e.g. "KA - 560")
    text = re.sub(r"\b([A-Za-z]{2,})\s*-\s*(\d{3})", r"\1 - \2", text)
    text = text.strip(" ,;-")
    return text


def _expand_abbreviations(text: str) -> str:
    """Expand common street/building abbreviations consistently."""
    for pattern, replacement in ABBREVIATION_EXPANSIONS:
        text = re.sub(pattern, replacement, text, flags=re.IGNORECASE)
    # Clean up double periods created by e.g. "H. No.."
    text = re.sub(r"\.{2,}", ".", text)
    return text


def _extract_pin_code(text: str) -> tuple[str, str, list[str]]:
    """Extract and validate a 6-digit Indian PIN code.

    Returns (remaining_text, pin_code, issues).
    """
    issues: list[str] = []

    # 1. Explicit "PIN: xxxxxx" label
    labeled = PIN_LABELED_RE.search(text)
    if labeled:
        raw_pin = re.sub(r"[\s\-]", "", labeled.group(1))
        if raw_pin.startswith("0"):
            issues.append(f"Invalid PIN code '{raw_pin}' (cannot start with 0)")
            return text[: labeled.start()] + " " + text[labeled.end() :], "", issues
        cleaned = (text[: labeled.start()] + " " + text[labeled.end() :]).strip()
        return cleaned, raw_pin, issues

    # 2. Valid 6-digit PIN (prefer the rightmost match in case a house/plot is 6 digits)
    matches = list(PIN_STRICT_RE.finditer(text))
    if matches:
        match = matches[-1]
        pin_code = re.sub(r"[\s\-]", "", match.group(1))
        cleaned = (text[: match.start()] + " " + text[match.end() :]).strip()
        return cleaned, pin_code, issues

    # 3. Catch clearly malformed PIN-like tokens (5 digits, 7+ digits, or 000000)
    bad_matches = list(PIN_ANY_BAD_RE.finditer(text))
    if bad_matches:
        bad_val = bad_matches[-1].group(1)
        if bad_val == "000000" or bad_val.startswith("0"):
            issues.append(f"Invalid PIN code '{bad_val}'")
        else:
            issues.append(
                f"Invalid PIN code length '{bad_val}' ({len(bad_val)} digits, expected 6)"
            )
        cleaned = (
            text[: bad_matches[-1].start()] + " " + text[bad_matches[-1].end() :]
        ).strip()
        return cleaned, "", issues

    issues.append("Missing PIN code")
    return text, "", issues


def _extract_landmark(text: str) -> tuple[str, str]:
    """Extract a standalone comma-separated landmark clause if present."""
    parts = [p.strip() for p in text.split(",") if p.strip()]
    if len(parts) < 2:
        return text, ""
    landmark_start_re = re.compile(
        r"^(?:near|opposite|opp\.?|behind|beside|next\s+to|adjacent\s+to)\s+",
        re.IGNORECASE,
    )
    remaining_parts: list[str] = []
    landmarks: list[str] = []
    for part in parts:
        if landmark_start_re.match(part):
            landmarks.append(part.strip(" ,;-"))
        else:
            remaining_parts.append(part)
    return ", ".join(remaining_parts), ", ".join(landmarks)


def _extract_state(text: str) -> tuple[str, str, bool]:
    """Extract and canonicalize Indian state/UT.

    Returns (remaining_text, canonical_state, matched_from_input).
    """
    # Check comma-separated segments from the right first (most reliable)
    parts = [p.strip() for p in text.split(",") if p.strip()]
    for idx in range(len(parts) - 1, max(-1, len(parts) - 3), -1):
        candidate = parts[idx].strip(" .-").lower()
        if candidate in STATE_LOOKUP:
            state = STATE_LOOKUP[candidate]
            del parts[idx]
            return ", ".join(parts), state, True

    # Fallback: match full state name (length > 2) or trailing 2-letter code at end
    for key in STATE_KEYS_SORTED:
        if len(key) <= 2:
            pattern = re.compile(rf"(?:,|\s)+\b{re.escape(key)}\b\.?\s*$", re.IGNORECASE)
        elif key == "delhi":
            # Avoid consuming "Delhi" inside the city name "New Delhi"
            pattern = re.compile(r"(?<!new\s)\bdelhi\b", re.IGNORECASE)
        else:
            pattern = re.compile(rf"\b{re.escape(key)}\b", re.IGNORECASE)
        match = pattern.search(text)
        if match:
            state = STATE_LOOKUP[key]
            remaining = (text[: match.start()] + " " + text[match.end() :]).strip()
            return remaining, state, True

    return text, "", False


def _extract_city(text: str) -> tuple[str, str, str]:
    """Extract and canonicalize known city (and its inferred state).

    Returns (remaining_text, canonical_city, inferred_state).
    """
    # Prefer exact segment match from the right
    parts = [p.strip() for p in text.split(",") if p.strip()]
    for idx in range(len(parts) - 1, -1, -1):
        candidate = parts[idx].strip(" .-").lower()
        if candidate in CITY_DIRECTORY:
            city, inferred_state = CITY_DIRECTORY[candidate]
            del parts[idx]
            return ", ".join(parts), city, inferred_state

    # Fallback: scan known city names anywhere in text (longest first)
    for key in CITY_KEYS_SORTED:
        pattern = re.compile(rf"\b{re.escape(key)}\b", re.IGNORECASE)
        match = pattern.search(text)
        if match:
            city, inferred_state = CITY_DIRECTORY[key]
            remaining = (text[: match.start()] + " " + text[match.end() :]).strip()
            return remaining, city, inferred_state

    return text, "", ""


def _validate_pin_state_consistency(pin_code: str, state: str) -> str | None:
    """Return a warning message if a PIN prefix disagrees with the parsed state."""
    if not pin_code or not state:
        return None
    prefix = pin_code[:2]
    allowed_states = PIN_PREFIX_STATES.get(prefix)
    if allowed_states and state not in allowed_states:
        expected = "/".join(sorted(allowed_states))
        return f"PIN/State mismatch: PIN {pin_code} maps to {expected}, found {state}"
    return None


def _split_street_and_locality(remaining: str) -> tuple[str, str]:
    """Split residual address text into street_line and locality."""
    parts = [p.strip(" ,;-") for p in remaining.split(",") if p.strip(" ,;-")]
    if not parts:
        return "", ""
    if len(parts) == 1:
        return parts[0], ""
    if len(parts) == 2:
        return parts[0], parts[1]
    return ", ".join(parts[:-1]), parts[-1]


def _compose_cleaned_address(result: AddressCleanupResult) -> str:
    """Build a standardized single-line formatted address."""
    segments = [
        result.street_line,
        result.landmark,
        result.locality,
        result.city,
    ]
    base = ", ".join(seg for seg in segments if seg)
    if result.state and result.state == result.city:
        # Avoid repeating identical city-state names like "Delhi, Delhi 110057"
        return f"{base} {result.pin_code}".strip() if result.pin_code else base
    tail_parts = [p for p in (result.state, result.pin_code) if p]
    tail = " ".join(tail_parts)
    if base and tail:
        return f"{base}, {tail}"
    return base or tail


def _compute_confidence(result: AddressCleanupResult) -> int:
    """Calculate a 0-100 confidence score based on completeness and issues."""
    score = 0
    if result.street_line:
        score += 20
    if result.locality:
        score += 10
    if result.city:
        score += 25
    if result.state:
        score += 15
    if result.pin_code:
        score += 30
    # Penalize each review issue
    score -= len(result.review_reasons) * 15
    return max(0, min(100, score))


def clean_address(raw_value: Any) -> AddressCleanupResult:
    """Clean, parse, and validate a single raw address safely.

    Never raises on malformed or missing inputs; instead logs/flags exceptions
    in ``review_reasons``.
    """
    try:
        # Handle pandas NA / None / non-string inputs safely
        if raw_value is None or (isinstance(raw_value, float) and pd.isna(raw_value)):
            return AddressCleanupResult(
                raw_address="",
                review_reasons=["Empty or missing address"],
                status="Needs Review",
                needs_review=True,
                confidence_score=0,
            )

        raw_str = str(raw_value)
        working = raw_str.strip()

        if not working:
            return AddressCleanupResult(
                raw_address=raw_str,
                review_reasons=["Empty or whitespace-only address"],
                status="Needs Review",
                needs_review=True,
                confidence_score=0,
            )

        if PLACEHOLDER_RE.search(working):
            return AddressCleanupResult(
                raw_address=raw_str,
                review_reasons=["Placeholder / non-address text"],
                status="Needs Review",
                needs_review=True,
                confidence_score=0,
            )

        result = AddressCleanupResult(raw_address=raw_str)
        issues: list[str] = []

        # Step 1: Normalize punctuation/whitespace and strip trailing country name
        working = _normalize_whitespace_and_punct(working)
        working = COUNTRY_SUFFIX_RE.sub("", working).strip(" ,;-")

        # Step 2: Expand abbreviations before splitting
        working = _expand_abbreviations(working)

        # Step 3: Extract PIN code
        working, pin_code, pin_issues = _extract_pin_code(working)
        result.pin_code = pin_code
        issues.extend(pin_issues)
        working = _normalize_whitespace_and_punct(working)

        # Step 4: Extract landmark
        working, landmark = _extract_landmark(working)
        result.landmark = _smart_title_case(landmark)
        working = _normalize_whitespace_and_punct(working)

        # Step 5: Extract state/UT
        working, state, _ = _extract_state(working)
        working = _normalize_whitespace_and_punct(working)

        # Step 6: Extract city (and infer state if state was missing)
        working, city, inferred_state = _extract_city(working)
        # City-states: if only the UT name appeared, treat it as both city and state
        if not city and state in {"Delhi", "Chandigarh", "Puducherry"}:
            city = state
            inferred_state = state
        result.city = city
        result.state = state or inferred_state
        working = _normalize_whitespace_and_punct(working)

        # Handle city/state conflict only if city implies a known different state
        # (e.g., "Mumbai, KA 400001" -> keep parsed state so PIN/State mismatch flags it)
        if not result.city:
            issues.append("City not recognized or missing")
        if not result.state:
            issues.append("State not recognized or missing")

        # Step 7: Cross-validate PIN prefix against state
        mismatch = _validate_pin_state_consistency(result.pin_code, result.state)
        if mismatch:
            issues.append(mismatch)
        elif result.city and inferred_state and state and inferred_state != state:
            issues.append(
                f"City/State mismatch: {result.city} belongs to {inferred_state}, found {state}"
            )

        # Step 8: Split residual text into street line and locality
        street_raw, locality_raw = _split_street_and_locality(working)
        result.street_line = _smart_title_case(street_raw)
        result.locality = _smart_title_case(locality_raw)

        if not result.street_line:
            issues.append("Missing street/building details")

        # Step 9: Compose final formatted address, flags, and confidence score
        result.review_reasons = issues
        result.needs_review = bool(issues)
        result.status = "Needs Review" if result.needs_review else "Resolved"
        result.cleaned_address = _compose_cleaned_address(result)
        result.confidence_score = _compute_confidence(result)
        return result

    except Exception as exc:  # Defensive per-row error boundary
        logger.exception("Unexpected error parsing address %r", raw_value)
        return AddressCleanupResult(
            raw_address=str(raw_value) if raw_value is not None else "",
            review_reasons=[f"Parser error: {type(exc).__name__}: {exc}"],
            status="Needs Review",
            needs_review=True,
            confidence_score=0,
        )


def clean_dataframe(
    df: pd.DataFrame,
    address_column: str = "raw_address",
) -> tuple[pd.DataFrame, dict[str, Any]]:
    """Clean all addresses in a DataFrame and return (cleaned_df, summary_stats)."""
    if address_column not in df.columns:
        available = ", ".join(str(c) for c in df.columns)
        raise KeyError(
            f"Address column '{address_column}' not found. Available columns: {available}"
        )

    parsed_rows = [clean_address(val).to_dict() for val in df[address_column]]
    parsed_df = pd.DataFrame(parsed_rows)

    # Preserve non-address metadata columns (e.g., record_id, customer_name)
    meta_cols = [c for c in df.columns if c != address_column]
    meta_df = df[meta_cols].reset_index(drop=True)
    combined_df = pd.concat([meta_df, parsed_df], axis=1)

    total = len(combined_df)
    resolved = int((combined_df["status"] == "Resolved").sum()) if total else 0
    needs_review = total - resolved
    resolution_rate = (resolved / total * 100.0) if total else 0.0

    # Aggregate issue breakdown counts
    issue_counts: dict[str, int] = {}
    for reasons_str in combined_df["review_reasons"]:
        if not reasons_str:
            continue
        for reason in str(reasons_str).split(";"):
            label = reason.strip()
            if label:
                # Bucket dynamic values (e.g. specific PIN strings) for clean reporting
                if label.startswith("Invalid PIN code length"):
                    bucket = "Invalid PIN code length"
                elif label.startswith("Invalid PIN code"):
                    bucket = "Invalid PIN code"
                elif label.startswith("PIN/State mismatch"):
                    bucket = "PIN/State mismatch"
                elif label.startswith("City/State mismatch"):
                    bucket = "City/State mismatch"
                elif label.startswith("Parser error"):
                    bucket = "Parser error"
                else:
                    bucket = label
                issue_counts[bucket] = issue_counts.get(bucket, 0) + 1

    # State-wise breakdown for resolved rows
    state_series = combined_df.loc[combined_df["state"] != "", "state"]
    state_counts = state_series.value_counts().to_dict()

    summary: dict[str, Any] = {
        "total_records": total,
        "resolved_count": resolved,
        "needs_review_count": needs_review,
        "resolution_rate_pct": round(resolution_rate, 1),
        "valid_pin_count": int((combined_df["pin_code"] != "").sum()) if total else 0,
        "avg_confidence_score": (
            round(float(combined_df["confidence_score"].mean()), 1) if total else 0.0
        ),
        "issue_breakdown": dict(
            sorted(issue_counts.items(), key=lambda kv: (-kv[1], kv[0]))
        ),
        "state_breakdown": dict(
            sorted(state_counts.items(), key=lambda kv: (-kv[1], kv[0]))
        ),
    }

    return combined_df, summary

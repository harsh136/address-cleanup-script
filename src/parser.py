import re
from dataclasses import asdict, dataclass, field

import pandas as pd

from .lookups import (
    ABBREVIATIONS,
    CITIES,
    EXCEL_ERRORS,
    KEEP_UPPER,
    PHONE_ONLY,
    PIN_PREFIX_MAP,
    PLACEHOLDERS,
    SCI_NUMBER,
    STATE_MAP,
)

LABELED_PIN_RE = re.compile(
    r"(?:pin(?:\s*code)?|postal(?:\s*code)?)\s*[:\-]?\s*(\d{3}[\s\-]?\d{3})(?!\d)",
    re.IGNORECASE,
)
PIN_RE = re.compile(r"(?<!\d)([1-9]\d{2}[\s\-]?\d{3})(?!\d)")
BAD_PIN_RE = re.compile(r"(?<!\d)(0{6}|\d{5}|\d{7,})(?!\d)")

ORDINAL_RE = re.compile(r"^(\d+)(St|Nd|Rd|Th)$")
UNIT_RE = re.compile(r"^\d+[A-Za-z]?([/\-][A-Za-z0-9]+)*$")
COUNTRY_RE = re.compile(r",?\s*\bindia\b\.?\s*$", re.IGNORECASE)
LANDMARK_START_RE = re.compile(
    r"^(?:near|opposite|opp\.?|behind|beside|next\s+to|adjacent\s+to)\s+",
    re.IGNORECASE,
)
PLACEHOLDER_RE = re.compile("|".join(PLACEHOLDERS), re.IGNORECASE)

STATES_BY_LEN = sorted(STATE_MAP.keys(), key=len, reverse=True)
CITIES_BY_LEN = sorted(CITIES.keys(), key=len, reverse=True)


@dataclass
class ParsedAddress:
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

    def to_row(self):
        row = asdict(self)
        row["needs_review"] = "Yes" if self.needs_review else "No"
        row["review_reasons"] = "; ".join(self.review_reasons)
        return row


def fix_casing(text):
    if not text:
        return ""

    out = []
    for token in text.split():
        m = re.match(r"^([^A-Za-z0-9]*)(.*?)([^A-Za-z0-9]*)$", token)
        if not m:
            out.append(token)
            continue
        prefix, core, suffix = m.groups()
        if not core:
            out.append(token)
        elif core.upper() in KEEP_UPPER:
            out.append(f"{prefix}{core.upper()}{suffix}")
        elif UNIT_RE.match(core) and any(ch.isdigit() for ch in core):
            # keeps codes like 12/B, B-204, 78-A uppercase
            out.append(f"{prefix}{core.upper()}{suffix}")
        elif len(core) == 1 and core.isalpha():
            out.append(f"{prefix}{core.upper()}{suffix}")
        else:
            titled = core.title()
            ord_m = ORDINAL_RE.match(titled)
            if ord_m:
                titled = f"{ord_m.group(1)}{ord_m.group(2).lower()}"
            out.append(f"{prefix}{titled}{suffix}")
    return " ".join(out)


def tidy_text(text):
    text = text.replace("\u00a0", " ").replace("\n", ", ").replace("\r", " ")
    text = text.replace(";", ", ")
    text = re.sub(r"\s+", " ", text)
    text = re.sub(r"\s*,\s*", ", ", text)
    text = re.sub(r"(,\s*){2,}", ", ", text)
    text = re.sub(r"\s*-\s*", "-", text)
    # restore spaces around state/PIN separator ("KA - 560") without touching "B-204"
    text = re.sub(r"\b([A-Za-z]{2,})\s*-\s*(\d{3})", r"\1 - \2", text)
    return text.strip(" ,;-")


def expand_abbrevs(text):
    for pattern, repl in ABBREVIATIONS:
        text = re.sub(pattern, repl, text, flags=re.IGNORECASE)
    return re.sub(r"\.{2,}", ".", text)


def pull_pin(text):
    labeled = LABELED_PIN_RE.search(text)
    if labeled:
        pin = re.sub(r"[\s\-]", "", labeled.group(1))
        rest = (text[: labeled.start()] + " " + text[labeled.end() :]).strip()
        if pin.startswith("0"):
            return rest, "", [f"Invalid PIN code '{pin}' (cannot start with 0)"]
        return rest, pin, []

    hits = list(PIN_RE.finditer(text))
    if hits:
        m = hits[-1]
        pin = re.sub(r"[\s\-]", "", m.group(1))
        rest = (text[: m.start()] + " " + text[m.end() :]).strip()
        return rest, pin, []

    bad = list(BAD_PIN_RE.finditer(text))
    if bad:
        m = bad[-1]
        val = m.group(1)
        rest = (text[: m.start()] + " " + text[m.end() :]).strip()
        if val == "000000" or val.startswith("0"):
            return rest, "", [f"Invalid PIN code '{val}'"]
        return rest, "", [f"Invalid PIN code length '{val}' ({len(val)} digits, expected 6)"]

    return text, "", ["Missing PIN code"]


def pull_landmark(text):
    parts = [p.strip() for p in text.split(",") if p.strip()]
    if len(parts) < 2:
        return text, ""

    keep, found = [], []
    for p in parts:
        if LANDMARK_START_RE.match(p):
            found.append(p.strip(" ,;-"))
        else:
            keep.append(p)
    return ", ".join(keep), ", ".join(found)


def pull_state(text):
    parts = [p.strip() for p in text.split(",") if p.strip()]
    for i in range(len(parts) - 1, max(-1, len(parts) - 3), -1):
        key = parts[i].strip(" .-").lower()
        if key in STATE_MAP:
            state = STATE_MAP[key]
            del parts[i]
            return ", ".join(parts), state

    for key in STATES_BY_LEN:
        if len(key) <= 2:
            pat = re.compile(rf"(?:,|\s)+\b{re.escape(key)}\b\.?\s*$", re.IGNORECASE)
        elif key == "delhi":
            # skip "Delhi" when it's part of "New Delhi"
            pat = re.compile(r"(?<!new\s)\bdelhi\b", re.IGNORECASE)
        else:
            pat = re.compile(rf"\b{re.escape(key)}\b", re.IGNORECASE)

        m = pat.search(text)
        if m:
            rest = (text[: m.start()] + " " + text[m.end() :]).strip()
            return rest, STATE_MAP[key]

    return text, ""


def pull_city(text):
    parts = [p.strip() for p in text.split(",") if p.strip()]
    for i in range(len(parts) - 1, -1, -1):
        key = parts[i].strip(" .-").lower()
        if key in CITIES:
            city, state = CITIES[key]
            del parts[i]
            return ", ".join(parts), city, state

    for key in CITIES_BY_LEN:
        pat = re.compile(rf"\b{re.escape(key)}\b", re.IGNORECASE)
        m = pat.search(text)
        if m:
            city, state = CITIES[key]
            rest = (text[: m.start()] + " " + text[m.end() :]).strip()
            return rest, city, state

    return text, "", ""


def check_pin_state(pin, state):
    if not pin or not state:
        return None
    expected = PIN_PREFIX_MAP.get(pin[:2])
    if expected and state not in expected:
        names = "/".join(sorted(expected))
        return f"PIN/State mismatch: PIN {pin} maps to {names}, found {state}"
    return None


def split_street_locality(text):
    parts = [p.strip(" ,;-") for p in text.split(",") if p.strip(" ,;-")]
    if not parts:
        return "", ""
    if len(parts) == 1:
        return parts[0], ""
    if len(parts) == 2:
        return parts[0], parts[1]
    return ", ".join(parts[:-1]), parts[-1]


def format_address(addr):
    parts = [addr.street_line, addr.landmark, addr.locality, addr.city]
    base = ", ".join(p for p in parts if p)
    if addr.state and addr.state == addr.city:
        # don't print "Delhi, Delhi 110057" or "Chandigarh, Chandigarh 160017"
        return f"{base} {addr.pin_code}".strip() if addr.pin_code else base

    tail = " ".join(p for p in (addr.state, addr.pin_code) if p)
    if base and tail:
        return f"{base}, {tail}"
    return base or tail


def score_address(addr):
    score = 0
    if addr.street_line:
        score += 20
    if addr.locality:
        score += 10
    if addr.city:
        score += 25
    if addr.state:
        score += 15
    if addr.pin_code:
        score += 30
    score -= len(addr.review_reasons) * 15
    return max(0, min(100, score))


def clean_address(raw):
    try:
        if raw is None or (isinstance(raw, float) and pd.isna(raw)):
            return ParsedAddress(raw_address="", review_reasons=["Empty or missing address"])

        raw_str = str(raw)
        text = raw_str.strip()
        if not text:
            return ParsedAddress(raw_address=raw_str, review_reasons=["Empty or whitespace-only address"])
        if EXCEL_ERRORS.match(text):
            return ParsedAddress(raw_address=raw_str, review_reasons=[f"Excel error value ({text})"])
        if SCI_NUMBER.match(text):
            return ParsedAddress(raw_address=raw_str, review_reasons=["Numeric/scientific notation instead of address"])
        if PHONE_ONLY.match(text):
            return ParsedAddress(raw_address=raw_str, review_reasons=["Phone number instead of address"])
        if PLACEHOLDER_RE.search(text):
            return ParsedAddress(raw_address=raw_str, review_reasons=["Placeholder text"])

        addr = ParsedAddress(raw_address=raw_str)
        issues = []

        text = tidy_text(text)
        text = COUNTRY_RE.sub("", text).strip(" ,;-")
        text = expand_abbrevs(text)

        text, pin, pin_issues = pull_pin(text)
        addr.pin_code = pin
        issues.extend(pin_issues)
        text = tidy_text(text)

        text, landmark = pull_landmark(text)
        addr.landmark = fix_casing(landmark)
        text = tidy_text(text)

        text, state = pull_state(text)
        text = tidy_text(text)

        text, city, inferred_state = pull_city(text)
        if not city and state in {"Delhi", "Chandigarh", "Puducherry"}:
            city = state
            inferred_state = state

        addr.city = city
        addr.state = state or inferred_state
        text = tidy_text(text)

        if not addr.city:
            issues.append("City not recognized or missing")
        if not addr.state:
            issues.append("State not recognized or missing")

        mismatch = check_pin_state(addr.pin_code, addr.state)
        if mismatch:
            issues.append(mismatch)
        elif addr.city and inferred_state and state and inferred_state != state:
            issues.append(f"City/State mismatch: {addr.city} is in {inferred_state}, found {state}")

        street, locality = split_street_locality(text)
        addr.street_line = fix_casing(street)
        addr.locality = fix_casing(locality)
        if not addr.street_line:
            issues.append("Missing street/building details")

        addr.review_reasons = issues
        addr.needs_review = bool(issues)
        addr.status = "Needs Review" if addr.needs_review else "Resolved"
        addr.cleaned_address = format_address(addr)
        addr.confidence_score = score_address(addr)
        return addr

    except Exception as exc:
        return ParsedAddress(
            raw_address=str(raw) if raw is not None else "",
            review_reasons=[f"Parse error: {type(exc).__name__}: {exc}"],
        )


def _bucket_reason(reason):
    for prefix in (
        "Invalid PIN code length",
        "Invalid PIN code",
        "PIN/State mismatch",
        "City/State mismatch",
        "Excel error value",
        "Parse error",
    ):
        if reason.startswith(prefix):
            return prefix
    return reason


def clean_dataframe(df, address_column="raw_address"):
    if address_column not in df.columns:
        cols = ", ".join(str(c) for c in df.columns)
        raise KeyError(f"Column '{address_column}' not found. Available: {cols}")

    parsed = pd.DataFrame([clean_address(v).to_row() for v in df[address_column]])
    other_cols = [c for c in df.columns if c != address_column]
    # TODO: duplicate order/address rows aren't deduplicated yet
    result_df = pd.concat([df[other_cols].reset_index(drop=True), parsed], axis=1)

    total = len(result_df)
    resolved = int((result_df["status"] == "Resolved").sum()) if total else 0
    needs_review = total - resolved

    issue_counts = {}
    for cell in result_df["review_reasons"]:
        if not cell:
            continue
        for part in str(cell).split(";"):
            label = part.strip()
            if label:
                bucket = _bucket_reason(label)
                issue_counts[bucket] = issue_counts.get(bucket, 0) + 1

    state_counts = result_df.loc[result_df["state"] != "", "state"].value_counts().to_dict()

    summary = {
        "total_records": total,
        "resolved_count": resolved,
        "needs_review_count": needs_review,
        "resolution_rate_pct": round((resolved / total * 100) if total else 0.0, 1),
        "valid_pin_count": int((result_df["pin_code"] != "").sum()) if total else 0,
        "avg_confidence_score": round(float(result_df["confidence_score"].mean()), 1) if total else 0.0,
        "issue_breakdown": dict(sorted(issue_counts.items(), key=lambda kv: (-kv[1], kv[0]))),
        "state_breakdown": dict(sorted(state_counts.items(), key=lambda kv: (-kv[1], kv[0]))),
    }
    return result_df, summary

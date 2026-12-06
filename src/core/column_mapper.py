"""Automatic and manual column mapping for spreadsheet headers."""

from __future__ import annotations

import re
from dataclasses import dataclass

_SPACE_RE = re.compile(r"[\s_\-]+")


def _normalize_header(header: str) -> str:
    return _SPACE_RE.sub(" ", header.strip().lower()).strip()


# Ordered from highest specificity to lowest specificity
_COMPANY_EXACT: dict[str, int] = {
    "company name": 100,
    "business name": 98,
    "company": 95,
    "organization name": 92,
    "organization": 90,
    "organisation name": 92,
    "organisation": 90,
    "firm name": 88,
    "firm": 85,
    "client name": 82,
    "account name": 80,
    "lead name": 78,
    "business": 75,
    "name": 55,
}

_PHONE_EXACT: dict[str, int] = {
    "phone": 100,
    "phone number": 100,
    "phone numbers": 99,
    "mobile": 98,
    "mobile number": 98,
    "mobile numbers": 97,
    "cell": 95,
    "cellphone": 95,
    "cell phone": 95,
    "contact number": 92,
    "contact numbers": 91,
    "telephone": 90,
    "tel": 88,
    "contact": 80,
    "phone no": 96,
    "mobile no": 95,
    "primary phone": 94,
}

_WHATSAPP_EXACT: dict[str, int] = {
    "whatsapp": 100,
    "whatsapp number": 100,
    "whatsapp numbers": 99,
    "whatsapp no": 98,
    "whats app": 97,
    "whats app number": 97,
    "whatsapp phone": 96,
    "wa": 90,
    "wa number": 92,
    "wa no": 91,
}


@dataclass(frozen=True)
class ColumnMapping:
    """Selected source column indices (or None if unmapped) for the three target fields."""

    company_col: int | None
    phone_col: int | None
    whatsapp_col: int | None

    @property
    def is_valid(self) -> bool:
        """At minimum a company column and one contact column should be mapped."""
        return self.company_col is not None and (
            self.phone_col is not None or self.whatsapp_col is not None
        )


def _score_company(norm: str) -> int:
    if not norm:
        return 0
    if norm in _COMPANY_EXACT:
        return _COMPANY_EXACT[norm]
    if "company" in norm:
        return 85
    if "business" in norm and "address" not in norm and "summary" not in norm:
        return 75
    if "organization" in norm or "organisation" in norm or "firm" in norm:
        return 70
    return 0


def _score_whatsapp(norm: str) -> int:
    if not norm:
        return 0
    if norm in _WHATSAPP_EXACT:
        return _WHATSAPP_EXACT[norm]
    if "whatsapp" in norm or "whats app" in norm:
        return 90
    if re.search(r"\bwa\b", norm):
        return 75
    return 0


def _score_phone(norm: str) -> int:
    if not norm:
        return 0
    # Never let a WhatsApp column be mistaken for the Phone column
    if "whatsapp" in norm or "whats app" in norm or re.search(r"\bwa\b", norm):
        return 0
    if norm in _PHONE_EXACT:
        return _PHONE_EXACT[norm]
    if "mobile" in norm or "cell" in norm:
        return 85
    if "phone" in norm or "tel" in norm:
        return 82
    if "contact" in norm and "email" not in norm and "person" not in norm:
        return 65
    return 0


def detect_columns(headers: list[str]) -> ColumnMapping:
    """Automatically detect Company Name, Phone, and WhatsApp column indices."""
    normalized = [_normalize_header(h) for h in headers]

    candidates: list[tuple[int, str, int]] = []
    for idx, norm in enumerate(normalized):
        c_score = _score_company(norm)
        if c_score > 0:
            candidates.append((c_score, "company", idx))
        p_score = _score_phone(norm)
        if p_score > 0:
            candidates.append((p_score, "phone", idx))
        w_score = _score_whatsapp(norm)
        if w_score > 0:
            candidates.append((w_score, "whatsapp", idx))

    # Assign greedily by highest confidence so each column maps to at most one role
    candidates.sort(key=lambda item: item[0], reverse=True)
    assigned: dict[str, int] = {}
    used_indices: set[int] = set()

    for _, role, idx in candidates:
        if role in assigned or idx in used_indices:
            continue
        assigned[role] = idx
        used_indices.add(idx)

    return ColumnMapping(
        company_col=assigned.get("company"),
        phone_col=assigned.get("phone"),
        whatsapp_col=assigned.get("whatsapp"),
    )

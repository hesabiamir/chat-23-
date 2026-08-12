from __future__ import annotations

import re
import unicodedata
from difflib import SequenceMatcher
from typing import Callable

_PERSIAN_DIGITS = str.maketrans('۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩', '01234567890123456789')
_STOPWORDS = {
    'از','به','در','با','برای','و','یا','که','را','این','آن','اون','یک','یه','چی','چه','چطور','چگونه',
    'کدام','است','هست','هستم','هستند','بود','شد','شود','می','من','شما','ما','لطفا','لطفاً','درباره','مورد',
    'بگو','بده','کن','کرد','آیا','روی','تا','هم','لطفاً','لطفا','رو','برام','میخوام','می‌خوام'
}
_ATTRIBUTE_LABELS = {
    'طول','عرض','ارتفاع','وزن','ظرفیت','حداکثر وزن','حداقل وزن','تعداد','قطر','ضخامت','نرخ','مبلغ','هزینه',
    'زمان','مدت','مقصد','مبدا','مبدأ','واحد','توضیح','شرط','تبصره','استثنا'
}
_DIMENSION_TERMS = {'ابعاد','طول','عرض','ارتفاع','اندازه','سایز','متر','سانتی متر','سانتیمتر','cm','mm'}


def _norm(value: str) -> str:
    text = unicodedata.normalize('NFKC', str(value or '')).lower().translate(_PERSIAN_DIGITS)
    text = text.replace('\u200c', ' ').replace('ي','ی').replace('ك','ک')
    text = re.sub(r'[\u064b-\u065f\u0670\u06d6-\u06ed]', '', text)
    text = re.sub(r'[^\w\u0600-\u06ff]+', ' ', text)
    return re.sub(r'\s+', ' ', text).strip()


def _tokens(value: str) -> list[str]:
    return [token for token in _norm(value).split() if len(token) >= 2 and token not in _STOPWORDS]


def _label_of(line: str) -> str:
    match = re.match(r'^\s*([^:：]{1,70})[:：]', line.strip())
    return _norm(match.group(1)) if match else ''


def _is_heading(line: str) -> bool:
    clean = line.strip(' \t-*•–—')
    if not clean or len(clean) > 150:
        return False
    label = _label_of(clean)
    if label in _ATTRIBUTE_LABELS:
        return False
    if clean.endswith((':', '：')):
        return True
    if re.match(r'^(?:#{1,6}\s+|(?:بخش|فصل|موضوع|عنوان|ماده|سؤال|سوال)\s+|(?:\d+|[۰-۹]+)[\).\-:]\s+)', clean):
        return True
    # Inline labels such as "ابعاد نیسان: ۲۲۰ × ۱۶۰" are self-contained sections.
    if label and len(label.split()) <= 8 and any(key in label for key in ('ابعاد','نیسان','پیکان','خاور','اریسان','وانت','کنسلی','توقف','انحراف','ظرفیت')):
        return True
    return False


def _split_long_section(section: str, max_len: int = 1700) -> list[str]:
    section = section.strip()
    if len(section) <= max_len:
        return [section] if section else []
    lines = [line.strip() for line in section.splitlines() if line.strip()]
    heading = lines[0] if lines and _is_heading(lines[0]) else ''
    body = '\n'.join(lines[1:] if heading else lines)
    sentences = [x.strip() for x in re.split(r'(?<=[.!؟!؛])\s+|\n+', body) if x.strip()]
    out: list[str] = []
    current = heading
    for sentence in sentences:
        candidate = f'{current}\n{sentence}'.strip() if current else sentence
        if current and len(candidate) > max_len:
            out.append(current.strip())
            current = f'{heading}\n{sentence}'.strip() if heading else sentence
        else:
            current = candidate
    if current.strip():
        out.append(current.strip())
    return out


def split_logical_sections(text: str) -> list[str]:
    """Split a long training message into topic sections while keeping label/value rows together."""
    raw = re.sub(r'\r\n?', '\n', str(text or '')).strip()
    if not raw:
        return []
    lines = raw.split('\n')
    sections: list[str] = []
    current: list[str] = []
    has_heading = False

    def flush() -> None:
        nonlocal current, has_heading
        value = '\n'.join(x for x in current if x.strip()).strip()
        if value:
            sections.extend(_split_long_section(value))
        current = []
        has_heading = False

    for raw_line in lines:
        line = raw_line.strip()
        if not line:
            if current and not has_heading:
                flush()
            continue
        heading = _is_heading(line)
        label = _label_of(line)
        # Attribute rows belong to their current topic, e.g. طول/عرض/ارتفاع under ابعاد نیسان.
        if label in _ATTRIBUTE_LABELS and current:
            current.append(line)
            continue
        if heading:
            # A self-contained inline heading starts a new section; a bare heading owns following rows.
            if current:
                flush()
            current = [line]
            has_heading = line.endswith((':','：')) and not re.search(r'[:：]\s*\S+', line)
            if not has_heading and re.search(r'[:：]\s*\S+', line):
                flush()
            continue
        current.append(line)
    flush()

    # Never leave a bare label as a standalone candidate; attach the following block.
    merged: list[str] = []
    idx = 0
    while idx < len(sections):
        value = sections[idx].strip()
        if value.endswith((':','：')) and idx + 1 < len(sections):
            value = f'{value}\n{sections[idx+1].strip()}'.strip()
            idx += 1
        merged.append(value)
        idx += 1
    return [x for x in merged if x]


def _local_score(question: str, section: str) -> float:
    q_tokens = _tokens(question)
    s_tokens = _tokens(section)
    if not q_tokens or not s_tokens:
        return 0.0
    s_set = set(s_tokens)
    exact = sum(1 for token in q_tokens if token in s_set) / len(q_tokens)
    fuzzy_total = 0.0
    for token in q_tokens:
        if token in s_set:
            fuzzy_total += 1.0
            continue
        best = 0.0
        for candidate in s_tokens:
            if abs(len(token) - len(candidate)) > 4:
                continue
            best = max(best, SequenceMatcher(None, token, candidate).ratio())
        if best >= 0.70:
            fuzzy_total += best * 0.78
    fuzzy = fuzzy_total / len(q_tokens)
    q_norm = _norm(question)
    s_norm = _norm(section)
    phrase = 0.18 if len(q_norm) >= 5 and q_norm in s_norm else 0.0
    first = section.splitlines()[0] if section.splitlines() else section
    heading_tokens = set(_tokens(first))
    heading_overlap = sum(1 for token in q_tokens if token in heading_tokens) / len(q_tokens)
    score = exact * 0.48 + fuzzy * 0.30 + heading_overlap * 0.20 + phrase
    if 'ابعاد' in q_norm or any(term in q_norm for term in ('طول','عرض','ارتفاع','اندازه','سایز')):
        if any(term in s_norm for term in _DIMENSION_TERMS):
            score += 0.18
        if re.search(r'\b\d+(?:[.,]\d+)?\s*(?:x|×|در|متر|سانتی|سانت|cm|mm)', s_norm):
            score += 0.10
    return min(1.5, score)


def _has_specific_subject(question: str) -> bool:
    q = _norm(question)
    return any(subject in q for subject in ('نیسان','پیکان','خاور','اریسان','آریسان','وانت','کفی دار','کفی‌دار'))


def focus_relevant_excerpt(
    question: str,
    text: str,
    *,
    max_chars: int = 2200,
    max_sections: int = 3,
    score_fn: Callable[[str, str], float] | None = None,
) -> str:
    """Return only the most relevant complete subsection(s) of a long source message.

    The function is extractive: it never invents values. It is intentionally able to
    return more than one subsection for broad questions while keeping entity-specific
    questions tightly focused.
    """
    source = str(text or '').strip()
    if not source:
        return ''
    sections = split_logical_sections(source)
    if not sections:
        return source[:max_chars].strip()
    scorer = score_fn or _local_score
    scored: list[tuple[float, int, str]] = []
    for idx, section in enumerate(sections):
        local = _local_score(question, section)
        try:
            external = float(scorer(question, section)) if score_fn else local
        except Exception:
            external = local
        score = max(local, external)
        # Prefer complete evidence carrying a value over a label-only fragment.
        if section.rstrip().endswith((':','：')):
            score *= 0.45
        if re.search(r'\d|[۰-۹]', section):
            score += 0.025
        scored.append((score, idx, section))
    scored.sort(key=lambda item: (-item[0], item[1]))
    if not scored:
        return source[:max_chars].strip()

    best_score = scored[0][0]
    subject_specific = _has_specific_subject(question)
    threshold = max(0.10, best_score * (0.68 if subject_specific else 0.58))
    chosen: list[tuple[int, str]] = []
    for score, idx, section in scored:
        if len(chosen) >= max_sections:
            break
        if chosen and score < threshold:
            continue
        if not chosen or score >= threshold:
            chosen.append((idx, section))
        if subject_specific and chosen and score < best_score * 0.82:
            break

    if not chosen:
        chosen = [(scored[0][1], scored[0][2])]
    # Preserve source order when more than one equally relevant subsection is needed.
    chosen.sort(key=lambda item: item[0])
    output: list[str] = []
    used = 0
    for _idx, section in chosen:
        if not section.strip():
            continue
        candidate = section.strip()
        projected = used + (2 if output else 0) + len(candidate)
        if output and projected > max_chars:
            break
        if not output and len(candidate) > max_chars:
            candidate = candidate[:max_chars].rsplit(' ',1)[0].rstrip()
        output.append(candidate)
        used += len(candidate) + (2 if output else 0)
    result = '\n\n'.join(output).strip()
    if result.endswith((':','：')):
        # A dangling label is worse than a slightly broader complete excerpt.
        first_idx = chosen[0][0]
        if first_idx + 1 < len(sections):
            tail = sections[first_idx + 1].strip()
            if tail:
                result = f'{result}\n{tail}'.strip()[:max_chars]
    return result or source[:max_chars].strip()


def has_dangling_label(text: str) -> bool:
    value = str(text or '').rstrip()
    if not value:
        return True
    return value.endswith((':','：','،',',','-','—'))

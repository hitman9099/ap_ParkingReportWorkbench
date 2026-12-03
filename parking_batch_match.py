"""Match a parking list against an account catalog without using the network."""

import re
from collections import defaultdict
from collections.abc import Mapping
from dataclasses import dataclass
from unicodedata import normalize


DISTRICT_PREFIXES = ("北京市通州区", "通州区", "北京市")
NUMBERED_PARK_NOTE = re.compile(r"(.+\d+号停车场)\(([^()]+)\)")
PARK_SCOPE_NOTE = re.compile(r"[0-9东西南北]|[一二三四五六七八九十甲乙丙丁]+[号期区栋座]|内侧|外侧|入口|出口|地上|地下")
SCOPED_PART = re.compile(r"[东西南北内外](?=侧|门|岸|角)|\d+(?=号)")
SEARCH_HINTS = (
    ("北街建行", ("北街建行", "建行门前")),
    ("方恒东景", ("方恒东景",)),
    ("西门绿洲", ("西门绿洲", "绿洲")),
    ("小稿村", ("小稿村", "月昇")),
    ("梨花园北", ("梨花园北", "梨花园")),
    ("群芳三园", ("群芳三园", "群芳三园西")),
    ("首通云景", ("云景东路", "首通云景")),
    ("清水湾", ("清水湾",)),
    ("首通惠民", ("首通惠民", "潞苑南大街")),
    ("东都国际", ("东都国际",)),
    ("通大家园", ("通大家园",)),
    ("会议中心", ("会议中心",)),
    ("运河商务区", ("运河商务区", "运商")),
    ("运商", ("运商", "运河商务区")),
)


@dataclass(frozen=True)
class NameKeys:
    exact: str
    without_suffix: str
    keyword: str
    note: str


def _keys(name):
    compact = re.sub(r"\s+", "", normalize("NFKC", name))
    base = compact
    note = ""
    annotation = NUMBERED_PARK_NOTE.fullmatch(compact)
    if annotation and not PARK_SCOPE_NOTE.search(annotation[2]):
        base, note = annotation.groups()
    without_suffix = base.removesuffix("停车场")
    keyword = without_suffix
    for prefix in DISTRICT_PREFIXES:
        shortened = keyword.removeprefix(prefix)
        if shortened != keyword and shortened:
            keyword = shortened
            break
    return NameKeys(compact.casefold(), without_suffix, keyword, note.casefold())


def _text(value):
    return str(value).strip() if value is not None else ""


def search_keywords(name):
    """Use up to two distinct search terms without treating a partial hit as a match."""
    base = _keys(name).keyword
    for landmark, terms in SEARCH_HINTS:
        if landmark in base:
            return terms
    short = re.sub(r"(?:路外|路内|路侧|(?:小区)?底商|停车项目|项目)$", "", base)
    simpler = re.sub(r"(?:[东西南北](?:侧|门|岸|角)?|\d+号)$", "", short)
    terms = dict.fromkeys(term for term in (short, simpler) if len(term) >= 3)
    return tuple(terms)[:2] or (base or name,)


def conflicting_scope(source, candidate):
    left, right = (_keys(name).keyword.casefold() for name in (source, candidate))
    return left != right and SCOPED_PART.sub("*", left) == SCOPED_PART.sub("*", right)


def match_catalog(names, catalog):
    """Return an ordered manifest for a catalog of name/code mappings or pairs.

    Pass None when the account catalog has not yet been checked. A supplied
    catalog is assumed to cover the account scope available to the caller.
    """
    by_exact = defaultdict(list)
    by_keyword = defaultdict(list)
    seen_entries = set()
    for item in catalog or ():
        if isinstance(item, Mapping):
            name = _text(item.get("name", item.get("project_name")))
            code = _text(item.get("code", item.get("project_code")))
        else:
            name, code = map(_text, item)
        if not name:
            continue
        keys = _keys(name)
        identity = (keys.exact, code)
        if identity in seen_entries:
            continue
        seen_entries.add(identity)
        by_exact[keys.exact].append((name, code, keys))
        if keys.keyword:
            by_keyword[keys.keyword.casefold()].append((name, code, keys))

    manifest = []
    claims = defaultdict(list)
    for source in names:
        name = _text(source)
        keys = _keys(name)
        row = {
            "source_name": name,
            "matched_name": "",
            "project_code": "",
            "match_method": "",
            "query": keys.keyword or name,
            "state": "missing",
            "note": "目录未找到可唯一确认的停车场。",
        }
        manifest.append(row)
        if not name:
            row["note"] = "名单缺少停车场名称。"
            continue
        if catalog is None:
            row.update(state="unattempted", note="尚未读取账号项目目录，搜索词供后续查询。")
            continue

        candidates = by_exact.get(keys.exact, [])
        if candidates:
            row["query"] = name
        else:
            candidates = [
                entry for entry in by_keyword.get(keys.keyword.casefold(), [])
                if not keys.note or not entry[2].note or keys.note == entry[2].note
            ]
        if len(candidates) > 1:
            row.update(state="ambiguous", note=f"目录有 {len(candidates)} 个候选项目，需核对项目编码。")
            row["candidate_projects"] = [(park, code) for park, code, _ in candidates]
            continue
        if not candidates:
            continue

        matched_name, code, matched_keys = candidates[0]
        if name == matched_name:
            method, priority = "exact", 0
        elif keys.exact == matched_keys.exact:
            method, priority = "normalized", 1
        elif keys.without_suffix.casefold() == matched_keys.without_suffix.casefold():
            method, priority = "suffix", 2
            row["query"] = keys.without_suffix
        else:
            method, priority = "keyword", 2
        row.update(matched_name=matched_name, project_code=code, match_method=method, state="matched", note="")
        identity = ("code", code) if code else ("name", matched_keys.exact)
        claims[identity].append((priority, row))

    for competing in claims.values():
        if len(competing) == 1:
            continue
        best = min(priority for priority, _ in competing)
        shared_best = sum(priority == best for priority, _ in competing) > 1
        for priority, row in competing:
            if shared_best or priority != best:
                row["candidate_projects"] = [(row["matched_name"], row["project_code"])]
                row.update(
                    matched_name="", project_code="", match_method="", state="ambiguous",
                    note="名单中多个名称指向同一平台项目，需确认对应关系。",
                )
    return manifest

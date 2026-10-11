"""원가통계비목(7자리)을 결정한다.

설명서에는 목코드가 `210-01` 처럼 5자리까지만 적혀 있고, K-에듀파인은 7자리를 쓴다.
2026년 확정 다운로드 파일과 대조해 **앞 5자리가 그대로 일치**함을 확인했다(대조 가능한 7건 전부).

    일반수용비(210-01)  →  2100143
    강사수당(210-06)    →  2100605
    시설임차료(210-07)  →  2100702
    사업추진경비(230-02) →  2300201
    연구용역비(260-01)  →  2600101

2.18.0 부터 학습 자료를 프로그램이 **미리 배워 들고 있다**(`bimok_data.py`, 내장 사전).
담당자가 확정본을 넣지 않아도 비목이 채워진다. 넣으면 그만큼 더 배운다.

채우는 순서는 근거가 강한 것부터다. 하나로 좁혀지지 않으면 추측하지 않고 빈칸으로 둔다.

    1. 경로 사전   사업 > … > 항목 경로가 같은 기록 (조상 3단까지, 띄어쓰기 무시)
    2. 어간       '협의회비'='협의회', '시설임차'='시설임차료' 처럼 끝 글자만 다른 이름
    3. 문맥       같은 항목명 중 조상(사업명 등)이 겹치는 기록만
    4. 수당 종류   '○○수당 > 기본' 의 ○○ 에 든 낱말. 자료에서 예외가 0 인 낱말만
    5. 낱말 규칙   '협의회' '용역' 처럼 자료에서 예외가 0 인 낱말만

이름 하나만 같은 기록으로 채우는 단계는 **쓰지 않는다.** 사업을 하나씩 가리고 맞혀 보니
정확도가 90% 였다(2026-10-11, 1,198줄). '인건비' 같은 이름은 사업마다 비목이 다르다.
"""

from __future__ import annotations

import re
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from typing import Optional, Sequence

from openpyxl import load_workbook

from edufine_form import FormRow, read_form

BRACKET = re.compile(r"^\[(\d{7})\]\s*(.*)$")
MARKER = re.compile(r"^\s*(?:\(?[0-9]+\)?[.)]|\(?[가-힣]\)?[.)])\s*")
SPACING = re.compile(r"[\s·․ㆍ∙・_]")
NOTE = re.compile(r"※.*$")
STEM = re.compile(r"(보전금|비|료)$")
# '○○수당 > 기본' 의 ○○ 로 가를 수 있는지 자료에서 따져 볼 낱말들.
ALLOWANCE_WORDS = ("강사", "심사", "검토", "컨설팅", "참석", "위원", "자문", "평가", "개발")
ALLOWANCE_LEAVES = ("기본", "초과", "추가")
# 항목명이 이 말로 끝나면 비목이 정해지는지 자료에서 따져 볼 낱말들. (정규식, 화면에 보일 이름)
# 끝말로 보는 이유: 우리말 복합명사는 끝이 머리말이다. '…용역시도분담금'은 용역이 아니라
# 분담금(3300901)이다. 낱말이 어디든 들기만 하면 맞추던 초안은 이 한 줄 때문에 용역 규칙
# 전체를 잃었다. 끝 글자 아무것이나 규칙으로 삼는 방식은 가려 맞히기에서 88%라 쓰지 않는다.
KEYWORDS = ((r"협의회(비)?$", "협의회"), (r"연구용역(비)?$", "연구용역"), (r"(?<!연구)용역(비|료)?$", "용역"))
RULE_SUPPORT = 3            # 규칙으로 쓰려면 자료에 적어도 이만큼 있어야 한다


def normalise(name: str) -> str:
    """'(1) 운영용품' '가) 운영용품' → '운영용품'"""
    cleaned = name.strip()
    previous = None
    while cleaned != previous:
        previous = cleaned
        cleaned = MARKER.sub("", cleaned).strip()
    return cleaned


def squeeze(name: str) -> str:
    """비교용 이름. 번호·띄어쓰기·가운뎃점·'※ 비고'를 지운다.

    설명서는 '교육과정 전문성 신장 워크숍', K-에듀파인은 '교육과정전문성신장워크숍'으로
    적는다. 띄어쓰기 때문에 열쇠가 어긋나면 같은 사업의 작년 기록을 두고도 못 찾는다.
    '수업혁신 연수 ※ 중복 사업으로 미편성' 의 비고도 이름이 아니다.
    """
    return SPACING.sub("", normalise(NOTE.sub("", name or "")))


def stem(name: str) -> str:
    """'협의회비' → '협의회', '시설임차료' → '시설임차'. 두 글자 이하는 그대로."""
    return STEM.sub("", name) if len(name) > 2 else name


def _is_request_form(path: str) -> bool:
    """세출예산요구내역 서식인지. 첫 행에 '레벨'이 있으면 그쪽이다."""
    book = load_workbook(path, data_only=True, read_only=True)
    try:
        sheet = book.active
        head = "".join(str(sheet.cell(1, column).value or "") for column in range(1, 8))
    finally:
        book.close()          # read_only 로 연 통합문서는 닫아야 윈도우에서 파일이 풀린다
    return "레벨" in head


def _execution_header(path: str) -> Optional[tuple[int, dict]]:
    """집행 구조 조회 서식이면 (머리글 행 번호, {열 이름: 열 번호}). 아니면 None.

    `집행예산구분 / 단위업무 / 사업항목명1~6 / … / 원가통계비목코드 / 원가통계비목`.
    머리글이 1행이 아니라 3행쯤에 있고, 계층이 들여쓰기가 아니라 열로 나뉜다.
    """
    book = load_workbook(path, data_only=True, read_only=True)
    try:
        sheet = book.active
        for number, row in enumerate(sheet.iter_rows(max_row=10, values_only=True), start=1):
            cells = [str(value).strip() if value is not None else "" for value in row]
            if "원가통계비목코드" in cells and any(cell.startswith("사업항목명") for cell in cells):
                return number, {cell: index for index, cell in enumerate(cells) if cell}
    finally:
        book.close()
    return None


def _read_execution_sheet(path: str, header: tuple[int, dict]) -> list[FormRow]:
    """집행 구조 조회 서식. 열로 나뉜 사업항목명을 들여쓰기 계층으로 바꿔 읽는다."""
    head_row, columns = header
    levels = sorted((name for name in columns if name.startswith("사업항목명")),
                    key=lambda name: int(re.sub(r"\D", "", name) or 0))
    book = load_workbook(path, data_only=True, read_only=True)
    rows = []
    try:
        for number, row in enumerate(book.active.iter_rows(min_row=head_row + 1, values_only=True),
                                     start=head_row + 1):
            def cell(name: str) -> str:
                index = columns.get(name)
                value = row[index] if index is not None and index < len(row) else None
                return str(value).strip() if value is not None else ""

            path_names = [cell(name) for name in levels if cell(name)]
            if not path_names:
                continue
            code = cell("원가통계비목코드")
            rows.append(FormRow(
                row=number, level=len(path_names), sequence=None, name=path_names[-1],
                indent=(len(path_names) - 1) * 2,
                code=code if re.fullmatch(r"\d{7}", code) else "",
                bimok_name=cell("원가통계비목"), detail="", basis=""))
    finally:
        book.close()
    return rows


def _read_budget_sheet(path: str):
    """예산현액 조회 서식. 사업항목의 들여쓰기가 계층이고, 비목은 '[2100143] 일반수용비'."""
    sheet = load_workbook(path, data_only=True).active
    columns = {}
    for column in range(1, sheet.max_column + 1):
        label = str(sheet.cell(1, column).value or "").replace(" ", "")
        for key in ("사업항목", "원가통계비목", "산출기초"):
            if key in label and key not in columns:
                columns[key] = column
    if "사업항목" not in columns or "원가통계비목" not in columns:
        raise ValueError("K-에듀파인 세출예산요구내역·예산현액·집행 구조 조회 서식이 아닙니다.")

    rows = []
    for number in range(2, sheet.max_row + 1):
        name = sheet.cell(number, columns["사업항목"]).value
        if not isinstance(name, str) or not name.strip():
            continue
        found = BRACKET.match(str(sheet.cell(number, columns["원가통계비목"]).value or "").strip())
        rows.append(FormRow(
            row=number,
            level=None,
            sequence=None,
            name=name.strip(),
            indent=len(name) - len(name.lstrip()),
            code=found.group(1) if found else "",
            bimok_name=found.group(2).strip() if found else "",
            detail="",
            basis=str(sheet.cell(number, columns.get("산출기초", 0) or 1).value or "").strip()
            if "산출기초" in columns else "",
        ))
    return rows


def read_confirmed(path: str) -> list[FormRow]:
    """확정본 한 부를 서식에 맞게 읽는다. 세 서식을 받는다."""
    if _is_request_form(path):
        return read_form(path)
    header = _execution_header(path)
    if header:
        return _read_execution_sheet(path, header)
    return _read_budget_sheet(path)


def chains_of(rows: Sequence[FormRow]) -> list[tuple[int, tuple[str, ...]]]:
    """들여쓰기로 각 행의 (행 위치, 맨 위부터 이 행까지의 이름 경로)를 만든다."""
    out = []
    stack: list[tuple[int, str]] = []
    for index, row in enumerate(rows):
        if not row.name:
            continue
        while stack and stack[-1][0] >= row.indent:
            stack.pop()
        stack.append((row.indent, normalise(row.name)))
        out.append((index, tuple(name for _indent, name in stack)))
    return out


@dataclass
class Resolution:
    code: Optional[str]
    detail: Optional[str]
    source: str                       # 확정 근거
    candidates: list[str] = field(default_factory=list)
    inferred: bool = False            # 같은 사업의 기록이 아니라 규칙·다른 사업에서 미루어 정했다

    @property
    def settled(self) -> bool:
        return bool(self.code)


class PathIndex:
    """'사업 > … > 항목' 경로로 7자리를 찾는다. 열쇠는 띄어쓰기를 지운 이름.

    설명서의 산출내역 표에는 목코드가 없다. 항목명만으로는 '기본'(강사수당·심사수당·
    참석수당 아래에 다 있다)이나 '공립'(인건비·운영비 아래에 다 있다)이 갈리지 않는다.
    그래서 위 단계 이름을 함께 본다.
    """

    LAYERS = ("경로", "어간", "문맥", "어간 문맥", "수당 종류", "낱말 규칙")

    def __init__(self) -> None:
        self.keys: dict[int, dict[tuple, Counter]] = {n: defaultdict(Counter) for n in (2, 3, 4)}
        self.stem_keys: dict[int, dict[tuple, Counter]] = {n: defaultdict(Counter) for n in (2, 3, 4)}
        self.by_leaf: dict[str, list[tuple[tuple, str]]] = defaultdict(list)
        self.by_leaf_stem: dict[str, list[tuple[tuple, str]]] = defaultdict(list)
        self.rows = 0
        self._rules: Optional[tuple[dict, dict]] = None

    def add(self, chain: Sequence[str], code: str) -> None:
        names = tuple(squeeze(name) for name in chain if name and squeeze(name))
        if not names or not code:
            return
        stemmed = names[:-1] + (stem(names[-1]),)
        for n in (2, 3, 4):
            if len(names) >= n:
                self.keys[n][names[-n:]][code] += 1
                self.stem_keys[n][stemmed[-n:]][code] += 1
        self.by_leaf[names[-1]].append((names, code))
        self.by_leaf_stem[stemmed[-1]].append((names, code))
        self.rows += 1
        self._rules = None

    # ------------------------------------------------------------ 규칙
    def rules(self) -> tuple[dict, dict]:
        """자료에서 예외가 0 이고 RULE_SUPPORT 건 이상인 수당 낱말·항목 낱말만 규칙이 된다."""
        if self._rules is not None:
            return self._rules
        allowance: dict[str, str] = {}
        for word in ALLOWANCE_WORDS:
            counts = Counter(code for leaf in ALLOWANCE_LEAVES for names, code in self.by_leaf.get(leaf, [])
                             if len(names) > 1 and word in names[-2])
            if len(counts) == 1 and sum(counts.values()) >= RULE_SUPPORT:
                allowance[word] = next(iter(counts))
        keywords: dict[str, tuple[str, str]] = {}
        for pattern, label in KEYWORDS:
            counts = Counter(code for leaf, rows in self.by_leaf.items() if re.search(pattern, leaf)
                             for _names, code in rows)
            if len(counts) == 1 and sum(counts.values()) >= RULE_SUPPORT:
                keywords[pattern] = (next(iter(counts)), label)
        self._rules = (allowance, keywords)
        return self._rules

    # ------------------------------------------------------------ 찾기
    def resolve(self, chain: Sequence[str], prefix: str = "") -> tuple[Optional[str], str, list[str], bool]:
        """(코드, 단계, 후보, 같은 사업 근거인가). 못 정하면 코드 None.

        prefix 는 설명서에 적힌 목코드 5자리. 있으면 그 목코드의 코드만 본다.
        어느 단계에서든 후보가 둘 이상 나오면 거기서 멈춘다 — 더 넓은 열쇠로 내려가도
        후보는 줄지 않는다(넓은 열쇠는 좁은 열쇠의 기록을 다 포함한다).
        """
        names = tuple(squeeze(name) for name in chain if name and squeeze(name))
        if not names:
            return None, "", [], False
        for layer in self.LAYERS:
            counts = self._layer(layer, names)
            if counts is None:
                continue
            if prefix:
                counts = Counter({code: count for code, count in counts.items() if code.startswith(prefix)})
                if not counts:
                    continue
            if len(counts) == 1:
                code = next(iter(counts))
                return code, layer, [], self._same_project(names, code)
            return None, layer, sorted(counts), False
        return None, "", [], False

    def _layer(self, layer: str, names: tuple) -> Optional[Counter]:
        if layer in ("경로", "어간"):
            table = self.keys if layer == "경로" else self.stem_keys
            key = names if layer == "경로" else names[:-1] + (stem(names[-1]),)
            for n in (4, 3, 2):
                if len(key) >= n and key[-n:] in table[n]:
                    return table[n][key[-n:]]
            return None
        if layer in ("문맥", "어간 문맥"):
            rows = self.by_leaf.get(names[-1]) if layer == "문맥" else self.by_leaf_stem.get(stem(names[-1]))
            if not rows:
                return None
            for ancestor in reversed(names[:-1]):          # 가까운 조상부터
                counts = Counter(code for found, code in rows if ancestor in found[:-1])
                if counts:
                    return counts
            return None
        allowance, keywords = self.rules()
        if layer == "수당 종류":
            if len(names) < 2:
                return None
            leaf = re.sub(r"수당$", "", names[-1])
            text = names[-2] if leaf in ALLOWANCE_LEAVES else (names[-1] if names[-1].endswith("수당") else "")
            hits = {code for word, code in allowance.items() if text and word in text}
            return Counter(hits) if len(hits) == 1 else None
        if layer == "낱말 규칙":
            for pattern, (code, _label) in keywords.items():
                if re.search(pattern, names[-1]):
                    return Counter({code: 1})
            return None
        return None

    def _same_project(self, names: tuple, code: str) -> bool:
        """같은 항목명·같은 코드의 기록이 이 줄과 조상(사업명 등)을 공유하는가."""
        ancestors = set(names[:-1])
        return any(code == found_code and ancestors & set(found[:-1])
                   for found, found_code in self.by_leaf.get(names[-1], []))


class BimokResolver:
    """확정본에서 통계목 2자리와 상세내역을 배운다.

    비목 7자리는 두 곳이 반씩 만든다.

        한글 설명서            확정본(내장 사전 + 넣은 엑셀)
        일반수용비(210-01)  +  ...43        →  2100143
           앞 5자리             뒤 2자리

    앞 5자리는 한글에 적혀 있다(없는 서식도 있다). 뒤 2자리는 한글에 없으므로 배운다.
    """

    def __init__(self, builtin: bool = True, exclude_sources: Sequence[str] = ()) -> None:
        # 부모 항목까지 보는 열쇠. 목코드와 항목명만으로는 갈리는 것이 부모로 갈린다.
        #   강사수당 > 기본  → 2100605      심사수당 > 기본  → 2100607
        self.by_parent: dict[tuple[str, str, str], Counter] = defaultdict(Counter)
        self.by_code_and_name: dict[tuple[str, str], Counter] = defaultdict(Counter)
        self.by_code: dict[str, Counter] = defaultdict(Counter)
        # (목코드 5자리, 비목명) → 7자리.
        #   210-06 강사수당 → 2100605 · 기타운영수당 → 2100607 · 위원회수당 → 2100612
        self.by_bimok_name: dict[tuple[str, str], Counter] = defaultdict(Counter)
        # 목코드 없이 이름만으로 찾는 열쇠. 2.18.0 부터 비목 결정에는 쓰지 않고
        # (경로 색인이 대신한다) '작년에 이 코드를 받은 항목명' 안내에만 쓴다.
        self.by_parent_only: dict[tuple[str, str], Counter] = defaultdict(Counter)
        self.by_name_only: dict[str, Counter] = defaultdict(Counter)
        self.detail_by_code: dict[str, Counter] = defaultdict(Counter)
        self.paths = PathIndex()
        self.learned_rows = 0
        self.builtin_rows = 0
        self.builtin_label = ""
        self.sources: list[str] = []
        if builtin:
            self._load_builtin(set(exclude_sources))

    # ------------------------------------------------------------ 배우기
    def _add(self, chain: Sequence[str], code: str, bimok_name: str = "", detail: str = "") -> None:
        name = normalise(chain[-1])
        parent = normalise(chain[-2]) if len(chain) > 1 else ""
        code5 = code[:5]
        self.by_parent[(code5, parent, name)][code] += 1
        self.by_code_and_name[(code5, name)][code] += 1
        self.by_code[code5][code] += 1
        if bimok_name:
            self.by_bimok_name[(code5, normalise(bimok_name))][code] += 1
        self.by_parent_only[(parent, name)][code] += 1
        self.by_name_only[name][code] += 1
        if detail:
            self.detail_by_code[code][detail] += 1
        self.paths.add(chain, code)

    def _load_builtin(self, exclude: set) -> None:
        """프로그램에 들어 있는 사전. `build_bimok.py` 로 다시 만든다."""
        try:
            import bimok_data
        except ImportError:
            return
        for chain, code, bimok_name, detail, source in bimok_data.ROWS:
            if bimok_data.SOURCES[source] in exclude:
                continue
            self._add(chain, code, bimok_name, detail)
            self.builtin_rows += 1
        self.builtin_label = f"내장 사전 {self.builtin_rows:,}행 ({bimok_data.BUILT})"

    def learn(self, path: str) -> int:
        """확정된 K-에듀파인 파일 한 부를 학습한다. 여러 번 불러도 된다.

        세 서식을 받는다. `세출예산요구내역`(레벨·순번이 있는 요구 서식),
        `예산현액`(구분·사업항목·원가통계비목만 있는 조회 서식),
        `집행 구조`(사업항목명1~6 열 + 원가통계비목코드 열, 배정·재배정 조회).
        셋 다 항목명과 확정된 7자리 비목을 들고 있으므로 학습 재료로는 값이 같다.
        """
        added = 0
        rows = read_confirmed(path)
        for index, chain in chains_of(rows):
            row = rows[index]
            if not row.code:
                continue
            self._add(chain, row.code, row.bimok_name, row.detail)
            added += 1
        self.learned_rows += added
        self.sources.append(path)
        return added

    # ------------------------------------------------------------ 찾기
    def resolve(self, code5: str, name: str, parent: str = "", bimok_name: str = "",
                chain: Sequence[str] = ()) -> Resolution:
        """목코드 5자리와 항목명(그리고 있으면 사업부터의 경로)으로 7자리를 정한다.

        하나로 좁혀지지 않으면 후보만 돌려주고 확정하지 않는다. 다수결로 덮으면
        그것이 오류인지 정당한 예외인지 판별할 기회가 사라진다.
        """
        digits = code5.replace("-", "")
        if not chain:
            chain = tuple(one for one in (parent, name) if one)
        if not digits:
            return self._by_path(chain, "")

        # 0. 설명서에 적힌 비목명이 가장 좁은 열쇠다. 목-세목이 같아도 비목명이
        #    다르면 7자리가 다르다. 표본의 (목코드, 비목명) 조합은 전부 단일 코드였다.
        if bimok_name:
            named = self.by_bimok_name.get((digits, normalise(bimok_name)))
            if named and len(named) == 1:
                code = next(iter(named))
                return Resolution(code, self._detail(code),
                                  f"확정본에서 비목명 '{normalise(bimok_name)}' 은 모두 {code}")

        # 1. 부모 항목까지 같은 기록. '강사수당 > 기본' 과 '심사수당 > 기본' 을 가른다.
        # 2. 설명서의 비목명을 부모 자리에 놓고 한 번 더. 작년 부모가 비목명과 같은 경우가 많다.
        for context, label in ((normalise(parent), "부모 항목"), (normalise(bimok_name), "비목명")):
            if not context:
                continue
            counts = self.by_parent.get((digits, context, normalise(name)))
            if counts and len(counts) == 1:
                code = next(iter(counts))
                return Resolution(code, self._detail(code),
                                  f"확정본에서 '{context} > {normalise(name)}' 로 {counts[code]}회 ({label})")

        key = (digits, normalise(name))
        exact = self.by_code_and_name.get(key)
        if exact and len(exact) == 1:
            code = next(iter(exact))
            return Resolution(code, self._detail(code), f"확정본에서 같은 목코드·항목명으로 {exact[code]}회")

        # 3. 경로로 한 번 더. 목코드 5자리 안의 코드만 본다.
        found = self._by_path(chain, digits)
        if found.settled:
            return found
        if exact and len(exact) > 1:
            return Resolution(None, None,
                              f"확정본에서 '{normalise(name)}' 의 코드가 둘 이상입니다. 상위 항목이 달랐습니다. 직접 골라 주세요.",
                              sorted(exact))

        same_code = self.by_code.get(digits)
        if same_code and len(same_code) == 1:
            code = next(iter(same_code))
            return Resolution(code, self._detail(code), f"확정본에서 목코드 {code5}는 모두 {code}")
        if same_code and len(same_code) > 1:
            return Resolution(None, None, f"한글의 목코드 {code5} 는 읽었는데, 확정본에서 뒤 두 자리가 여럿입니다. 직접 골라 주세요.", sorted(same_code))

        return Resolution(None, None, f"한글에 적힌 목코드 {code5} 가 확정본에 한 줄도 없습니다. 뒤 두 자리를 배울 곳이 없으니, 이 목코드가 든 확정본을 더 넣거나 직접 골라 주세요.")

    def _by_path(self, chain: Sequence[str], digits: str) -> Resolution:
        code, layer, candidates, same = self.paths.resolve(chain, digits)
        leaf = squeeze(chain[-1]) if chain else ""
        if code:
            inferred = not (same and layer in ("경로", "문맥"))
            where = " > ".join(squeeze(one) for one in chain[-3:])
            if inferred:
                source = f"추론({layer}) — 같은 사업의 기록이 없어 {self._why(layer, chain)} {code} 로 정했습니다"
            else:
                source = f"확정본에서 '{where}' 경로로 {code} ({layer})"
            return Resolution(code, self._detail(code), source, inferred=inferred)
        if candidates:
            return Resolution(None, None,
                              f"확정본에서 '{leaf}' 의 코드가 {len(candidates)}가지로 갈립니다 ({layer}). "
                              "같은 이름이라도 사업마다 비목이 다릅니다. 직접 골라 주세요.", candidates)
        if not digits:
            return Resolution(None, None,
                              f"한글 설명서에 목코드가 없고, 확정본에서도 '{leaf}' 을 찾지 못했습니다. "
                              "올해 새로 생긴 항목입니다. 직접 골라 주세요.")
        return Resolution(None, None, "")

    def _why(self, layer: str, chain: Sequence[str]) -> str:
        allowance, keywords = self.paths.rules()
        names = [squeeze(one) for one in chain]
        if layer == "수당 종류":
            text = names[-2] if len(names) > 1 and re.sub(r"수당$", "", names[-1]) in ALLOWANCE_LEAVES else names[-1]
            word = next((one for one in allowance if one in text), "")
            return f"확정본에서 '{word}' 수당은 예외 없이"
        if layer == "낱말 규칙":
            label = next((label for pattern, (_code, label) in keywords.items() if re.search(pattern, names[-1])), "")
            return f"확정본에서 '{label}'이 든 항목은 예외 없이"
        if layer in ("어간", "어간 문맥"):
            return "끝 글자(비·료)만 다른 이름의 확정 기록을 따라"
        return "다른 사업의 같은 경로 기록을 따라"

    def _detail(self, code: str) -> Optional[str]:
        counts = self.detail_by_code.get(code)
        if counts and len(counts) == 1:
            return next(iter(counts))
        return None

    def known_codes(self) -> list[tuple[str, str]]:
        """확정본에 한 번이라도 나온 7자리와 그 비목명. 담당자가 고를 목록.

        목코드가 없는 줄은 7자리 전부를 사람이 정해야 한다. 빈칸에 숫자를 외워 치게
        하면 오타가 그대로 입력본에 실린다. 작년에 실제로 쓴 코드 중에서 고르게 한다.
        """
        names: dict[str, str] = {}
        for (_digits, bimok_name), counts in self.by_bimok_name.items():
            for code in counts:
                names.setdefault(code, bimok_name)
        for counts in self.by_code.values():
            for code in counts:
                names.setdefault(code, "")
        # 확정본에 비목명 칸이 없으면 그 코드를 받았던 작년 항목명을 대신 보인다.
        # '2100143' 만으로는 무엇인지 모르지만 '작년: 운영용품·자료제작' 이면 고를 수 있다.
        used: dict[str, Counter] = defaultdict(Counter)
        for name, counts in self.by_name_only.items():
            for code, count in counts.items():
                used[code][name] += count
        for code, label in list(names.items()):
            if not label and used.get(code):
                top = [name for name, _count in used[code].most_common(3)]
                names[code] = "작년: " + "·".join(top)
        return sorted(names.items())

    @property
    def coverage(self) -> dict:
        return {
            "내장 사전 행": self.builtin_rows,
            "학습한 행": self.learned_rows,
            "목코드 수": len(self.by_code),
            "항목명 조합 수": len(self.by_code_and_name),
            "부모+항목명 조합 수": len(self.by_parent),
            "파일": list(self.sources),
        }

"""내장 비목 사전(`bimok_data.py`)을 다시 만든다. 해마다 한 번 돌린다.

    python build_bimok.py <파일 또는 폴더> [<파일 또는 폴더> ...]

받는 자료
  - K-에듀파인 세출예산요구내역 (레벨·순번이 있는 요구 서식)
  - K-에듀파인 예산현액 조회 (사업항목 · [2100143] 일반수용비)
  - K-에듀파인 집행 구조 조회 (사업항목명1~6 · 원가통계비목코드, 배정·재배정)
  - 목코드가 적힌 부서별사업별 설명서 hwpx ('일반수용비(210-01)').
    7자리는 위 엑셀들에서 배운 (목코드 5자리, 비목명) → 7자리 로 바꾼다.

사전에는 **항목 이름 경로와 코드만** 들어간다. 금액·산출식·사람 이름은 넣지 않는다.

숫자를 바꿔 익명화한 표본(예: 2→7, 5→9, 6→7)이 섞이면 사전이 틀린 코드를 배운다.
다른 자료에 한 번도 나오지 않는 코드가 절반 넘는 파일은 빼고 이유를 알린다.
"""

from __future__ import annotations

import sys
from collections import Counter, defaultdict
from datetime import date
from pathlib import Path

from bimok_resolver import chains_of, normalise, read_confirmed

HERE = Path(__file__).resolve().parent
OUTPUT = HERE / "bimok_data.py"
SCRAMBLED = 0.5          # 다른 자료에 없는 코드가 이 비율을 넘으면 익명화 표본으로 본다


def collect(arguments: list[str]) -> list[Path]:
    files: list[Path] = []
    for argument in arguments:
        path = Path(argument)
        if path.is_dir():
            files += sorted(one for one in path.rglob("*")
                            if one.suffix.lower() in (".xlsx", ".hwpx") and not one.name.startswith("~$"))
        elif path.exists():
            files.append(path)
    return files


def read_excel(path: Path):
    rows = read_confirmed(str(path))
    out = []
    for index, chain in chains_of(rows):
        row = rows[index]
        if row.code:
            out.append((chain, row.code, normalise(row.bimok_name), row.detail))
    return out


def read_plan(path: Path, by_name: dict) -> tuple[list, int]:
    """목코드가 적힌 설명서. (목코드 5자리, 비목명) 으로 7자리를 찾을 수 있는 줄만."""
    from plan_parser import parse_plan

    out, missed = [], 0
    for project in parse_plan(str(path)):
        if project.handover:
            continue
        for index, item in enumerate(project.items):
            if not item.is_leaf or item.handover or not item.bimok_code5:
                continue
            counts = by_name.get((item.bimok_code5.replace("-", ""), normalise(item.bimok_name)))
            if not counts or len(counts) != 1:
                missed += 1
                continue
            chain = [normalise(project.name)]
            depth = item.depth
            for back in range(index - 1, -1, -1):
                if project.items[back].depth < depth:
                    chain.insert(1, normalise(project.items[back].name))
                    depth = project.items[back].depth
            chain.append(normalise(item.name))
            out.append((tuple(chain), next(iter(counts)), normalise(item.bimok_name), ""))
    return out, missed


def main(arguments: list[str]) -> int:
    files = collect(arguments)
    if not files:
        print("사전을 만들 파일이나 폴더를 주세요.")
        return 1
    excel: dict[str, list] = {}
    plans: list[Path] = []
    for path in files:
        if path.suffix.lower() == ".hwpx":
            plans.append(path)
            continue
        try:
            rows = read_excel(path)
        except Exception as error:  # noqa: BLE001 - 서식이 아닌 파일은 건너뛴다
            print(f"  건너뜀  {path.name}: {error}")
            continue
        if rows:
            excel[path.name] = rows
        else:
            print(f"  건너뜀  {path.name}: 비목이 적힌 줄이 없습니다")

    # 익명화 표본 거르기: 다른 파일 어디에도 없는 코드가 절반을 넘으면 뺀다.
    kept: dict[str, list] = {}
    for name, rows in excel.items():
        others = {code for other, other_rows in excel.items() if other != name for _c, code, _b, _d in other_rows}
        codes = [code for _c, code, _b, _d in rows]
        unknown = sum(1 for code in codes if code not in others)
        if len(codes) >= 10 and unknown / len(codes) > SCRAMBLED:
            print(f"  뺌      {name}: 코드 {len(codes)}개 중 {unknown}개가 다른 자료에 없습니다. "
                  "숫자를 바꾼 익명화 표본으로 보입니다.")
            continue
        kept[name] = rows

    by_name: dict[tuple[str, str], Counter] = defaultdict(Counter)
    for rows in kept.values():
        for _chain, code, bimok_name, _detail in rows:
            if bimok_name:
                by_name[(code[:5], bimok_name)][code] += 1
    for path in plans:
        try:
            rows, missed = read_plan(path, by_name)
        except Exception as error:  # noqa: BLE001
            print(f"  건너뜀  {path.name}: {error}")
            continue
        if rows:
            kept[path.name] = rows
            print(f"  설명서  {path.name}: 목코드 줄 {len(rows) + missed}개 중 {len(rows)}개를 7자리로 바꿈")

    sources = sorted(kept)
    unique = sorted({(chain, code, bimok_name, detail, sources.index(name))
                     for name, rows in kept.items() for chain, code, bimok_name, detail in rows})
    for name in sources:
        print(f"  넣음    {name}: {len(kept[name]):,}줄")

    lines = [
        '"""내장 비목 사전. 손으로 고치지 말고 build_bimok.py 로 다시 만든다.',
        "",
        "항목 이름 경로와 확정된 7자리 원가통계비목만 들어 있다. 금액·산출식은 없다.",
        '"""',
        "",
        f'BUILT = "{date.today().isoformat()}"',
        "SOURCES = [",
        *[f"    {name!r}," for name in sources],
        "]",
        "# (사업부터 항목까지의 이름 경로, 7자리, 비목명, 상세내역, SOURCES 번호)",
        "ROWS = [",
        *[f"    ({chain!r}, {code!r}, {bimok!r}, {detail!r}, {source})," for chain, code, bimok, detail, source in unique],
        "]",
        "",
    ]
    OUTPUT.write_text("\n".join(lines), encoding="utf-8")
    print(f"\n{OUTPUT.name}: 자료 {len(sources)}부 · {len(unique):,}줄 · 코드 {len({row[1] for row in unique})}종")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))

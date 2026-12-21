#!/usr/bin/env python3
"""check_fingering.py — 악상기호/대금운지.json 검사 (앱 FingeringCatalog 와 같은 규칙, push 전 필수)

  python3 check_fingering.py
  - 율명은 앱 율명 표(Yulmyeong.NAMES)에 있는 글자만
  - holes 는 6자(● ○ ◐) 또는 null(자료 없음, memo 필수)
  - 음 차례는 높은 음부터(같은 율명 두 줄 = 운지 두 가지만 허용), 취법은 역취 → 평취 → 저취
  - 악기 id 중복 없음, schemaVersion ≤ 1
"""
import json
import sys

NAMES = [
    "㣴", "㣕", "㣖", "㣣", "㣨", "㣡", "㣸", "㣩", "𢓡", "㣮", "㣳", "㣹",
    "僙", "㐲", "㑀", "俠", "㑬", "㑖", "𠐭", "㑣", "侇", "㑲", "㒇", "㒣",
    "黃", "大", "太", "夾", "姑", "仲", "㽔", "林", "夷", "南", "無", "應",
    "潢", "汏", "汰", "浹", "㴌", "㳞", "㶋", "淋", "洟", "湳", "潕", "㶐",
    "㶂", "𣴘", "㳲", "㴺", "㵈", "㴢", "㶙", "㵉", "㴣", "㵜", "㶃", "㶝",
]
REG = ["역취", "평취", "저취"]


def check(doc):
    bad = []
    if doc.get("schemaVersion", 0) > 1:
        bad.append("schemaVersion 이 앱 지원(1)보다 큼")
    ids = [i.get("id") for i in doc.get("instruments", [])]
    if len(ids) != len(set(ids)) or not ids:
        bad.append(f"악기 id 없음·중복: {ids}")
    for ins in doc.get("instruments", []):
        name = ins.get("id")
        if not isinstance(ins.get("keySemitones"), int):
            bad.append(f"{name}: keySemitones 정수 아님")
        prev_idx, prev_reg = None, 0
        for k, n in enumerate(ins.get("notes", [])):
            y, h, r = n.get("yul"), n.get("holes"), n.get("register")
            where = f"{name} {k + 1}번 {y}"
            if y not in NAMES:
                bad.append(f"{where}: 율명 표에 없는 글자")
                continue
            if r not in REG:
                bad.append(f"{where}: 취법 {r}")
            elif REG.index(r) < prev_reg:
                bad.append(f"{where}: 취법 차례(역취 → 평취 → 저취)가 거꾸로")
            else:
                prev_reg = REG.index(r)
            if h is None:
                if not n.get("memo"):
                    bad.append(f"{where}: 자료 없음인데 memo 없음")
            elif len(h) != 6 or any(c not in "●○◐" for c in h):
                bad.append(f"{where}: holes '{h}' (6자 ● ○ ◐)")
            idx = NAMES.index(y)
            if prev_idx is not None and idx > prev_idx:
                bad.append(f"{where}: 높은 음부터가 아님")
            if prev_idx is not None and idx == prev_idx and h is None:
                bad.append(f"{where}: 같은 율명 두 줄인데 운지가 없음")
            prev_idx = idx
    return bad


if __name__ == "__main__":
    doc = json.load(open("악상기호/대금운지.json", encoding="utf-8"))
    bad = check(doc)
    for ins in doc["instruments"]:
        ns = ins["notes"]
        print(f"{ins['name']}: {len(ns)}줄, 운지 있음 {sum(1 for n in ns if n['holes'])}, 자료 없음 {sum(1 for n in ns if not n['holes'])}, "
              f"음역 {ns[-1]['yul']} ~ {ns[0]['yul']}")
    if bad:
        print("❌ 검사 실패", len(bad))
        for b in bad:
            print("  -", b)
        sys.exit(1)
    print("✅ 검사 통과")

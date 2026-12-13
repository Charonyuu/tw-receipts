"""營利事業統一編號檢查碼（財政部 2023 新制：加權和可被 5 整除，舊號碼被 10 整除也自然符合）。"""
import re

WEIGHTS = (1, 2, 1, 2, 1, 2, 4, 1)


def valid(taxid: str) -> bool:
    if not re.fullmatch(r"\d{8}", taxid or ""):
        return False
    total = sum(p // 10 + p % 10 for p in (int(c) * w for c, w in zip(taxid, WEIGHTS)))
    # 第 7 碼是 7 時 7×4=28 → 2+8=10，可取 1 或 0，所以 total 或 total+1 符合都算
    return total % 5 == 0 or (taxid[6] == "7" and (total + 1) % 5 == 0)


if __name__ == "__main__":
    import sys
    for t in sys.argv[1:]:
        print(t, "OK" if valid(t) else "檢查碼不符")

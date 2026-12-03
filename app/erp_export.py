"""Apply the 2026-12-03 ERP workbook's pairings to output cells only."""
from functools import lru_cache
import json
from pathlib import Path

_MAPPING_PATH = Path(__file__).resolve().parents[1] / "data" / "erp_export_skus.json"


@lru_cache(maxsize=1)
def _mapping() -> dict[str, str]:
    return json.loads(_MAPPING_PATH.read_text(encoding="utf-8"))


def export_sku(sku, name=""):
    if not isinstance(sku, str):
        return sku
    code = sku.strip()
    name = str(name or "")
    # The current catalog uses this old code for coffee, but the ERP
    # workbook pairs it with a drink card. Don't assign the wrong gift.
    if code == "E52990004" and ("咖啡" in name or "美式" in name):
        return sku
    # These updated master products say pork; the legacy catalog says beef.
    if code in {"D50800008", "D51000004"} and "牛" in name:
        return sku
    return _mapping().get(code, sku)


def export_row(row, index: int) -> list:
    output = list(row)
    output[index] = export_sku(output[index], output[index + 1])
    return output


def freight_sku(*, is_family: bool) -> str:
    # FamilyMart freight has no old-code cell in the workbook. The
    # converter already knows this is a generated FamilyMart freight row.
    return "Z000002" if is_family else export_sku("F59900001")

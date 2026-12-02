"""Checks of the version-compatibility layer that need no Inventor (runs anywhere).

    python tests/check_compat.py

- Inventor's year from SoftwareVersion.Major (27 = 2023)
- enum values picked from a type library: same, changed, missing, ambiguous
- resolve_enums + apply_enums reach every part that did `from api_common import *`,
  and the tables built from the constants (find_faces types, views, operations) follow
- _first_that_works returns the first call that works, remembers a fallback, and raises
  with every error when none does

Exit code is the number of failed checks.
"""
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

failed = []


def check(label, ok, detail=""):
    print(f"  {'ok  ' if ok else 'FAIL'}  {label}" + (f"  — {detail}" if detail else ""))
    if not ok:
        failed.append(label)


from inventor_mcp_server import api_common as common  # noqa: E402
from inventor_mcp_server import inventor_api  # noqa: E402,F401  (loads every part)
from inventor_mcp_server import api_features, api_scan, api_views  # noqa: E402

print("Version:")
check("Major 27 is Inventor 2023", common.inventor_year(27) == 2023)
check("Major 30 is Inventor 2026", common.inventor_year(30) == 2026)
check("no major, no year", common.inventor_year(None) is None)

print("Picking an enum value:")
check("same as the fallback", common.pick_enum_value({"E": 5}, 5) == (5, "same"))
check("changed in this release", common.pick_enum_value({"E": 6}, 5) == (6, "changed"))
check("missing keeps the fallback", common.pick_enum_value({}, 5) == (5, "missing"))
check("in two enums, one matches the fallback", common.pick_enum_value({"A": 5, "B": 9}, 5) == (5, "same"))
check("in two enums, none matches: fallback kept", common.pick_enum_value({"A": 7, "B": 9}, 5) == (5, "ambiguous"))
check("enum type given", common.pick_enum_value({"A": 7, "B": 9}, 5, "B") == (9, "changed"))

print("Resolving against a fake type library:")
saved = {n: getattr(common, n) for n in common.ENUM_FALLBACKS}
real_members = common.typelib_members
fake = {name: {enum or "SomeEnum": value} for name, (value, enum) in common.ENUM_FALLBACKS.items()}
fake["kJoinOperation"] = {"PartFeatureOperationEnum": 99001}      # pretend a release renumbered it
fake["kPlaneSurface"] = {"SurfaceTypeEnum": 99002}
del fake["kTangentHeightDatum"]                                      # and lacks one
common.typelib_members = lambda app: fake
try:
    report = common.resolve_enums(object())
    check("typelib read", report["typelib"])
    check("changed value reported", report["changed"].get("kJoinOperation") == (20481, 99001), str(report["changed"]))
    check("missing name reported", report["missing"] == ["kTangentHeightDatum"], str(report["missing"]))
    common.apply_enums(report["values"])
    check("api_common constant updated", common.kJoinOperation == 99001)
    check("constant updated in a part (from api_common import *)", api_features.kJoinOperation == 99001)
    conn = inventor_api.InventorConnection()
    check("operation table follows", conn._OPERATIONS["join"] == 99001)
    check("find_faces surface table follows", conn._SURFACES.get(99002) == "plane")
    check("scan surface table follows", api_scan.surfaces().get(99002) == "plane")
    check("SURFACE_TYPES follows", common.SURFACE_TYPES.get(99002) == "Plane")
    check("scan face_info reads the plane", api_scan.face_info([99002, 1, 0, 0, 0, 1, 1, 0, 0, 0, 1, 0])["type"] == "plane")
    check("missing name keeps its 2026 value", api_views.kTangentHeightDatum == 75523)
    check("summary names the change", "kJoinOperation 20481→99001" in common.enum_summary(report))
finally:
    common.typelib_members = real_members
    common.apply_enums(saved)
check("restored", api_features.kJoinOperation == 20481 and common.SURFACE_TYPES.get(5890) == "Plane")

print("No type library:")
report = common.resolve_enums(object())   # object() has no _oleobj_: nothing to read
check("falls back to the 2026 values", not report["typelib"] and report["values"]["kJoinOperation"] == 20481)

print("Fallback calls:")
conn = inventor_api.InventorConnection()
conn.inventor_year = 2023


def boom():
    raise ValueError("not on this release")


check("first call wins", conn._first_that_works("x", [("a", lambda: 1), ("b", lambda: 2)]) == 1)
check("no fallback noted when the first works", conn.fallbacks_used == [])
check("fallback used", conn._first_that_works("chamfer", [("a", boom), ("b", lambda: 2)]) == 2)
check("fallback remembered", conn.fallbacks_used == ["chamfer: b"], str(conn.fallbacks_used))
try:
    conn._first_that_works("knit", [("a", boom), ("b", boom)])
    check("all failing raises", False)
except RuntimeError as e:
    check("all failing raises with the version and each error",
          "Inventor 2023" in str(e) and str(e).count("not on this release") == 2, str(e))
check("compat_info reports", conn.compat_info()["inventor_year"] == 2023)
check("at_least", conn.at_least(2023) and not conn.at_least(2026))

print(f"\n{len(failed)} failed" if failed else "\nall ok")
sys.exit(len(failed))

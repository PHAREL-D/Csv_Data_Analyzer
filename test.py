"""Tests for the CSV analysis module.

Run with: python test.py
"""

import os, sys, csv, tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from main import (load_csv, detect_column_types, average, extreme_rows,
                  extreme_value, search, filter_data, grouped_average,
                  count_by_column)

TMP = tempfile.mkdtemp()
path = lambda name: os.path.join(TMP, name)


def write(name, content, encoding="utf-8"):
    """Create a temporary CSV fixture and return its file path."""
    p = path(name)
    with open(p, "w", encoding=encoding, newline="") as f:
        f.write(content)
    return p


# ---------------------------------------------------------------------
# Test fixtures
# ---------------------------------------------------------------------
MAIN = write("main.csv",
    "City,Age,Name,Score,Status\n"
    "Paris,30,Alice,15,OK\n"
    "Lyon,25,Bob,12,OK\n"
    "Paris,40,Cara,,NO\n"
    "Douala,,Dieudonne,18,OK\n"
    ",22,Eve,10,\n")

HEADER_ONLY = write("only_header.csv", "A,B,C\n")
EMPTY = write("empty.csv", "")
IRREGULAR = write("irregular.csv", "A,B\n1\n2,3,4\n")
QUOTED = write("quoted.csv", 'Name,Note\n"Al, ice","héllo"\n')
WITH_BOM = write("bom.csv", "City,Age\nParis,30\n", encoding="utf-8-sig")
GREEK = write("greek.csv", "City,Age\nAthens,30\nSparta,30\nCorinth,40\n")
DECIMALS = write("decimals.csv", "Label,Value\na,1.5\nb,-1.5\nc,0\n")

DATA, HEADER = load_csv(MAIN)
TYPES = detect_column_types(DATA, HEADER)
CITY, AGE, NAME, SCORE, STATUS = HEADER       # Exact names produced by load_csv


# =====================================================================
# A. load_csv
# =====================================================================
def test_a01_header_is_lowercased_and_stripped():
    assert HEADER == ["city", "age", "name", "score", "status"]


def test_a02_row_count():
    assert len(DATA) == 5


def test_a03_blank_cells_are_kept_as_empty_strings():
    assert DATA[2][HEADER.index(SCORE)] == ""
    assert DATA[4][HEADER.index(CITY)] == ""


def test_a04_bom_does_not_pollute_first_header():
    rows, head = load_csv(WITH_BOM)
    assert head == ["city", "age"]          # No UTF-8 BOM in "city"
    assert rows == [["Paris", "30"]]


def test_a05_missing_file_returns_none_tuple():
    rows, head = load_csv(path("nope.csv"))
    assert (rows, head) == (None, None)


def test_a06_empty_file_returns_none_tuple():
    assert load_csv(EMPTY) == (None, None)


def test_a07_header_only_file_gives_no_rows():
    rows, head = load_csv(HEADER_ONLY)
    assert head == ["a", "b", "c"] and rows == []


def test_a08_short_and_long_lines_are_kept_not_dropped():
    rows, head = load_csv(IRREGULAR)
    assert rows == [["1"], ["2", "3", "4"]]


def test_a09_comma_inside_quotes_does_not_split():
    rows, head = load_csv(QUOTED)
    assert head == ["name", "note"]
    assert rows[0] == ["Al, ice", "héllo"]


# =====================================================================
# B. detect_column_types
# =====================================================================
def test_b01_numeric_and_text_detection():
    assert TYPES[AGE] == "numeric" and TYPES[SCORE] == "numeric"
    assert TYPES[CITY] == "text" and TYPES[NAME] == "text"


def test_b02_types_cover_every_header_column():
    assert list(TYPES.keys()) == HEADER


# =====================================================================
# C. average
# =====================================================================
def test_c01_average_skips_blank_cell():
    assert average(DATA, SCORE, HEADER) == 13.75        # 15,12,18,10


def test_c02_average_on_text_column_returns_none():
    assert average(DATA, CITY, HEADER) is None


def test_c03_average_with_decimals_and_negatives():
    rows, head = load_csv(DECIMALS)
    assert average(rows, head[1], head) == 0.0          # 1.5, -1.5, 0


def test_c04_unknown_column_does_not_crash_silently():
    raised = False
    try:
        average(DATA, "region", HEADER)
    except (ValueError, KeyError, IndexError):
        raised = True
    assert raised


# =====================================================================
# D. extreme_rows / extreme_value
# =====================================================================
def test_d01_max_keeps_all_ties():
    rows, head = load_csv(GREEK)                        # 30, 30, 40
    got = extreme_rows(rows, head[1], head, "max")
    assert len(got) == 1 and got[0][1] == "40"


def test_d02_max_returns_every_tie_when_there_are_two():
    rows = [["a", "40"], ["b", "30"], ["c", "40"]]
    got = extreme_rows(rows, "v", ["n", "v"], "max")
    assert len(got) == 2


def test_d03_min_from_loaded_data():
    got = extreme_rows(DATA, AGE, HEADER, "min")
    assert got[0][HEADER.index(AGE)] == "22"


def test_d04_extreme_value_is_consistent_with_extreme_rows():
    rows_val = extreme_rows(DATA, AGE, HEADER, "max")[0][HEADER.index(AGE)]
    val = extreme_value(DATA, AGE, HEADER, "max")
    assert float(val) == float(rows_val)      # 40 matches whether its type is int, float, or string


def test_d04b_extreme_value_min_matches_min_row():
    rows_val = extreme_rows(DATA, AGE, HEADER, "min")[0][HEADER.index(AGE)]
    assert float(extreme_value(DATA, AGE, HEADER, "min")) == float(rows_val)


# =====================================================================
# E. search
# =====================================================================
def test_e01_exact_match():
    assert len(search(DATA, HEADER, NAME, "Alice")) == 1


def test_e02_search_is_equality_not_contains():
    assert search(DATA, HEADER, NAME, "ali") == []


def test_e03_search_is_case_insensitive():
    assert len(search(DATA, HEADER, CITY, "PARIS")) == 2


def test_e04_search_tolerates_surrounding_spaces():
    assert len(search(DATA, HEADER, CITY, "  lyon ")) == 1


def test_e05_no_match_gives_empty_list():
    assert search(DATA, HEADER, NAME, "zzz") == []


# =====================================================================
# F. filter_data
# =====================================================================
def test_f01_numeric_greater():
    assert len(filter_data(DATA, HEADER, AGE, ">", "25", TYPES)) == 2


def test_f02_numeric_equal_lower_le_ge():
    f = lambda op, v: len(filter_data(DATA, HEADER, AGE, op, v, TYPES))
    assert f("==", "40") == 1 and f("<", "30") == 2
    assert f("<=", "25") == 2 and f(">=", "40") == 1


def test_f03_not_equal_never_returns_blank_cells():
    got = filter_data(DATA, HEADER, AGE, "!=", "25", TYPES)
    assert all(r[HEADER.index(AGE)] != "" for r in got)


def test_f04_missing_values_are_never_returned():
    for op in [">", "<", ">=", "<=", "==", "!="]:
        got = filter_data(DATA, HEADER, AGE, op, "20", TYPES)
        assert all(r[HEADER.index(AGE)] not in ("", "n/a", "null", "nan", "unknown") for r in got)


def test_f05_text_equality_is_case_insensitive():
    assert len(filter_data(DATA, HEADER, CITY, "==", "paris", TYPES)) == 2


def test_f06_text_not_equal():
    assert len(filter_data(DATA, HEADER, CITY, "!=", "Paris", TYPES)) == 2


def test_f07_text_rejects_order_operators():
    raised = False
    try:
        filter_data(DATA, HEADER, CITY, ">", "Paris", TYPES)
    except ValueError:
        raised = True
    assert raised, "The text branch must reject >, <, >=, and <=."


def test_f08_non_numeric_value_on_numeric_column_raises():
    raised = False
    try:
        filter_data(DATA, HEADER, AGE, ">", "abc", TYPES)
    except ValueError:
        raised = True
    assert raised


def test_f09_unknown_operator_raises():
    raised = False
    try:
        filter_data(DATA, HEADER, AGE, "~~", "20", TYPES)
    except ValueError:
        raised = True
    assert raised


def test_f10_unknown_column_raises():
    raised = False
    try:
        filter_data(DATA, HEADER, "region", "==", "x", TYPES)
    except (ValueError, KeyError, IndexError):
        raised = True
    assert raised


def test_f11_filter_does_not_mutate_source():
    snapshot = [r[:] for r in DATA]
    filter_data(DATA, HEADER, AGE, ">", "20", TYPES)
    assert DATA == snapshot


# =====================================================================
# G. count_by_column
# =====================================================================
def test_g01_exact_counts():
    assert count_by_column(DATA, HEADER, CITY) == {"paris": 2, "lyon": 1, "douala": 1, "(empty)": 1}


def test_g02_tolerates_column_name_case():
    assert count_by_column(DATA, HEADER, "City") == count_by_column(DATA, HEADER, " CiTy ")


def test_g03_counts_sum_to_row_total():
    assert sum(count_by_column(DATA, HEADER, CITY).values()) == len(DATA)
    assert sum(count_by_column(DATA, HEADER, STATUS).values()) == len(DATA)


def test_g04_blank_becomes_empty_label():
    assert count_by_column(DATA, HEADER, STATUS)["(empty)"] == 1


def test_g05_sentinel_missing_values_are_labelled_empty():
    rows = [["x", "n/a"], ["y", "NULL"], ["z", ""]]
    counts = count_by_column(rows, ["k", "v"], "v")
    assert counts == {"(empty)": 3}


def test_g06_known_missing_words_also_labelled_empty():
    rows = [["x", "unknown"], ["y", "NaN"]]
    assert count_by_column(rows, ["k", "v"], "v") == {"(empty)": 2}


def test_g07_counting_a_numeric_column_counts_distinct_values():
    assert count_by_column(DATA, HEADER, AGE)["30"] == 1


def test_g08_values_are_lowercased():
    assert set(count_by_column(DATA, HEADER, STATUS)) == {"ok", "no", "(empty)"}


def test_g09_unknown_column_raises():
    raised = False
    try:
        count_by_column(DATA, HEADER, "region")
    except ValueError:
        raised = True
    assert raised


def test_g10_source_is_not_mutated():
    snapshot = [r[:] for r in DATA]
    count_by_column(DATA, HEADER, CITY)
    assert DATA == snapshot


# =====================================================================
# H. grouped_average
# =====================================================================
def test_h01_grouped_average_values():
    got = grouped_average(DATA, HEADER, CITY, AGE)
    assert got["paris"] == 35.0 and got["lyon"] == 25.0


def test_h02_returns_a_dict():
    assert isinstance(grouped_average(DATA, HEADER, CITY, AGE), dict)


# =====================================================================
# I. Pipelines (matching the interface behavior)
# =====================================================================
def test_i01_filter_then_count_is_consistent():
    sub = filter_data(DATA, HEADER, CITY, "==", "Paris", TYPES)
    counts = count_by_column(sub, HEADER, CITY)
    assert counts["paris"] == 2 and sum(counts.values()) == len(sub)


def test_i02b_empty_age_is_dropped_by_numeric_filter():
    # Empty cells are never greater than 20 in the numeric filter
    for row in filter_data(DATA, HEADER, AGE, ">", "20", TYPES):
        assert row[HEADER.index(AGE)].strip() != ""


def test_i03_summary_export_shape_is_consistent():
    # _count_values builds table rows with [value, count, share]
    counts = count_by_column(DATA, HEADER, CITY)
    total = len(DATA)
    table = [[k, v, f"{v / total * 100:.1f}%"] for k, v in counts.items()]
    assert sum(row[1] for row in table) == total
    assert table[0][2].endswith("%")


def test_i04_pipeline_is_repeatable_twice():
    # The count operation must remain repeatable
    first = count_by_column(DATA, HEADER, CITY)
    second = count_by_column(DATA, HEADER, "city")
    assert first == second

def test_debug_show_actual_values():
    print("\n extreme_value max ->", repr(extreme_value(DATA, AGE, HEADER, "max")))
    print(" extreme_rows max ->", extreme_rows(DATA, AGE, HEADER, "max"))
    sub = filter_data(search(DATA, HEADER, STATUS, "OK"), HEADER, AGE, ">", "20", TYPES)
    print(" pipeline ->", len(sub), sub)
    print(" count city ->", count_by_column(sub, HEADER, CITY))
# =====================================================================
# Test runner
# =====================================================================
if __name__ == "__main__":
    tests = [(n, o) for n, o in sorted(globals().items())
            if n.startswith("test_") and callable(o)]
    failed = []
    for name, fn in tests:
        try:
            fn()
            print(f"OK   {name}")
        except Exception as exc:
            failed.append((name, fn))
            print(f"FAIL {name}: {type(exc).__name__}: {exc}")
    print(f"\n{len(tests) - len(failed)}/{len(tests)} tests passed")
    print("temporary directories:", TMP)
    raise SystemExit(1 if failed else 0)
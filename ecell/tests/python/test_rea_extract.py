from __future__ import annotations

import io
import json
import struct
from pathlib import Path

import pytest
from PIL import Image

OFFICE16_DIR = Path(r"C:\Program Files (x86)\Microsoft Office\root\Office16")
EXCEL_EXE = OFFICE16_DIR / "EXCEL.EXE"
SKIP_IF_NO_OFFICE16 = pytest.mark.skipif(
    not EXCEL_EXE.exists(),
    reason="Microsoft Office16 not installed",
)


def _pack_nub_uifile(tokens: list[str]) -> bytes:
    """Build a valid \\x02\\x10NUB\\x00 UIFILE payload with a 0x02 UTF-8 string table."""
    entries = bytearray()
    for tok in tokens:
        raw = tok.encode("utf-8")
        entries.append(0x01)
        entries.extend(struct.pack("<H", len(raw)))
        entries.extend(raw)

    if len(tokens) < 256:
        count_bytes = struct.pack("<BB", 1, len(tokens))
    else:
        count_bytes = struct.pack("<BH", 2, len(tokens))

    chunk_len = 5 + len(count_bytes) + len(entries)
    strtab = struct.pack("<BI", 0x02, chunk_len) + count_bytes + bytes(entries)
    total_size = 17 + len(strtab)
    header = b"\x02\x10NUB\x00" + struct.pack("<I", 12) + b"\x01\x03\x00" + struct.pack("<I", total_size)
    return header + strtab


def _pack_png_16x16() -> bytes:
    buf = io.BytesIO()
    Image.new("RGBA", (16, 16), (16, 124, 65, 255)).save(buf, format="PNG")
    return buf.getvalue()


def _build_synthetic_pe32(resources: dict[tuple[int | str, int | str, int], bytes]) -> bytes:
    """Construct a minimal valid PE32 binary containing a 3-level .rsrc section."""
    rsrc_va = 0x1000
    tree: dict[int | str, dict[int | str, dict[int, bytes]]] = {}
    for (rtype, rname, rlang), payload in resources.items():
        tree.setdefault(rtype, {}).setdefault(rname, {})[rlang] = payload

    def sort_keys(keys):
        strs = sorted(k for k in keys if isinstance(k, str))
        ints = sorted(k for k in keys if isinstance(k, int))
        return strs, ints

    str_pool = bytearray()
    str_offsets: dict[str, int] = {}

    def intern_str(s: str) -> int:
        if s not in str_offsets:
            str_offsets[s] = len(str_pool)
            enc = s.encode("utf-16-le")
            str_pool.extend(struct.pack("<H", len(s)))
            str_pool.extend(enc)
        return str_offsets[s]

    def dir_size(n_entries: int) -> int:
        return 16 + n_entries * 8

    t_strs, t_ints = sort_keys(tree.keys())
    root_off = 0
    cursor = dir_size(len(t_strs) + len(t_ints))

    name_dirs: dict[int | str, int] = {}
    lang_dirs: dict[tuple[int | str, int | str], int] = {}

    for tk in t_strs + t_ints:
        n_strs, n_ints = sort_keys(tree[tk].keys())
        name_dirs[tk] = cursor
        cursor += dir_size(len(n_strs) + len(n_ints))

    for tk in t_strs + t_ints:
        n_strs, n_ints = sort_keys(tree[tk].keys())
        for nk in n_strs + n_ints:
            langs = sorted(tree[tk][nk].keys())
            lang_dirs[(tk, nk)] = cursor
            cursor += dir_size(len(langs))

    data_entries_off = cursor
    total_leaves = sum(len(langs) for sub in tree.values() for langs in sub.values())
    str_pool_off = data_entries_off + total_leaves * 16

    for tk in t_strs + t_ints:
        if isinstance(tk, str):
            intern_str(tk)
        n_strs, n_ints = sort_keys(tree[tk].keys())
        for nk in n_strs + n_ints:
            if isinstance(nk, str):
                intern_str(nk)

    payloads_off = (str_pool_off + len(str_pool) + 3) & ~3
    payload_buf = bytearray()
    leaf_data_off: dict[tuple[int | str, int | str, int], tuple[int, int]] = {}
    for tk in t_strs + t_ints:
        n_strs, n_ints = sort_keys(tree[tk].keys())
        for nk in n_strs + n_ints:
            for lk in sorted(tree[tk][nk].keys()):
                blob = tree[tk][nk][lk]
                rel = payloads_off + len(payload_buf)
                leaf_data_off[(tk, nk, lk)] = (rel, len(blob))
                payload_buf.extend(blob)
                while len(payload_buf) % 4 != 0:
                    payload_buf.append(0)

    total_rsrc = payloads_off + len(payload_buf)
    rsrc = bytearray(total_rsrc)

    def write_dir(off: int, keys: list[int | str], child_fn) -> None:
        s_keys = [k for k in keys if isinstance(k, str)]
        i_keys = [k for k in keys if isinstance(k, int)]
        struct.pack_into("<IIHHHH", rsrc, off, 0, 0, 0, 0, len(s_keys), len(i_keys))
        e_off = off + 16
        for idx, k in enumerate(s_keys + i_keys):
            name_val = (0x80000000 | (str_pool_off + str_offsets[k])) if isinstance(k, str) else k
            child_val = child_fn(k)
            struct.pack_into("<II", rsrc, e_off + idx * 8, name_val, child_val)

    write_dir(root_off, t_strs + t_ints, lambda tk: 0x80000000 | name_dirs[tk])

    data_idx = 0
    for tk in t_strs + t_ints:
        n_strs, n_ints = sort_keys(tree[tk].keys())
        write_dir(
            name_dirs[tk],
            n_strs + n_ints,
            lambda nk, cur_tk=tk: 0x80000000 | lang_dirs[(cur_tk, nk)],
        )
        for nk in n_strs + n_ints:
            langs = sorted(tree[tk][nk].keys())

            def _leaf_off(lk: int, cur_tk=tk, cur_nk=nk) -> int:
                nonlocal data_idx
                de_off = data_entries_off + data_idx * 16
                data_idx += 1
                rel, sz = leaf_data_off[(cur_tk, cur_nk, lk)]
                struct.pack_into("<IIII", rsrc, de_off, rsrc_va + rel, sz, 1200, 0)
                return de_off

            write_dir(lang_dirs[(tk, nk)], langs, _leaf_off)

    rsrc[str_pool_off : str_pool_off + len(str_pool)] = str_pool
    rsrc[payloads_off : payloads_off + len(payload_buf)] = payload_buf

    # PE32 headers (512-byte aligned header + .rsrc section)
    hdr_size = 0x200
    pe_off = 0x80
    opt_size = 224  # standard PE32 optional header with 16 data directories
    sec_off = pe_off + 24 + opt_size

    pe = bytearray(hdr_size + len(rsrc))
    pe[0:2] = b"MZ"
    struct.pack_into("<I", pe, 0x3C, pe_off)
    pe[pe_off : pe_off + 4] = b"PE\x00\x00"
    struct.pack_into("<HHIIIHH", pe, pe_off + 4, 0x014C, 1, 0, 0, 0, opt_size, 0x0102)
    opt_off = pe_off + 24
    struct.pack_into("<H", pe, opt_off, 0x10B)  # PE32 magic
    struct.pack_into("<I", pe, opt_off + 92, 16)  # NumberOfRvaAndSizes
    struct.pack_into("<II", pe, opt_off + 96 + 2 * 8, rsrc_va, len(rsrc))

    pe[sec_off : sec_off + 8] = b".rsrc\x00\x00\x00"
    struct.pack_into("<IIII", pe, sec_off + 8, len(rsrc), rsrc_va, len(rsrc), hdr_size)
    struct.pack_into("<I", pe, sec_off + 36, 0x40000040)
    pe[hdr_size:] = rsrc
    return bytes(pe)


def test_synthetic_pe32_nub_and_icon_pipeline_without_office(tmp_path: Path) -> None:
    from tools.rea_extract.icon_dump import extract_icons
    from tools.rea_extract.nub_ui_dump import extract_ui_specs
    from tools.rea_extract.pe_reader import RT_GROUP_ICON, RT_ICON, PeFile

    office_dir = tmp_path / "SyntheticOffice16"
    (office_dir / "1066").mkdir(parents=True)

    png_16 = _pack_png_16x16()
    grp_bytes = struct.pack("<HHH", 0, 1, 1) + struct.pack(
        "<BBBBHHIH", 16, 16, 0, 0, 1, 32, len(png_16), 101
    )

    excel_pe_bytes = _build_synthetic_pe32(
        {
            ("UIFILE", 13000, 1033): _pack_nub_uifile(
                ["Microsoft.Excel.Workbook", "BackstageSaveAsButton", "StandardItems", "Bold", "Microsoft.Excel.DataGrid"]
            ),
            ("UIFILE", 13001, 1033): _pack_nub_uifile(["MajorItems", "CopyToClipboardButton"]),
            (RT_ICON, 101, 1033): png_16,
            (RT_GROUP_ICON, 257, 1033): grp_bytes,
        }
    )
    common_pe_bytes = _build_synthetic_pe32(
        {
            ("UIFILE", 101, 1033): _pack_nub_uifile(["netuidialog", "Italic", "ZoomScaleDialog"]),
        }
    )
    xlicons_pe_bytes = _build_synthetic_pe32(
        {
            (RT_ICON, 101, 1033): png_16,
            (RT_GROUP_ICON, 257, 1033): grp_bytes,
        }
    )
    vi_pe_bytes = _build_synthetic_pe32(
        {
            (221, 1, 1066): b"\x18\x01\x00\x00",
            (998, 680, 1066): b"\x8f\x00\x9a\x00",
            (234, 1, 1033): "Trang tính".encode("utf-16-le"),
        }
    )

    (office_dir / "EXCEL.EXE").write_bytes(excel_pe_bytes)
    (office_dir / "XLINTL32.COMMON.DLL").write_bytes(common_pe_bytes)
    (office_dir / "XLICONS.EXE").write_bytes(xlicons_pe_bytes)
    (office_dir / "1066" / "XLINTL32.DLL").write_bytes(vi_pe_bytes)

    pe = PeFile.open(office_dir / "EXCEL.EXE")
    assert pe.is_pe32 is True
    assert pe.summary()["resource_count"] == 4

    spec_out = tmp_path / "excel_spec"
    icons_out = tmp_path / "icons"

    ui_result = extract_ui_specs(office_dir, spec_out)
    assert ui_result["sources"]["EXCEL.EXE"]["uifile_count"] == 2
    assert ui_result["sources"]["XLINTL32.COMMON.DLL"]["uifile_count"] == 1
    assert ui_result["sources"]["1066/XLINTL32.DLL"]["id_221_count"] == 1
    assert ui_result["sources"]["1066/XLINTL32.DLL"]["id_998_count"] == 1
    assert ui_result["sources"]["1066/XLINTL32.DLL"]["id_234_count"] == 1

    ribbon_data = json.loads((spec_out / "ribbon_commands.json").read_text(encoding="utf-8"))
    assert ribbon_data["app_icon"] == "resources/icons/excel_257.ico"
    assert ribbon_data["qat"][0]["nub_token"] == "BackstageSaveAsButton"
    assert ribbon_data["qat"][0]["icon"] is None
    assert ribbon_data["qat"][0]["icon_key"] == "save"

    icon_count = extract_icons(office_dir, icons_out)
    assert icon_count == 2
    for ico_path in sorted(icons_out.glob("*.ico")):
        with Image.open(ico_path) as img:
            img.verify()


def test_worksheet_function_builder_preserves_legacy_pairs_and_exact_categories() -> None:
    from tools.rea_extract.typelib_dump import _build_worksheet_functions

    sample_methods = [
        {"name": n, "invkind": "func", "c_params_opt": 0, "return_type": "R8", "params": []}
        for n in (
            "NormDist",
            "Norm_Dist",
            "NormInv",
            "Norm_Inv",
            "NormSDist",
            "Norm_S_Dist",
            "NormSInv",
            "Norm_S_Inv",
            "LogNormDist",
            "LogNorm_Dist",
            "AccrInt",
            "WorkDay_Intl",
            "ChiSq_Dist",
            "Gamma_Dist",
            "StockHistory",
            "MInverse",
            "DAverage",
            "Combina",
        )
    ]
    built = {fn["name"]: fn for fn in _build_worksheet_functions(sample_methods)}

    for legacy, modern in (
        ("NORMDIST", "NORM.DIST"),
        ("NORMINV", "NORM.INV"),
        ("NORMSDIST", "NORM.S.DIST"),
        ("NORMSINV", "NORM.S.INV"),
        ("LOGNORMDIST", "LOGNORM.DIST"),
    ):
        assert legacy in built, f"Missing legacy function {legacy}"
        assert modern in built, f"Missing modern function {modern}"

    expected_categories = {
        "ACCRINT": "Financial",
        "WORKDAY.INTL": "Date & Time",
        "CHISQ.DIST": "Statistical",
        "GAMMA.DIST": "Statistical",
        "STOCKHISTORY": "Financial",
        "MINVERSE": "Math & Trig",
        "DAVERAGE": "Database",
        "COMBINA": "Math & Trig",
    }
    for fn_name, expected_cat in expected_categories.items():
        assert built[fn_name]["category"] == expected_cat, fn_name


def test_missing_office_path_raises_file_not_found(tmp_path: Path) -> None:
    from hms_excel.spec_loader import SpecLoader
    from tools.rea_extract.icon_dump import extract_icons
    from tools.rea_extract.nub_ui_dump import extract_ui_specs
    from tools.rea_extract.typelib_dump import extract_typelib

    with pytest.raises(FileNotFoundError):
        extract_typelib(Path("Z:/missing/EXCEL.EXE"), tmp_path / "typelib.json")

    with pytest.raises(FileNotFoundError):
        extract_ui_specs(Path("Z:/missing/Office16"), tmp_path / "spec")

    with pytest.raises(FileNotFoundError):
        extract_icons(Path("Z:/missing/Office16"), tmp_path / "icons")

    with pytest.raises(FileNotFoundError):
        SpecLoader.load(Path("Z:/missing/spec"))


def test_default_spec_loader_loads_committed_bundle() -> None:
    from hms_excel.spec_loader import ExcelUiSpec, SpecLoader

    spec = SpecLoader.default()
    assert isinstance(spec, ExcelUiSpec)
    assert spec.typelib_type_count == 1036
    assert spec.app_icon == "resources/icons/hms_ecell.ico"
    assert "XlCalculation" in spec.enums

    fn_names = set(spec.worksheet_function_names())
    for required in (
        "SUM",
        "AVERAGE",
        "VLOOKUP",
        "IF",
        "INDEX",
        "MATCH",
        "NORMDIST",
        "NORM.DIST",
        "NORMINV",
        "NORM.INV",
        "NORMSDIST",
        "NORM.S.DIST",
        "NORMSINV",
        "NORM.S.INV",
        "LOGNORMDIST",
        "LOGNORM.DIST",
    ):
        assert required in fn_names, f"Missing {required}"

    expected_categories = {
        "ACCRINT": "Financial",
        "WORKDAY.INTL": "Date & Time",
        "CHISQ.DIST": "Statistical",
        "GAMMA.DIST": "Statistical",
        "STOCKHISTORY": "Financial",
        "MINVERSE": "Math & Trig",
        "DAVERAGE": "Database",
        "COMBINA": "Math & Trig",
    }
    for fn_name, expected_cat in expected_categories.items():
        fn = spec.get_function(fn_name)
        assert fn is not None
        assert fn.category == expected_cat

    tok_set = set(spec.extracted_tokens)
    for cmd in spec.qat_commands:
        assert cmd.icon is None
        assert cmd.icon_key
        assert cmd.nub_token in tok_set
    assert spec.qat_commands[0].nub_token != "StandardItems"
    for tab in spec.ribbon_tabs:
        for grp in tab.groups:
            for cmd in grp.commands:
                assert cmd.icon is None
                assert cmd.icon_key
                assert cmd.nub_token in tok_set


@SKIP_IF_NO_OFFICE16
def test_typelib_dump_captures_core_excel_interfaces_and_functions(tmp_path: Path) -> None:
    from tools.rea_extract.typelib_dump import extract_typelib

    result = extract_typelib(EXCEL_EXE, tmp_path / "typelib.json")

    assert result["type_info_count"] == 1036
    type_names = {entry["name"] for entry in result["type_infos"]}
    for required in ("_Application", "_Workbook", "_Worksheet", "Range", "WorksheetFunction", "XlCalculation"):
        assert required in type_names

    wf_path = tmp_path / "worksheet_functions.json"
    assert wf_path.exists()
    wf_data = json.loads(wf_path.read_text(encoding="utf-8"))
    worksheet_functions = wf_data["functions"]
    assert len(worksheet_functions) > 300
    fn_by_name = {fn["name"].upper(): fn for fn in worksheet_functions}
    assert {
        "SUM",
        "AVERAGE",
        "VLOOKUP",
        "IF",
        "INDEX",
        "MATCH",
        "NORMDIST",
        "NORM.DIST",
        "NORMINV",
        "NORM.INV",
        "NORMSDIST",
        "NORM.S.DIST",
        "NORMSINV",
        "NORM.S.INV",
        "LOGNORMDIST",
        "LOGNORM.DIST",
    }.issubset(fn_by_name.keys())
    assert all(fn["name"][0].isalpha() for fn in worksheet_functions)
    assert not any(fn["name"].startswith("DUMMY") for fn in worksheet_functions)
    assert all(fn["category"] != "Worksheet" for fn in worksheet_functions)


@SKIP_IF_NO_OFFICE16
def test_nub_and_icon_extraction_produces_valid_assets(tmp_path: Path) -> None:
    from tools.rea_extract.icon_dump import extract_icons
    from tools.rea_extract.nub_ui_dump import extract_ui_specs

    spec_out = tmp_path / "excel_spec"
    icons_out = tmp_path / "icons"

    ui_result = extract_ui_specs(OFFICE16_DIR, spec_out)
    assert ui_result["sources"]["EXCEL.EXE"]["uifile_count"] == 15
    assert ui_result["sources"]["XLINTL32.COMMON.DLL"]["uifile_count"] == 344
    assert (spec_out / "ui_uifile_index.json").exists()

    ribbon_path = spec_out / "ribbon_commands.json"
    assert ribbon_path.exists()
    ribbon_data = json.loads(ribbon_path.read_text(encoding="utf-8"))
    assert ribbon_data["app_icon"] == "resources/icons/excel_257.ico"
    tab_names = [tab["label"] for tab in ribbon_data["tabs"]]
    assert tab_names == ["Home", "Insert", "Page Layout", "Formulas", "Data", "Review", "View", "Help", "Developer"]
    tok_set = set(ribbon_data["extracted_tokens"])
    assert len(tok_set) > 0
    assert ribbon_data["qat"][0]["nub_token"] in tok_set
    assert ribbon_data["qat"][0]["nub_token"] != "StandardItems"

    icon_count = extract_icons(OFFICE16_DIR, icons_out)
    assert icon_count >= 50
    ico_files = sorted(icons_out.glob("*.ico"))
    assert len(ico_files) == icon_count
    assert (icons_out / "icon_index.json").exists()

    for ico_path in ico_files:
        with Image.open(ico_path) as img:
            img.verify()


@SKIP_IF_NO_OFFICE16
def test_spec_loader_loads_extracted_bundle(tmp_path: Path) -> None:
    from hms_excel.spec_loader import ExcelUiSpec, SpecLoader
    from tools.rea_extract.run_all import run_extraction

    spec_dir = tmp_path / "excel_spec"
    icons_dir = tmp_path / "icons"
    run_extraction(office_dir=OFFICE16_DIR, spec_dir=spec_dir, icons_dir=icons_dir)

    spec = SpecLoader.load(spec_dir)
    assert isinstance(spec, ExcelUiSpec)
    assert spec.typelib_type_count == 1036
    assert spec.app_icon == "resources/icons/excel_257.ico"
    assert "VLOOKUP" in spec.worksheet_function_names()
    assert [tab.label for tab in spec.ribbon_tabs] == [
        "Home",
        "Insert",
        "Page Layout",
        "Formulas",
        "Data",
        "Review",
        "View",
        "Help",
        "Developer",
    ]
    assert "XlCalculation" in spec.enums

"""The vbaProject.bin writer: compression, encryption, container and the built workbook."""
import io
import os
import random
import zipfile

import pytest

from wfm.vba_project import build_vba_project, compress, decompress, decrypt, encrypt

olefile = pytest.importorskip("olefile")


@pytest.mark.parametrize("size", [0, 1, 3, 100, 4095, 4096, 4097, 20000])
def test_compression_round_trip(size):
    rng = random.Random(size)
    text = bytes(rng.choice(b"Dim x As Long\r\n    ") for _ in range(size))
    assert decompress(compress(text)) == text


def test_incompressible_chunks_round_trip():
    data = os.urandom(8192)  # two full raw chunks
    assert decompress(compress(data)) == data


def test_decrypts_values_written_by_excel():
    # PROJECT stream values from an Excel-made vbaProject.bin (XlsxWriter's examples folder)
    project_id = "{8D807122-0657-42C8-BC6F-4B5FD08031C9}"
    assert decrypt("DBD966ECE4F0E4F0E4F0E4F0", project_id) == bytes(4)  # CMG: not protected
    assert decrypt("5557E86E18E919E919E9", project_id) == b"\x00"       # DPB: no password
    assert decrypt("CFCD72F0961011111111EE", project_id) == b"\xff"     # GC: visible


@pytest.mark.parametrize("seed", range(0, 256, 17))
def test_encryption_round_trip(seed):
    pid = "{021E1BBA-5039-5075-9C5D-DF0712695E87}"
    for data in (bytes(4), b"\x00", b"\xff"):
        assert decrypt(encrypt(pid, data, seed), pid) == data


def test_built_project_streams():
    module = 'Attribute VB_Name = "modHello"\nPublic Sub Hello()\n    MsgBox "hi"\nEnd Sub\n'
    blob = build_vba_project({"modHello": module}, ["Sheet1", "Sheet2"])
    ole = olefile.OleFileIO(io.BytesIO(blob))
    names = {"/".join(e) for e in ole.listdir()}
    assert {"PROJECT", "PROJECTwm", "VBA/_VBA_PROJECT", "VBA/dir", "VBA/ThisWorkbook", "VBA/Sheet1",
            "VBA/Sheet2", "VBA/modHello"} <= names
    assert ole.openstream("VBA/_VBA_PROJECT").read() == bytes([0xCC, 0x61, 0xFF, 0xFF, 0, 0, 0])
    source = decompress(ole.openstream("VBA/modHello").read()).decode("cp1252")
    assert source == module.replace("\n", "\r\n")
    project = ole.openstream("PROJECT").read().decode("cp1252")
    assert "Module=modHello" in project and "Document=Sheet2/&H00000000" in project


def test_workbook_carries_the_project(workbook_path):
    with zipfile.ZipFile(workbook_path) as z:
        assert "xl/vbaProject.bin" in z.namelist()
        workbook_xml = z.read("xl/workbook.xml").decode()
        assert 'codeName="ThisWorkbook"' in workbook_xml
        ole = olefile.OleFileIO(io.BytesIO(z.read("xl/vbaProject.bin")))
        modules = {e[1] for e in ole.listdir() if e[0] == "VBA"}
        assert {"modDailyReport", "modErlangC", "ThisWorkbook"} <= modules

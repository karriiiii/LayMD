import os
from pathlib import Path

import pytest

from lmd import build, pack, unpack
from lmd.output import atomic_output

SAMPLE = Path(__file__).resolve().parents[1] / "examples/sample_report"


def _dacl_sddl(path: Path) -> str:
    """Return the access-control SDDL string for a file or directory on Windows."""
    import ctypes
    from ctypes import wintypes

    se_file_object = 1
    dacl_security_information = 0x00000004
    sddl_revision_1 = 1

    advapi32 = ctypes.WinDLL("advapi32", use_last_error=True)
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)

    advapi32.GetNamedSecurityInfoW.argtypes = [
        wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD,
        ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p,
        ctypes.POINTER(ctypes.c_void_p),
    ]
    advapi32.GetNamedSecurityInfoW.restype = wintypes.DWORD
    advapi32.ConvertSecurityDescriptorToStringSecurityDescriptorW.argtypes = [
        ctypes.c_void_p, wintypes.DWORD, wintypes.DWORD,
        ctypes.POINTER(wintypes.LPWSTR), ctypes.POINTER(wintypes.ULONG),
    ]
    advapi32.ConvertSecurityDescriptorToStringSecurityDescriptorW.restype = wintypes.BOOL
    kernel32.LocalFree.argtypes = [ctypes.c_void_p]
    kernel32.LocalFree.restype = ctypes.c_void_p

    sd = ctypes.c_void_p()
    err = advapi32.GetNamedSecurityInfoW(
        str(path), se_file_object, dacl_security_information,
        None, None, None, None, ctypes.byref(sd),
    )
    if err != 0:
        raise ctypes.WinError(err)
    try:
        sddl = wintypes.LPWSTR()
        ok = advapi32.ConvertSecurityDescriptorToStringSecurityDescriptorW(
            sd, sddl_revision_1, dacl_security_information,
            ctypes.byref(sddl), None,
        )
        if not ok:
            raise ctypes.WinError(ctypes.get_last_error())
        try:
            return sddl.value
        finally:
            kernel32.LocalFree(sddl)
    finally:
        kernel32.LocalFree(sd)


def test_output_failure_preserves_original_and_cleans_up(tmp_path):
    output = tmp_path / "existing.docx"
    output.write_bytes(b"original")
    with pytest.raises(OSError, match="interrupted"):
        with atomic_output(output) as stream:
            assert Path(stream.name).parent == output.parent
            stream.write(b"partial")
            raise OSError("interrupted")
    assert output.read_bytes() == b"original"
    assert list(tmp_path.iterdir()) == [output]


@pytest.mark.skipif(os.name != "nt", reason="Windows file and directory ACLs")
def test_outputs_inherit_the_same_permissions_as_sibling_files(tmp_path):
    folder = tmp_path / "published"
    folder.mkdir()
    (folder / "reference").write_bytes(b"reference")
    archive = pack(SAMPLE, folder / "report.lmd")
    build(archive, folder / "report.docx")
    unpack(archive, folder / "new")
    (folder / "empty").mkdir()
    unpack(archive, folder / "empty")

    # Compare DACLs via Win32 API without spawning powershell.exe or relying on account names/SIDs.
    expected = _dacl_sddl(folder / "reference")
    assert expected.startswith("D:")
    for rel in (
        "report.lmd",
        "report.docx",
        "new/manifest.yaml",
        "empty/manifest.yaml",
        "new/assets/loans.png",
        "empty/assets/loans.png",
    ):
        assert _dacl_sddl(folder / rel) == expected, f"Unexpected permissions on {rel}"
    assert _dacl_sddl(folder / "new") == _dacl_sddl(folder / "empty")

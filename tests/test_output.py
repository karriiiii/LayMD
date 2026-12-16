import os
import subprocess
from pathlib import Path

import pytest

from lmd import build, pack, unpack
from lmd.output import atomic_output

SAMPLE = Path(__file__).resolve().parents[1] / "examples/sample_report"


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

    # Compare DACLs without depending on specific local account names or SIDs.
    check = r"""
    $ErrorActionPreference = 'Stop'
    function Get-AccessRules([string]$Path) {
        (Get-Acl -LiteralPath $Path).GetSecurityDescriptorSddlForm('Access')
    }
    $expected = Get-AccessRules 'reference'
    foreach ($path in 'report.lmd', 'report.docx', 'new/manifest.yaml', 'empty/manifest.yaml',
             'new/assets/loans.png', 'empty/assets/loans.png') {
        if ((Get-AccessRules $path) -ne $expected) {
            throw "Unexpected permissions on $path"
        }
    }
    if ((Get-AccessRules 'new') -ne (Get-AccessRules 'empty')) {
        throw 'Unexpected permissions on the extracted directory'
    }
    """
    subprocess.run(["powershell.exe", "-NoProfile", "-Command", check], cwd=folder, check=True)

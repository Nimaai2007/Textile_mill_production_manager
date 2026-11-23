import hashlib
import os
import re
import shutil
import zipfile
from pathlib import Path

import pytest

FIXTURE = Path(__file__).parent / "fixtures" / "Prodn particulars.xlsx"
FIXTURE_SHA = hashlib.sha256(FIXTURE.read_bytes()).hexdigest()


@pytest.fixture(scope="session", autouse=True)
def fixture_must_stay_untouched():
    """Guard: no test may ever modify the reference workbook."""
    yield
    assert hashlib.sha256(FIXTURE.read_bytes()).hexdigest() == FIXTURE_SHA, "reference fixture was modified!"


@pytest.fixture
def wb_path(tmp_path):
    p = tmp_path / "work" / "Prodn particulars.xlsx"
    p.parent.mkdir()
    shutil.copy2(FIXTURE, p)
    return p


@pytest.fixture
def svc(tmp_path):
    from app.service import Service
    return Service(tmp_path / "data")


@pytest.fixture
def registered(svc, wb_path):
    return svc, svc.register(wb_path), wb_path


def external_edit(path: Path, coord: str, new_value: float):
    """Simulate Excel saving a changed constant: patch the XML, write a temp file, rename over the original."""
    with zipfile.ZipFile(path) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    tmp = path.with_name("~tmp_save.xlsx")
    with zipfile.ZipFile(tmp, "w") as out:
        for info, data in items:
            if info.filename == "xl/worksheets/sheet1.xml":
                s = data.decode()
                s2, n = re.subn(rf'(<c r="{coord}"[^>]*>)<v>[^<]*</v>', rf"\g<1><v>{new_value}</v>", s)
                assert n == 1
                data = s2.encode()
            out.writestr(info, data)
    os.replace(tmp, path)
    st = path.stat()
    os.utime(path, (st.st_atime, st.st_mtime + 5))  # make the change unmistakable to mtime checks

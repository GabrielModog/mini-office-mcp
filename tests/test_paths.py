from pathlib import Path

import pytest

from mini_office_mcp.core import paths
from mini_office_mcp.core.errors import OfficeError
from mini_office_mcp.server.app import build_instructions
from mini_office_mcp.spreadsheet import service as s

HOST = "C:\\Users\\me\\Docs"


@pytest.fixture
def mapped(tmp_path, monkeypatch) -> Path:
    """Simulate the container: tmp_path plays /data, HOST is the folder mounted there."""
    monkeypatch.setenv(paths.ROOT_ENV, str(tmp_path))
    monkeypatch.setenv(paths.HOST_ROOT_ENV, HOST)
    return tmp_path.resolve()


def test_to_local_maps_host_paths(mapped):
    assert Path(paths.to_local(HOST + "\\a\\b.xlsx")) == mapped / "a" / "b.xlsx"
    assert Path(paths.to_local("c:/users/ME/docs/x.xlsx")) == mapped / "x.xlsx"  # case and slashes ignored
    assert Path(paths.to_local(HOST)) == mapped
    assert paths.to_local("relative/file.xlsx") == "relative/file.xlsx"


def test_to_local_rejects_other_host_paths(mapped):
    with pytest.raises(OfficeError, match="outside the allowed folder"):
        paths.to_local("C:\\Users\\me\\DocsOther\\x.xlsx")
    with pytest.raises(OfficeError, match="outside the allowed folder"):
        paths.resolve("D:\\x.xlsx", must_exist=False)


def test_display_maps_back(mapped):
    assert paths.display(mapped / "a" / "b.xlsx") == HOST + "\\a\\b.xlsx"
    assert paths.display(mapped) == HOST
    outside = Path("/elsewhere/file.xlsx")
    assert paths.display(outside) == str(outside)


def test_display_keeps_forward_slashes(mapped, monkeypatch):
    monkeypatch.setenv(paths.HOST_ROOT_ENV, "/home/me/docs/")
    assert paths.display(mapped / "x.docx") == "/home/me/docs/x.docx"
    assert Path(paths.to_local("/home/me/docs/x.docx")) == mapped / "x.docx"


def test_tools_accept_and_return_host_paths(mapped):
    result = s.create_workbook(HOST + "\\new.xlsx")
    assert (mapped / "new.xlsx").is_file()
    assert result["path"] == HOST + "\\new.xlsx"
    s.write_cell(HOST + "\\new.xlsx", 42, cell="A1")
    assert s.read_cell("new.xlsx", cell="A1")["value"] == 42  # relative to the root works too


def test_not_found_message_uses_host_path(mapped):
    with pytest.raises(OfficeError, match=r"C:\\Users\\me\\Docs\\missing\.xlsx"):
        s.list_sheets(HOST + "\\missing.xlsx")


def test_instructions_name_the_folder(mapped):
    assert HOST in build_instructions()


def test_no_mapping_without_host_root(tmp_path, monkeypatch):
    monkeypatch.delenv(paths.HOST_ROOT_ENV, raising=False)
    monkeypatch.setenv(paths.ROOT_ENV, str(tmp_path))
    assert paths.to_local("C:\\x.xlsx") == "C:\\x.xlsx"
    assert paths.display(tmp_path / "x.xlsx") == str(tmp_path / "x.xlsx")

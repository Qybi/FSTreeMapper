import os
from folder_lister.models import Record, is_hidden_or_system


def test_record_fields():
    from datetime import datetime
    r = Record(
        name="a.txt", full_path="/x/a.txt", type=".txt", size=3,
        modified=datetime(2026, 1, 1), depth=1, file_count=None, is_dir=False,
    )
    assert r.name == "a.txt"
    assert r.file_count is None
    assert r.is_dir is False


def test_skip_dotfiles_and_temp(tmp_path):
    (tmp_path / ".hidden").write_text("x")
    (tmp_path / "~$doc.docx").write_text("x")
    (tmp_path / "Thumbs.db").write_text("x")
    (tmp_path / "keep.txt").write_text("x")
    skipped = set()
    kept = set()
    with os.scandir(tmp_path) as it:
        for e in it:
            (skipped if is_hidden_or_system(e) else kept).add(e.name)
    assert kept == {"keep.txt"}
    assert {".hidden", "~$doc.docx", "Thumbs.db"} <= skipped

from folder_lister.scanner import scan


def build_tree(tmp_path):
    # root/a.txt ("abc"=3B), root/sub/b.txt ("bb"=2B), plus skipped items
    (tmp_path / "a.txt").write_text("abc")
    sub = tmp_path / "sub"
    sub.mkdir()
    (sub / "b.txt").write_text("bb")
    (tmp_path / ".hidden").write_text("zzz")
    (tmp_path / "~$tmp.docx").write_text("zzz")
    return tmp_path


def test_scan_structure_and_order(tmp_path):
    build_tree(tmp_path)
    records, skipped = scan(str(tmp_path))
    assert skipped == 0
    # Order: root, a.txt (file before dir, alpha), sub, b.txt
    names = [r.name for r in records]
    assert names == [tmp_path.name, "a.txt", "sub", "b.txt"]


def test_scan_fields(tmp_path):
    build_tree(tmp_path)
    records, _ = scan(str(tmp_path))
    by_name = {r.name: r for r in records}

    root = by_name[tmp_path.name]
    assert root.is_dir and root.depth == 0
    assert root.file_count == 2      # a.txt + sub
    assert root.size == 5            # 3 + 2 recursive

    a = by_name["a.txt"]
    assert not a.is_dir and a.depth == 1 and a.size == 3 and a.type == ".txt"
    assert a.file_count is None

    sub = by_name["sub"]
    assert sub.is_dir and sub.depth == 1 and sub.file_count == 1 and sub.size == 2

    b = by_name["b.txt"]
    assert b.depth == 2 and b.size == 2


def test_progress_callback(tmp_path):
    build_tree(tmp_path)
    seen = []
    scan(str(tmp_path), on_progress=lambda c: seen.append(c))
    assert seen == [1, 2, 3, 4]  # one bump per emitted record

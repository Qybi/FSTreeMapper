from folder_lister.sizefmt import human_size


def test_bytes():
    assert human_size(0) == "0 B"
    assert human_size(500) == "500 B"


def test_kb():
    assert human_size(1024) == "1.0 KB"
    assert human_size(1536) == "1.5 KB"


def test_mb_gb():
    assert human_size(1048576) == "1.0 MB"
    assert human_size(5 * 1024 ** 3) == "5.0 GB"

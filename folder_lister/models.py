from dataclasses import dataclass
from datetime import datetime
from typing import Optional


@dataclass
class Record:
    name: str
    full_path: str
    type: str            # "Folder" or extension like ".pdf" / "(none)"
    size: int            # bytes; folders carry recursive total
    modified: datetime
    depth: int           # root = 0
    file_count: Optional[int]  # folders: direct child count; files: None
    is_dir: bool


_SKIP_NAMES = {"Thumbs.db", "desktop.ini"}
_FILE_ATTRIBUTE_HIDDEN = 0x2
_FILE_ATTRIBUTE_SYSTEM = 0x4


def is_hidden_or_system(entry) -> bool:
    """True if a DirEntry is a hidden/system/temp item that should be skipped."""
    name = entry.name
    if name.startswith(".") or name.startswith("~$"):
        return True
    if name in _SKIP_NAMES:
        return True
    try:
        attrs = entry.stat(follow_symlinks=False).st_file_attributes
        if attrs & (_FILE_ATTRIBUTE_HIDDEN | _FILE_ATTRIBUTE_SYSTEM):
            return True
    except (AttributeError, OSError):
        pass  # st_file_attributes only exists on Windows
    return False

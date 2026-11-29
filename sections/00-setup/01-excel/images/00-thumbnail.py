"""0-1 サムネ: ZIP のブロックを外す → コンテンツの有効化 → マクロが動く（SOURCE-PATH-GOAL）。"""
import pathlib
import sys
sys.path.insert(0, str(next(p / ".claude/skills/genfig" for p in pathlib.Path(__file__).resolve().parents if (p / ".claude/skills/genfig").is_dir())))
from genfig import Canvas

c = Canvas(760, 260)
zip_ = c.node(120, 130, "ZIP のブロックを外す", emoji_cp="1f513", label_scale="label")    # 🔓
enable = c.node(380, 130, "コンテンツの有効化", emoji_cp="1f6e1", label_scale="label")   # 🛡️
book = c.node(640, 130, ".xlsm のマクロが動く", emoji_cp="1f4ca", label_scale="label")  # 📊
c.link(zip_, enable)
c.link(enable, book)
c.save("00-thumbnail.svg")

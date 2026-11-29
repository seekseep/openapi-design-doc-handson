"""0-2 サムネ: Node.js（LTS）と VS Code がそろうと、第 2 章で型を作る準備ができる（MERGING）。"""
import pathlib
import sys
sys.path.insert(0, str(next(p / ".claude/skills/genfig" for p in pathlib.Path(__file__).resolve().parents if (p / ".claude/skills/genfig").is_dir())))
from genfig import Canvas

c = Canvas(760, 320)
node = c.node(150, 85, "Node.js（LTS）", emoji_cp="1f4e6", label_scale="label")     # 📦
code = c.node(150, 235, "VS Code", emoji_cp="1f4dd", label_scale="label")          # 📝
ok = c.node(590, 160, "型を作る準備ができた", emoji_cp="2705", label_scale="label")    # ✅
c.link(node, ok)
c.link(code, ok)
c.save("00-thumbnail.svg")

"""Assemble the notebook from cell-delimited source parts ('# %%' code cells, '# %% [markdown]' text cells)."""
import re, sys, nbformat
from pathlib import Path
out, parts = Path(sys.argv[1]), sys.argv[2:]
nb = nbformat.v4.new_notebook()
cells = []
for p in parts:
    chunks = re.split(r'(?m)^(# %%.*)$', Path(p).read_text())
    for i in range(1, len(chunks), 2):
        head, body = chunks[i], chunks[i + 1].strip("\n")
        if "[markdown]" in head:
            text = "\n".join(l[2:] if l.startswith("# ") else l.lstrip("#") for l in body.split("\n"))
            cells.append(nbformat.v4.new_markdown_cell(text.strip("\n")))
        elif body.strip():
            cells.append(nbformat.v4.new_code_cell(body))
nb.cells = cells
nb.metadata["kernelspec"] = {"display_name": "Python 3", "language": "python", "name": "python3"}
nbformat.write(nb, out)
print(len(cells), "cells ->", out)

"""Полный прогон проекта без Jupyter UI (аналог Restart Kernel → Run All).

    python src/run_notebooks.py                       # ноутбуки 01–05
    python src/run_notebooks.py --all                 # скачать данные (если нет) → 01–05 → дэшборд → отчёт,
                                                      # и сохранить выводы ячеек прямо в .ipynb (видно на GitHub)
Флаги по отдельности: --download, --dashboard, --report, --save-outputs.

Каждый ноутбук исполняется в СВОЁМ чистом пространстве имён — как после
перезапуска ядра, поэтому скрытые зависимости между ноутбуками всплывут.
"""

from __future__ import annotations

import argparse
import ast
import base64
import contextlib
import io
import json
import os
import sys
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

NOTEBOOKS = [
    "01_ingest_profile.ipynb",
    "02_clean.ipynb",
    "03_transform_eda.ipynb",
    "04_inference_tests.ipynb",
    "05_models.ipynb",
]


def _rich(obj) -> dict:
    """Представление объекта как в Jupyter: text/plain (+ text/html для таблиц)."""
    data = {"text/plain": repr(obj)}
    if hasattr(obj, "to_html"):
        try:
            data["text/html"] = obj.to_html(max_rows=40)
        except Exception:
            pass
    return data


def run_notebook(path: Path, save_outputs: bool = False) -> None:
    nb = json.loads(path.read_text(encoding="utf-8"))
    outputs_for_cell: list = []

    def display(*objs):
        for obj in objs:
            outputs_for_cell.append({"output_type": "display_data", "data": _rich(obj), "metadata": {}})
            if not save_outputs:
                print(obj)

    ns = {"__name__": "__main__", "display": display}
    counter = 0
    for i, cell in enumerate(nb.get("cells", []), start=1):
        if cell.get("cell_type") != "code":
            continue
        src = "".join(cell.get("source", []))
        counter += 1
        outputs_for_cell = []
        buf = io.StringIO()
        try:
            tree = ast.parse(src)
            last_expr = tree.body.pop() if tree.body and isinstance(tree.body[-1], ast.Expr) else None
            with contextlib.redirect_stdout(buf) if save_outputs else contextlib.nullcontext():
                exec(compile(tree, f"{path.name}:cell{i}", "exec"), ns)
                if last_expr is not None:
                    value = eval(compile(ast.Expression(last_expr.value), f"{path.name}:cell{i}", "eval"), ns)
                    if value is not None and not save_outputs:
                        print(value)
        except Exception as exc:
            raise RuntimeError(f"{path.name}, ячейка {i}: {exc}") from exc

        if save_outputs:
            outs = []
            if buf.getvalue():
                outs.append({"output_type": "stream", "name": "stdout", "text": buf.getvalue()})
                print(buf.getvalue(), end="")
            outs.extend(outputs_for_cell)
            for num in plt.get_fignums():
                png = io.BytesIO()
                plt.figure(num).savefig(png, format="png", dpi=80, bbox_inches="tight")
                outs.append({"output_type": "display_data", "metadata": {},
                             "data": {"image/png": base64.b64encode(png.getvalue()).decode(), "text/plain": "<Figure>"}})
            if last_expr is not None and value is not None:
                outs.append({"output_type": "execute_result", "execution_count": counter, "metadata": {},
                             "data": _rich(value)})
            cell["outputs"] = outs
            cell["execution_count"] = counter
        plt.close("all")

    if save_outputs:
        path.write_text(json.dumps(nb, ensure_ascii=False, indent=1), encoding="utf-8")


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--download", action="store_true")
    ap.add_argument("--dashboard", action="store_true")
    ap.add_argument("--report", action="store_true")
    ap.add_argument("--save-outputs", action="store_true")
    ap.add_argument("--all", action="store_true")
    args = ap.parse_args()
    if args.all:
        args.download = args.dashboard = args.report = args.save_outputs = True

    os.environ.setdefault("PYTHONIOENCODING", "utf-8")
    os.chdir(ROOT)
    plt.show = lambda *a, **k: None

    if args.download:
        from src.download_data import download
        download()

    for name in NOTEBOOKS:
        print(f"\n==================== {name} ====================")
        run_notebook(ROOT / "notebooks" / name, save_outputs=args.save_outputs)

    if args.dashboard:
        from src.build_pptx_dashboard import build
        build()
    if args.report:
        from src.build_report import build as build_report
        build_report()
    print("\nготово")


if __name__ == "__main__":
    main()

"""Run an original crawler with the UI's year and job directory."""
import argparse
import ast
import tokenize
from pathlib import Path

SCRIPTS = {"query": "02_篩選報告書.py", "download": "03_下載PDF.py"}


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("step", choices=SCRIPTS)
    parser.add_argument("year", type=int)
    parser.add_argument("directory", type=Path)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    output = args.output.resolve()
    settings = {"YEAR": ast.Constant(args.year)}
    paths = (
        {"OUTPUT_DIR": output / "查詢資料"}
        if args.step == "query" else
        {
            "INPUT_CSV": output / "本批下載清單.csv",
            "SAVE_DIR": output / "PDF",
            "LOG_PATH": output / "下載紀錄.csv",
        }
    )
    for name, path in paths.items():
        settings[name] = ast.Call(
            func=ast.Name(id="Path", ctx=ast.Load()),
            args=[ast.Constant(str(path))], keywords=[],
        )

    source = Path(__file__).resolve().with_name(SCRIPTS[args.step])
    with tokenize.open(source) as file:
        tree = ast.parse(file.read(), filename=str(source))

    for node in tree.body:
        if isinstance(node, ast.Assign) and len(node.targets) == 1:
            target = node.targets[0]
            if isinstance(target, ast.Name) and target.id in settings:
                node.value = ast.copy_location(settings.pop(target.id), node.value)
    if settings:
        raise RuntimeError(f"找不到原始爬蟲設定：{', '.join(settings)}")
    code = compile(ast.fix_missing_locations(tree), str(source), "exec")
    job_script = args.directory.resolve() / source.name
    exec(code, {"__name__": "__main__", "__file__": str(job_script)})


if __name__ == "__main__":
    main()

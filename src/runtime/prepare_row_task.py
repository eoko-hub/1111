"""Build a row-check task from a generated single-record function, without executing it."""
import ast
import pathlib
import sys

DRIVER = '''
# BEGIN MANAGED ROW DRIVER
# Each selected record is visited by this fixed driver; the model supplies check_record.
for source in DATA:
    if not source.get("check", True):
        continue
    for sheet in source.get("sheets", []):
        cells = sheet.get("Cells", [])
        if not cells:
            continue
        headers = cells[0]
        for row_number, row in enumerate(cells[1:], 2):
            excerpt = " | ".join(str(headers[index]) + "=" + str(row[index]) for index in range(min(3, len(headers), len(row))))[:180]
            location = str(source.get("name", "")) + " / " + str(sheet.get("Title", "")) + " / row " + str(row_number) + " / " + excerpt
            try:
                finding = check_record(headers, row, DATA)
                print(location + ": " + (str(finding) if finding is not None else "无法核验：检查函数未返回判断"))
            except Exception as error:
                print(location + ": 无法核验：" + type(error).__name__ + ": " + str(error))
'''

def prepare(source):
    module = ast.parse(source)
    functions = [node for node in module.body if isinstance(node, ast.FunctionDef) and node.name == "check_record"]
    if len(functions) != 1 or len(functions[0].args.args) != 3:
        raise ValueError("需要且仅需要一个check_record(headers, row, context)函数，返回单条记录的判断；遍历所有文件和行由入口负责")
    retained = []
    for node in module.body:
        if isinstance(node, (ast.FunctionDef, ast.Import, ast.ImportFrom)):
            retained.append(node)
        elif isinstance(node, (ast.Assign, ast.AnnAssign)):
            # Keep literal constants only, never generated executable initialization.
            try:
                ast.literal_eval(node.value)
            except Exception:
                continue
            retained.append(node)
    module.body = retained
    return ast.unparse(module) + "\n" + DRIVER

if __name__ == "__main__":
    try:
        value = pathlib.Path(sys.argv[1]).read_text(encoding="utf-8-sig")
        pathlib.Path(sys.argv[2]).write_text(prepare(value), encoding="utf-8")
        print("OK")
    except Exception as error:
        print(type(error).__name__ + ": " + str(error))

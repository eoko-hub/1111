"""Validate a generated task without executing it. This is not a Python sandbox."""
import ast
import pathlib
import sys

SUPPORTED = {
    "json", "csv", "re", "math", "statistics", "collections", "datetime",
    "decimal", "itertools", "functools", "operator", "string", "textwrap", "typing"
}

def ends_execution(statements):
    if not statements:
        return False
    last = statements[-1]
    if isinstance(last, (ast.Return, ast.Raise)):
        return True
    return (isinstance(last, ast.If) and bool(last.orelse)
            and ends_execution(last.body) and ends_execution(last.orelse))

def check_control_flow(parsed):
    for parent in ast.walk(parsed):
        for field in ('body', 'orelse', 'finalbody'):
            statements = getattr(parent, field, None)
            if not isinstance(statements, list):
                continue
            returned_conditions = set()
            terminated = False
            for statement in statements:
                if not isinstance(statement, ast.stmt):
                    continue
                if terminated:
                    raise ValueError('第%d行位于必然return或raise之后，无法执行，请删除失效分支并核对业务判断' % statement.lineno)
                if isinstance(statement, ast.If):
                    condition = ast.dump(statement.test, include_attributes=False)
                    pure = not any(isinstance(part, (ast.Call, ast.NamedExpr)) for part in ast.walk(statement.test))
                    if pure and condition in returned_conditions:
                        raise ValueError('第%d行重复了前面已经return的相同条件，此分支无法执行，请合并条件并核对正常与违规方向' % statement.lineno)
                    if pure and ends_execution(statement.body):
                        returned_conditions.add(condition)
                else:
                    # A statement may mutate names used by earlier conditions.
                    returned_conditions.clear()
                terminated = ends_execution([statement])

def validate(source, every_row=False):
    parsed = ast.parse(source, filename="generated_task.py", mode="exec")
    compile(parsed, "generated_task.py", "exec")
    check_control_flow(parsed)
    for node in ast.walk(parsed):
        if every_row and isinstance(node, (ast.For, ast.AsyncFor)):
            names = [part.id.lower() for part in ast.walk(node.target) if isinstance(part, ast.Name)]
            row_loop = any("row" in name or "record" in name for name in names)
            if row_loop and any(isinstance(part, ast.Return) for statement in node.body for part in ast.walk(statement)):
                raise ValueError("要求逐条检查，不能在记录循环内return提前结束。请在循环内逐条print，或收集所有结果后再返回；正常与违规记录都应输出")
        if isinstance(node, ast.Import):
            modules = [alias.name.split(".")[0] for alias in node.names]
        elif isinstance(node, ast.ImportFrom):
            modules = [(node.module or "").split(".")[0]]
            if node.level:
                raise ValueError("不支持相对导入")
        else:
            modules = []
        for module in modules:
            if module not in SUPPORTED:
                raise ValueError("随包任务不支持此依赖：" + module)
        if isinstance(node, ast.Name) and isinstance(node.ctx, (ast.Store, ast.Del)) and node.id == "DATA":
            raise ValueError("DATA由导出入口注入，请直接读取，不要重新定义或删除")
        if isinstance(node, ast.Call):
            if isinstance(node.func, ast.Name) and node.func.id in {"eval", "exec", "compile", "open", "input", "__import__", "breakpoint"}:
                raise ValueError("任务应读取DATA并print输出，不调用：" + node.func.id)
            if isinstance(node.func, ast.Attribute) and node.func.attr.startswith("__"):
                raise ValueError("任务不使用特殊对象内部接口")
    return "OK"

if __name__ == "__main__":
    try:
        print(validate(pathlib.Path(sys.argv[1]).read_text(encoding="utf-8-sig"), len(sys.argv) > 2 and sys.argv[2] == "every-row"))
    except Exception as error:
        print(type(error).__name__ + ": " + str(error))

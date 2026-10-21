"""Manual entry for user-reviewed tasks. All helper artifacts stay beside the script."""
import contextlib
import datetime
import io
import os
import pathlib
import runpy
import sys
import traceback

def main():
    if len(sys.argv) != 2:
        print("请把已经审阅的Python任务文件拖到运行入口。")
        return 1
    script = pathlib.Path(sys.argv[1]).resolve()
    if script.suffix.lower() != ".py" or not script.is_file():
        print("请选择有效的.py任务文件。")
        return 1
    os.chdir(script.parent)
    temporary = script.parent / "任务临时文件"
    temporary.mkdir(exist_ok=True)
    os.environ["TEMP"] = os.environ["TMP"] = str(temporary)
    os.environ["PYTHONDONTWRITEBYTECODE"] = "1"
    output = io.StringIO()
    failed = False
    with contextlib.redirect_stdout(output), contextlib.redirect_stderr(output):
        try:
            runpy.run_path(str(script), run_name="__main__")
        except BaseException:
            failed = True
            traceback.print_exc()
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    report = script.with_name(script.stem + "_运行报告_" + stamp + ".txt")
    report.write_text(output.getvalue() or "程序没有输出；请描述期望结果后继续优化。", encoding="utf-8-sig")
    print(("运行失败，请复制报告内容继续优化：" if failed else "运行完成：") + str(report))
    print(output.getvalue())
    return int(failed)

if __name__ == "__main__":
    sys.exit(main())

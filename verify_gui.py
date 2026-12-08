import tempfile
import tkinter as tk
from pathlib import Path
from unittest.mock import patch

from app import CsvKeep
from verify_examples import EXAMPLES, verify_xlsx


def check_widgets(root, target):
    app = CsvKeep(root)
    root.update_idletasks()
    source = EXAMPLES / "cp949.csv"
    with patch("app.filedialog.askopenfilename", return_value=str(source)):
        app.choose_file()
    assert app.encoding_menu.instate(["readonly", "!disabled"])
    assert "CP949" in app.status.get()
    assert app.filename.get() == source.name
    assert app.table.item(app.table.get_children()[0], "values")[:2] == ("한글", "00123")

    app.encoding.set("UTF-8")
    app.encoding_menu.event_generate("<<ComboboxSelected>>")
    root.update()
    assert app.save_button.instate(["disabled"])
    assert "인코딩을 바꿔" in app.status.get()
    assert not app.table.get_children()

    app.encoding.set("CP949")
    app.encoding_menu.event_generate("<<ComboboxSelected>>")
    root.update()
    assert app.save_button.instate(["!disabled"])
    assert app.columns.get(1) == "B  고객번호"
    app.columns.selection_set(1, 2)
    with patch("app.filedialog.asksaveasfilename", return_value=str(target)):
        app.save_button.invoke()
    assert "저장했습니다" in app.status.get()
    verify_xlsx(target)


def main():
    root = tk.Tk()
    root.withdraw()
    try:
        with tempfile.TemporaryDirectory() as directory:
            target = Path(directory) / "gui-output.xlsx"
            root.after_idle(root.quit)
            root.mainloop()
            check_widgets(root, target)
        patch_level = root.tk.call("info", "patchlevel")
        windowing_system = root.tk.call("tk", "windowingsystem")
        print(f"Tk {patch_level} ({windowing_system}): 숨긴 창에서 선택·전환·미리보기·저장 확인")
    finally:
        root.destroy()


if __name__ == "__main__":
    main()

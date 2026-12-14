# -*- coding: utf-8 -*-
"""Окно программы «Отчёт блока по УП»."""
import os
import queue
import sys
import threading
import traceback
from pathlib import Path
from tkinter import (BOTH, END, LEFT, W, Button, Entry, Frame, Label, StringVar, Text, Tk,
                     filedialog, messagebox, BooleanVar, Checkbutton)

BASE = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).parent


class App:
    def __init__(self, root):
        self.root = root
        root.title("Отчёт блока по УП — 2.0 Alpha 4")
        root.geometry("780x620")
        self.q = queue.Queue()
        self.v = {k: StringVar(value="") for k in
                  ["folder", "template", "out", "days", "date", "aup", "ssch"]}
        self.v["days"].set("")       # N всегда вводится заново — чтобы не остался прошлый

        f = Frame(root, padx=10, pady=8)
        f.pack(fill=BOTH)
        rows = [("Папка с выгрузками (Для СЧ, СЯЧ, НН, п.xlsx, ШЧ)", "folder", "dir"),
                ("Шаблон — презентация прошлого месяца (.pptx)", "template", "pptx"),
                ("Папка для результата (пусто = папка выгрузок)", "out", "dir")]
        for i, (lbl, key, kind) in enumerate(rows):
            Label(f, text=lbl, anchor=W).grid(row=2 * i, column=0, columnspan=2, sticky=W)
            Entry(f, textvariable=self.v[key], width=82).grid(row=2 * i + 1, column=0, sticky=W)
            Button(f, text="Обзор…", command=lambda k=key, t=kind: self.pick(k, t)).grid(
                row=2 * i + 1, column=1, padx=4)

        g = Frame(root, padx=10, pady=6)
        g.pack(fill=BOTH)
        fields = [("N — дней для расчёта СЯЧ (обязательно):", "days"),
                  ("Дата среза ДД.ММ.ГГГГ (пусто = из файла НН):", "date"),
                  ("СЯЧ АУП вручную (пусто = СЧ × коэф. из истории):", "aup"),
                  ("ССЧ вручную (пусто = расчёт по «Для СЧ»):", "ssch")]
        for i, (lbl, key) in enumerate(fields):
            Label(g, text=lbl, anchor=W).grid(row=i, column=0, sticky=W)
            Entry(g, textvariable=self.v[key], width=14).grid(row=i, column=1, sticky=W, padx=6)

        self.fill_excel = BooleanVar(value=True)
        Checkbutton(root, text="Дозаполнить копии !Слайд 1-3 и !Слайд 4-8", variable=self.fill_excel).pack(anchor=W, padx=10)
        b = Frame(root, padx=10, pady=6)
        b.pack(fill=BOTH)
        self.btn = Button(b, text="Сформировать отчёт", command=self.start, width=24,
                          bg="#1F4E79", fg="white")
        self.btn.pack(side=LEFT)
        Button(b, text="Шаблон файла ШЧ", command=self.shch).pack(side=LEFT, padx=8)
        Button(b, text="Справочник причин…", command=self.import_reasons).pack(side=LEFT, padx=4)
        Button(b, text="Открыть папку результата", command=self.open_out).pack(side=LEFT)
        Label(root, text="История.xlsx создаётся автоматически в папке результата.").pack(anchor=W, padx=10)

        self.log = Text(root, height=18, wrap="word")
        self.log.pack(fill=BOTH, expand=True, padx=10, pady=(0, 10))
        root.after(200, self.poll)

    # --- служебное -----------------------------------------------------------
    def import_reasons(self):
        from reason_reference import import_reference
        p = filedialog.askopenfilename(title="Импорт справочника (лист Причины)", filetypes=[("Excel", "*.xlsx")])
        if p:
            try:
                n = import_reference(p)
                self.write(f"Справочник сохранён локально: {n} причин. Повторный импорт не требуется.")
            except Exception as exc:
                messagebox.showerror("Справочник", str(exc))

    def pick(self, key, kind):
        if kind == "dir":
            p = filedialog.askdirectory()
        elif kind == "pptx":
            p = filedialog.askopenfilename(filetypes=[("PowerPoint", "*.pptx")])
        else:
            p = filedialog.asksaveasfilename(defaultextension=".xlsx", confirmoverwrite=False,
                                             filetypes=[("Excel", "*.xlsx")])
        if p:
            self.v[key].set(p)

    def write(self, msg):
        self.q.put(str(msg))

    def poll(self):
        while not self.q.empty():
            self.log.insert(END, self.q.get() + "\n")
            self.log.see(END)
        self.root.after(200, self.poll)

    def out_dir(self):
        return self.v["out"].get() or self.v["folder"].get()

    def open_out(self):
        d = self.out_dir()
        if d and os.path.isdir(d):
            os.startfile(d) if os.name == "nt" else None

    def shch(self):
        import shch_template
        p = filedialog.asksaveasfilename(initialfile="ШЧ.xlsx", defaultextension=".xlsx",
                                         filetypes=[("Excel", "*.xlsx")])
        if p:
            shch_template.make(p)
            self.write(f"Шаблон ШЧ сохранён: {p}. Передайте его в отдел, заполненный "
                       f"файл положите в папку с выгрузками.")

    # --- запуск --------------------------------------------------------------
    def start(self):
        days = self.v["days"].get().strip()
        if not days.isdigit() or not 1 <= int(days) <= 31:
            messagebox.showwarning("Нужно N", "Укажите N — за сколько дней месяца выгружена "
                                              "СЯЧ (например, 20 при выгрузке на 20-е число).")
            return
        for key, name in [("folder", "папку с выгрузками"), ("template", "шаблон презентации")]:
            if not self.v[key].get():
                messagebox.showwarning("Не заполнено", f"Укажите {name}.")
                return
        if not messagebox.askyesno("Проверка N", f"СЯЧ будет рассчитана как дни явки / {days}.\n"
                                                 f"Это верное число дней?"):
            return
        self.btn.config(state="disabled")
        threading.Thread(target=self.work, daemon=True).start()

    def work(self):
        try:
            import pipeline

            def num(key):
                t = self.v[key].get().strip().replace(",", ".").replace(" ", "")
                return float(t) if t else None

            out, prep = pipeline.run(
                self.v["folder"].get(), int(self.v["days"].get()), self.v["template"].get(),
                None, self.v["out"].get() or None,
                self.v["date"].get().strip() or None, num("aup"), num("ssch"), self.write, fill_excel=self.fill_excel.get())
            self.write(f"\nПрезентация: {out}\nПроверки и расчёты: {prep}")
        except Exception as e:
            self.write(f"\nОШИБКА: {e}\n{traceback.format_exc()}")
        finally:
            self.root.after(0, lambda: self.btn.config(state="normal"))


if __name__ == "__main__":
    if "--self-test" in sys.argv:
        try:
            import smoke_test
            smoke_test.run()
        except Exception:
            # В windowed EXE stdout может отсутствовать.
            if sys.stderr is not None:
                traceback.print_exc()
            sys.exit(1)
        sys.exit(0)
    root = Tk()
    App(root)
    root.mainloop()

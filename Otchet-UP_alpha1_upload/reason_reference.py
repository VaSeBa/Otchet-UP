"""Локальный справочник причин. Рабочие данные не хранятся в GitHub."""
import json
import os
from pathlib import Path
import pandas as pd
from loaders import read_raw, norm_reason


def store_path():
    return Path(os.environ.get("LOCALAPPDATA", str(Path.home() / ".local" / "share"))) / "Otchet-UP" / "reasons.json"


def import_reference(source):
    frame = read_raw(Path(source), "prichiny_sprav")
    frame["prichina"] = norm_reason(frame["prichina"])
    frame = frame.dropna(subset=["prichina"])
    frame["status_tek"] = frame["status_tek"].str.strip().str.casefold().map({"входит": "Входит", "не входит": "Не входит"})
    if frame.empty or frame.prichina.duplicated().any() or not frame.status_tek.isin(["Входит", "Не входит"]).all():
        raise ValueError("Справочник пуст, содержит дубли или недопустимые статусы")
    path = store_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(dict(zip(frame.prichina, frame.status_tek)), ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(path)
    return len(frame)


def load_reference(folder):
    path = store_path()
    if not path.exists():
        candidates = [p for p in Path(folder).glob("*.xlsx") if p.stem.casefold() == "причины" or p.stem.casefold().startswith("справочник причин")]
        if not candidates:
            raise FileNotFoundError("Первый запуск: импортируйте справочник причин (старый файл Причины.xlsx)")
        import_reference(sorted(candidates, key=lambda p: p.stat().st_mtime, reverse=True)[0])
    raw = json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(raw, dict) or not raw or any(v not in ("Входит", "Не входит") for v in raw.values()):
        raise ValueError("Локальный справочник повреждён. Импортируйте заново.")
    frame = pd.DataFrame(list(raw.items()), columns=["prichina", "status_tek"])
    frame.attrs.update(source="Локальный справочник причин", header_row=1)
    return frame

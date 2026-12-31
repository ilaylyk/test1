"""Build an Anki deck (.apkg) with TTS audio from vocab.csv.

Usage:
    python tools/build_deck.py vocab.csv english.apkg [--no-audio] [--voice en-US-AvaNeural]

vocab.csv columns: date,topic,en,ru,ipa,example,example_ru

Each row becomes one note with two cards: ru -> en (production) and en -> ru
(recognition). Audio for `en` and `example` is synthesized with edge-tts into
media/ next to the CSV and embedded as [sound:...] tags. Files that already
exist are not synthesized again, so a rebuild only voices new rows.
"""

from __future__ import annotations

import argparse
import asyncio
import csv
import hashlib
import re
from pathlib import Path

import genanki

COLUMNS = ("date", "topic", "en", "ru", "ipa", "example", "example_ru")
DEFAULT_VOICE = "en-US-AvaNeural"
WORD_RATE = "+0%"
EXAMPLE_RATE = "-10%"  # slightly slower example sentences for beginners
EXAMPLE_STEM = "-example"  # appended to the media file name of an example sentence

# Fixed IDs keep the deck and note model stable across rebuilds, so re-importing
# an updated .apkg updates existing notes instead of creating duplicates.
DECK_ID = 1732040110
MODEL_ID = 1607392319

MODEL = genanki.Model(
    MODEL_ID,
    "English A0-A2",
    fields=[
        {"name": "En"},
        {"name": "Ru"},
        {"name": "Ipa"},
        {"name": "Example"},
        {"name": "ExampleRu"},
        {"name": "AudioEn"},
        {"name": "AudioEx"},
    ],
    templates=[
        {
            "name": "ru -> en",
            "qfmt": (
                '<div class="ru">{{Ru}}</div>\n'
                '<div class="hint">say it in English</div>'
            ),
            "afmt": (
                "{{FrontSide}}\n<hr>\n"
                '<div class="en">{{En}}</div>\n'
                "{{AudioEn}}\n"
                '<div class="ipa">{{Ipa}}</div>\n'
                '<div class="example">{{Example}}</div>\n'
                "{{AudioEx}}\n"
                '<div class="example-ru">{{ExampleRu}}</div>'
            ),
        },
        {
            "name": "en -> ru",
            "qfmt": (
                '<div class="en">{{En}}</div>\n'
                "{{AudioEn}}\n"
                '<div class="ipa">{{Ipa}}</div>'
            ),
            "afmt": (
                "{{FrontSide}}\n<hr>\n"
                '<div class="ru">{{Ru}}</div>\n'
                '<div class="example">{{Example}}</div>\n'
                "{{AudioEx}}\n"
                '<div class="example-ru">{{ExampleRu}}</div>'
            ),
        },
    ],
    css=(
        ".card { font-family: Arial, 'Segoe UI', sans-serif; font-size: 28px;"
        " text-align: center; color: #1f2933; background-color: #fafaf7; }\n"
        ".ru { font-size: 36px; }\n"
        ".hint { font-size: 16px; color: #7b8794; margin-top: 8px; }\n"
        ".en { font-size: 40px; font-weight: 600; }\n"
        ".ipa { font-size: 20px; color: #52606d; }\n"
        ".example { font-size: 22px; margin-top: 14px; }\n"
        ".example-ru { font-size: 18px; color: #7b8794; }\n"
        "hr { border: 0; border-top: 1px solid #cbd2d9; margin: 16px 0; }\n"
    ),
)


def load_rows(csv_path: Path) -> list[dict[str, str]]:
    """Read vocab.csv; every non-empty row needs both `en` and `ru`."""
    with csv_path.open(encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        missing = [c for c in COLUMNS if c not in (reader.fieldnames or [])]
        if missing:
            raise ValueError(f"{csv_path}: missing columns {missing}")
        rows = [
            (line, {c: (row.get(c) or "").strip() for c in COLUMNS})
            for line, row in enumerate(reader, start=2)  # line 1 is the header
        ]
    kept = []
    for line, row in rows:
        if not any(row.values()):
            continue
        if not (row["en"] and row["ru"]):
            raise ValueError(f"{csv_path}: line {line} needs both `en` and `ru`")
        kept.append(row)
    return kept


def check_unique(rows: list[dict[str, str]]) -> None:
    """Reject repeated `en` values: they would collapse into one note on import."""
    seen: set[str] = set()
    for row in rows:
        key = row["en"].casefold()
        if key in seen:
            raise ValueError(f"duplicate `en` value: {row['en']!r}")
        seen.add(key)


def media_name(text: str, suffix: str = "") -> str:
    """File name for a text: ASCII letters and digits kept, the rest collapsed."""
    slug = re.sub(r"[^a-z0-9]+", "_", text.lower()).strip("_") or "x"
    return f"{slug}{suffix}.mp3"


def assign_media(rows: list[dict[str, str]]) -> dict[str, str]:
    """Map media file name -> spoken text; collisions get a numeric suffix."""
    names: dict[str, str] = {}
    for row in rows:
        for text, suffix in ((row["en"], ""), (row["example"], EXAMPLE_STEM)):
            if not text:
                continue
            name = media_name(text, suffix)
            n = 2
            while name in names and names[name] != text:
                name = f"{name[:-len('.mp3')]}-{n}.mp3"
                n += 1
            names[name] = text
    return names


def stable_guid(key: str) -> int:
    """Note id derived from the word alone, so edits to other fields keep it."""
    return int(hashlib.sha1(key.encode("utf-8")).hexdigest()[:15], 16)


def tags_for(topic: str) -> list[str]:
    """Anki tags: ASCII only, no spaces."""
    tag = re.sub(r"[^A-Za-z0-9_-]+", "_", topic).strip("_")
    return [tag] if tag else []


def sound(name: str | None) -> str:
    return f"[sound:{name}]" if name else ""


async def _voice_all(tasks, voice: str, concurrency: int = 4) -> None:
    import edge_tts  # imported lazily so --no-audio builds work without the package

    semaphore = asyncio.Semaphore(concurrency)

    async def one(text: str, path: Path, rate: str) -> None:
        async with semaphore:
            await edge_tts.Communicate(text, voice, rate=rate).save(str(path))

    await asyncio.gather(*(one(*task) for task in tasks))


def synthesize_many(tasks, voice: str = DEFAULT_VOICE) -> None:
    """Speak each (text, path, rate) with edge-tts, four requests at a time."""
    asyncio.run(_voice_all(tasks, voice))


def build(
    csv_path: Path,
    out_path: Path,
    *,
    audio: bool = True,
    voice: str = DEFAULT_VOICE,
    media_dir: Path | None = None,
    synth=None,
) -> dict[str, int]:
    """Write `out_path` (.apkg) from `csv_path` and return counters."""
    rows = load_rows(csv_path)
    check_unique(rows)
    names = assign_media(rows)
    spoken = {text: name for name, text in names.items()}
    media_dir = media_dir or csv_path.parent / "media"

    pending = []
    if audio:
        media_dir.mkdir(parents=True, exist_ok=True)
        for name, text in names.items():
            path = media_dir / name
            if not path.exists():
                rate = EXAMPLE_RATE if name.endswith(f"{EXAMPLE_STEM}.mp3") else WORD_RATE
                pending.append((text, path, rate))
        if pending:
            (synthesize_many if synth is None else synth)(pending, voice)

    deck = genanki.Deck(DECK_ID, "English")
    for row in rows:
        deck.add_note(
            genanki.Note(
                model=MODEL,
                fields=[
                    row["en"],
                    row["ru"],
                    row["ipa"],
                    row["example"],
                    row["example_ru"],
                    sound(spoken.get(row["en"])),
                    sound(spoken.get(row["example"])),
                ],
                tags=tags_for(row["topic"]),
                guid=stable_guid(row["en"].casefold()),
            )
        )
    package = genanki.Package(deck)
    if audio:
        package.media_files = [str(media_dir / name) for name in names]
    package.write_to_file(str(out_path))

    return {
        "notes": len(rows),
        "cards": 2 * len(rows),
        "media": len(names) if audio else 0,
        "synthesized": len(pending),
    }


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="Build an Anki deck from vocab.csv")
    parser.add_argument("csv_path", type=Path)
    parser.add_argument("out_path", type=Path)
    parser.add_argument("--no-audio", action="store_true", help="skip audio entirely")
    parser.add_argument("--voice", default=DEFAULT_VOICE)
    parser.add_argument("--media-dir", type=Path)
    args = parser.parse_args(argv)

    stats = build(
        args.csv_path,
        args.out_path,
        audio=not args.no_audio,
        voice=args.voice,
        media_dir=args.media_dir,
    )
    print(
        f"{args.out_path}: {stats['notes']} notes, {stats['cards']} cards, "
        f"{stats['media']} audio files ({stats['synthesized']} newly voiced)"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

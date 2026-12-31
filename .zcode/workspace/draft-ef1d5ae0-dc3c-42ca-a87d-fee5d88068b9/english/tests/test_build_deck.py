"""Tests for build_deck. The network is never touched: a fake does the voicing."""

import json
import sqlite3
import sys
import zipfile
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "tools"))

from build_deck import assign_media, build, load_rows, media_name  # noqa: E402

HEADER = "date,topic,en,ru,ipa,example,example_ru\n"
EMPTY_ROW = {
    "date": "",
    "topic": "",
    "en": "",
    "ru": "",
    "ipa": "",
    "example": "",
    "example_ru": "",
}


def write_csv(path: Path, body: str) -> Path:
    path.write_text(HEADER + body, encoding="utf-8")
    return path


def fake_synth(tasks, voice) -> None:
    """Do what edge-tts does: write a file per task."""
    for _text, out, _rate in tasks:
        out.write_bytes(b"ID3")


def read_apkg(path: Path, tmp: Path):
    """Return (guids, field strings, card count, media map) from a .apkg."""
    with zipfile.ZipFile(path) as archive:
        db_file = tmp / "collection.anki2"
        db_file.write_bytes(archive.read("collection.anki2"))
        media = json.loads(archive.read("media"))
    con = sqlite3.connect(db_file)
    try:
        guids = [r[0] for r in con.execute("select guid from notes order by id")]
        fields = [r[0] for r in con.execute("select flds from notes order by id")]
        cards = con.execute("select count(*) from cards").fetchone()[0]
    finally:
        con.close()
    return guids, fields, cards, media


def test_load_rows_requires_all_columns(tmp_path):
    path = tmp_path / "v.csv"
    path.write_text("date,en,ru\n2026-12-31,cat,кот\n", encoding="utf-8")

    with pytest.raises(ValueError, match="example_ru"):
        load_rows(path)


def test_load_rows_strips_fields_and_rejects_half_filled_rows(tmp_path):
    path = write_csv(tmp_path / "v.csv", "2026-12-31, pets , cat , кот , /kæt/ , ,, \n")

    assert load_rows(path) == [
        {**EMPTY_ROW, "date": "2026-12-31", "topic": "pets", "en": "cat", "ru": "кот", "ipa": "/kæt/"}
    ]

    write_csv(path, "2026-12-31,pets,dog,,,The dog is big.,\n")
    with pytest.raises(ValueError, match="line 2"):
        load_rows(path)


def test_media_name_is_a_safe_slug():
    assert media_name("get up") == "get_up.mp3"
    assert media_name("How are you?", "-example") == "how_are_you-example.mp3"


def test_assign_media_reuses_names_for_same_text_and_disambiguates_different_text():
    rows = [
        {**EMPTY_ROW, "en": "get up", "example": "I get up at seven."},
        {**EMPTY_ROW, "en": "get-up", "example": "I get up at seven."},
        {**EMPTY_ROW, "en": "cat", "example": ""},
    ]

    assert assign_media(rows) == {
        "get_up.mp3": "get up",
        "i_get_up_at_seven-example.mp3": "I get up at seven.",
        "get_up-2.mp3": "get-up",
        "cat.mp3": "cat",
    }


def test_duplicate_words_are_rejected(tmp_path):
    path = write_csv(tmp_path / "v.csv", ",a,Cat,кот,,,\n,b,cat,коша,,,\n")

    with pytest.raises(ValueError, match="duplicate"):
        build(path, tmp_path / "out.apkg", audio=False)


def test_build_without_audio_makes_two_cards_per_note(tmp_path):
    path = write_csv(
        tmp_path / "v.csv",
        ",animals,cat,кот,/kæt/,I have a cat.,У меня есть кот.\n"
        ",animals,dog,собака,/dɔːɡ/,,\n",
    )
    out = tmp_path / "out.apkg"

    stats = build(path, out, audio=False)

    assert stats == {"notes": 2, "cards": 4, "media": 0, "synthesized": 0}
    guids, fields, cards, media = read_apkg(out, tmp_path)
    assert cards == 4
    assert media == {}
    assert len(set(guids)) == 2
    assert any("I have a cat." in field_string for field_string in fields)


def test_build_voices_only_missing_files_and_packs_all_media(tmp_path):
    path = write_csv(
        tmp_path / "v.csv",
        ",animals,cat,кот,/kæt/,,\n"
        ",animals,dog,собака,/dɔːɡ/,The dog is big.,Собака большая.\n",
    )
    media_dir = tmp_path / "media"
    media_dir.mkdir()
    (media_dir / "cat.mp3").write_bytes(b"old")
    calls = []

    def spy(tasks, voice):
        calls.extend(tasks)
        fake_synth(tasks, voice)

    stats = build(path, tmp_path / "out.apkg", media_dir=media_dir, synth=spy)

    voiced = {Path(task[1]).name: task[2] for task in calls}
    assert voiced == {"dog.mp3": "+0%", "the_dog_is_big-example.mp3": "-10%"}
    assert stats == {"notes": 2, "cards": 4, "media": 3, "synthesized": 2}
    assert sorted(read_apkg(tmp_path / "out.apkg", tmp_path)[3].values()) == [
        "cat.mp3",
        "dog.mp3",
        "the_dog_is_big-example.mp3",
    ]


def test_rebuild_keeps_guids_so_reimport_updates_instead_of_duplicating(tmp_path):
    path = write_csv(tmp_path / "v.csv", ",animals,cat,кот,/kæt/,,\n")
    first, second = tmp_path / "first.apkg", tmp_path / "second.apkg"

    build(path, first, audio=False)
    write_csv(path, ",animals,cat,кот,/kæt/,I have a cat.,У меня есть кот.\n")
    build(path, second, audio=False)

    assert read_apkg(first, tmp_path)[0] == read_apkg(second, tmp_path)[0]

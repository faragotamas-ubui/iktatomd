"""Alapműködés: levél kibontása, fájlnevek, mappás mód. Csak a Python beépített
könyvtárai kellenek hozzá (se pandoc, se PDF-motor)."""
import sys
from email import policy
from email.message import EmailMessage

import pytest

from iktatomd import cli


def make_eml(path, nested=True):
    inner = EmailMessage()
    inner["Subject"], inner["From"] = "Eredeti levél", "ugyfel@pelda.hu"
    inner.set_content("Belső levél.")
    msg = EmailMessage()
    msg["Subject"], msg["From"], msg["To"] = "FW: Eredeti levél", "kollega@pelda.hu", "en@pelda.hu"
    msg.set_content("Külső levél.")
    msg.add_attachment(b"adat", maintype="application", subtype="octet-stream", filename="../../kint.bin")
    if nested:
        msg.add_attachment(inner, filename="eredeti.eml")
    path.write_bytes(msg.as_bytes(policy=policy.default))


def run(monkeypatch, *argv):
    monkeypatch.setattr(sys, "argv", ["iktatomd", *map(str, argv)])
    cli.main()


def test_level_es_beagyazott_level(tmp_path, monkeypatch):
    make_eml(tmp_path / "level.eml")
    run(monkeypatch, tmp_path / "level.eml")
    md = (tmp_path / "level.md").read_text(encoding="utf-8")
    assert "# FW: Eredeti levél" in md and "Külső levél." in md
    assert (tmp_path / "level" / "eredeti.md").exists()
    # a csatolmány nevében lévő útvonal nem vezethet ki a levél mappájából
    assert (tmp_path / "level" / "kint.bin").exists()
    assert not (tmp_path.parent / "kint.bin").exists()


def test_max_depth_1_nem_bontja_ki(tmp_path, monkeypatch):
    make_eml(tmp_path / "level.eml")
    run(monkeypatch, tmp_path / "level.eml", "--max-depth", "1")
    assert (tmp_path / "level" / "eredeti.eml").exists()
    assert not (tmp_path / "level" / "eredeti.md").exists()


def test_mappa_ketszer_futtatva_nem_talal_uj_munkat(tmp_path, monkeypatch, capsys):
    make_eml(tmp_path / "level.eml")
    run(monkeypatch, tmp_path, "-r")
    capsys.readouterr()
    run(monkeypatch, tmp_path, "-r")
    out = capsys.readouterr().out
    # a kibontott eredeti.eml a levél mappájában van, nem számít új bemenetnek
    assert "feldolgozandó: 0" in out


def test_azonos_nevu_forrasok_kulon_kimenetet_kapnak(tmp_path):
    make_eml(tmp_path / "ugy.eml", nested=False)
    (tmp_path / "ugy.pdf").write_bytes(b"%PDF-1.4")
    jobs, _ = cli.collect_jobs(tmp_path, None, False)
    assert sorted(j.md.name for j in jobs) == ["ugy-eml.md", "ugy-pdf.md"]


def test_nem_tamogatott_fajl(tmp_path, monkeypatch):
    (tmp_path / "jegyzet.txt").write_text("x")
    with pytest.raises(SystemExit) as e:
        run(monkeypatch, tmp_path / "jegyzet.txt")
    assert e.value.code == 1

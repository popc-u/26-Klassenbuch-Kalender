#!/usr/bin/env python3
"""Geheime Teile des Kalenders: Feed-Adresse und verschlüsselte Geburtstagsliste.

Das Repository ist öffentlich. Darum liegt die Geburtstagsliste nur verschlüsselt
(Fernet = AES-128 + HMAC) in `geburtstage.enc`. Der Schlüssel wird aus dem geheimen
Feed-Token abgeleitet – ohne SharePoint-Link bzw. FEED_TOKEN ist die Datei nicht lesbar.

Liste ändern (eine Zeile pro Person, z. B. "Max Muster: 3. März"):

  SHAREPOINT_URL='<Klassenbuch-Link>' python geheim.py verschluesseln liste.txt
  SHAREPOINT_URL='<Klassenbuch-Link>' python geheim.py anzeigen
"""
from __future__ import annotations

import base64
import hashlib
import os
import sys
import urllib.parse
from pathlib import Path

ENC_FILE = Path(__file__).with_name("geburtstage.enc")


def feed_token() -> str:
    """Geheimer Teil der Kalender-Adresse (FEED_TOKEN oder aus dem SharePoint-Link)."""
    token = os.environ.get("FEED_TOKEN", "").strip()
    if token:
        return token
    link = os.environ.get("SHAREPOINT_URL", "").strip()
    if not link:
        raise SystemExit("SHAREPOINT_URL (oder FEED_TOKEN) fehlt.")
    share_id = [x for x in urllib.parse.urlsplit(link).path.split("/") if x][-1]
    return hashlib.sha256(f"klassenbuch-kalender:{share_id}".encode()).hexdigest()[:24]


def _fernet(token: str):
    from cryptography.fernet import Fernet
    key = hashlib.sha256(f"klassenbuch-kalender-geburtstage:{token}".encode()).digest()
    return Fernet(base64.urlsafe_b64encode(key))


def encrypt_text(text: str, token: str) -> bytes:
    return _fernet(token).encrypt(text.encode("utf-8"))


def decrypt_file(path: Path, token: str) -> str:
    return _fernet(token).decrypt(path.read_bytes().strip()).decode("utf-8")


def main(argv: list[str]) -> int:
    if len(argv) >= 2 and argv[0] == "verschluesseln":
        text = Path(argv[1]).read_text(encoding="utf-8")
        ENC_FILE.write_bytes(encrypt_text(text, feed_token()) + b"\n")
        print(f"{ENC_FILE.name} geschrieben ({len([l for l in text.splitlines() if l.strip()])} Zeilen).")
        return 0
    if argv[:1] == ["anzeigen"]:
        print(decrypt_file(ENC_FILE, feed_token()))
        return 0
    print(__doc__)
    return 2


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))

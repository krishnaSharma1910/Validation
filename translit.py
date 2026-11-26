"""Devanagari (Hindi) to English letters, rule-based. No AI, no dependencies.

    to_latin("राम कुमार शर्मा")  ->  "ram kumar sharma"

Used only to COMPARE names read from Hindi forms with the English names in the
workbooks; the report always shows the Hindi text exactly as read next to it.

Spelling follows common Indian English name spelling (आ -> a, ई -> i, श -> sh), and
drops the silent inherent "a" the way Hindi speech does: at the end of a word
(राम -> ram) and between two sounded syllables (कमला -> kamla). Exact spelling
doesn't have to be perfect: the matcher already tolerates small differences.
"""
from __future__ import annotations

import re

CONSONANTS = {
    "क": "k", "ख": "kh", "ग": "g", "घ": "gh", "ङ": "n",
    "च": "ch", "छ": "chh", "ज": "j", "झ": "jh", "ञ": "n",
    "ट": "t", "ठ": "th", "ड": "d", "ढ": "dh", "ण": "n",
    "त": "t", "थ": "th", "द": "d", "ध": "dh", "न": "n",
    "प": "p", "फ": "ph", "ब": "b", "भ": "bh", "म": "m",
    "य": "y", "र": "r", "ल": "l", "व": "v", "श": "sh", "ष": "sh", "स": "s", "ह": "h",
    "ळ": "l", "क़": "q", "ख़": "kh", "ग़": "g", "ज़": "z", "ड़": "r", "ढ़": "rh", "फ़": "f",
    "य़": "y", "ऩ": "n", "ऱ": "r",
}
NUKTA_FORMS = {"क": "क़", "ख": "ख़", "ग": "ग़", "ज": "ज़", "ड": "ड़", "ढ": "ढ़", "फ": "फ़", "य": "य़"}
VOWELS = {"अ": "a", "आ": "a", "इ": "i", "ई": "i", "उ": "u", "ऊ": "u", "ऋ": "ri", "ए": "e",
          "ऐ": "ai", "ओ": "o", "औ": "au", "ऑ": "o", "ऍ": "e", "ऎ": "e", "ऒ": "o"}
MATRAS = {"ा": "a", "ि": "i", "ी": "i", "ु": "u", "ू": "u", "ृ": "ri", "े": "e", "ै": "ai",
          "ो": "o", "ौ": "au", "ॉ": "o", "ॅ": "e", "ॆ": "e", "ॊ": "o"}
VIRAMA, NUKTA = "्", "़"
NASAL = {"ं": "n", "ँ": "n"}
VISARGA = "ः"
DIGITS = {chr(0x0966 + i): str(i) for i in range(10)}
DEVANAGARI = re.compile(r"[ऀ-ॿ]")


def _units(word: str) -> list[list]:
    """[consonant-or-vowel latin, vowel kind, vowel latin, nasal] per syllable unit.
    kind: 'inherent' (consonant with no sign), 'matra', 'none' (virama), 'vowel'."""
    units: list[list] = []
    i = 0
    chars = list(word)
    while i < len(chars):
        ch = chars[i]
        if ch in CONSONANTS or (ch in NUKTA_FORMS and i + 1 < len(chars)):
            if i + 1 < len(chars) and chars[i + 1] == NUKTA and ch in NUKTA_FORMS:
                ch = NUKTA_FORMS[ch]
                i += 1
            units.append([CONSONANTS.get(ch, ""), "inherent", "a", ""])
        elif ch in VOWELS:
            units.append(["", "vowel", VOWELS[ch], ""])
        elif ch in MATRAS and units:
            units[-1][1], units[-1][2] = "matra", MATRAS[ch]
        elif ch == VIRAMA and units:
            units[-1][1], units[-1][2] = "none", ""
        elif ch in NASAL and units:
            units[-1][3] = NASAL[ch]
        elif ch == VISARGA and units:
            units[-1][3] = "h"
        elif ch == NUKTA:
            pass
        elif ch in DIGITS:
            units.append([DIGITS[ch], "none", "", ""])
        else:
            units.append([ch, "none", "", ""])
        i += 1
    return units


def _has_vowel(u) -> bool:
    return u[1] in ("inherent", "matra", "vowel")


def word_to_latin(word: str) -> str:
    if not DEVANAGARI.search(word):
        return word
    u = _units(word)
    cons_units = [x for x in u if x[0] and x[1] != "vowel"]
    # 1. the inherent a at the end of a word is silent (unless the word is one letter)
    if u and u[-1][1] == "inherent" and len(cons_units) > 1 and not u[-1][3]:
        u[-1][1], u[-1][2] = "none", ""
    # 2. between two sounded syllables it is dropped too (kamala -> kamla), right to left
    i = len(u) - 2
    while i >= 1:
        if u[i][1] == "inherent" and not u[i][3] and _has_vowel(u[i - 1]) \
                and _has_vowel(u[i + 1]):
            u[i][1], u[i][2] = "none", ""
            i -= 2                                   # never drop two in a row
        else:
            i -= 1
    out = ""
    for k, (c, _, v, n) in enumerate(u):
        nxt = u[k + 1][0] if k + 1 < len(u) else ""
        if n == "n" and nxt[:1] in ("p", "b", "m"):       # संपर्क -> sampark, अंबर -> ambar
            n = "m"
        out += c + v + n
    return out


# The Indian scripts share one Unicode layout (each block is 128 code points, letters at
# the same offsets), so Tamil, Telugu, Kannada, Malayalam, Bengali and Gujarati letters
# map onto their Devanagari equivalents. South Indian (Dravidian) languages pronounce
# the inherent "a", so it is only dropped for Devanagari, Bengali and Gujarati.
SCRIPTS = {                         # name: (block start, drop silent "a")
    "devanagari": (0x0900, True),
    "bengali": (0x0980, True),
    "gujarati": (0x0A80, True),
    "tamil": (0x0B80, False),
    "telugu": (0x0C00, False),
    "kannada": (0x0C80, False),
    "malayalam": (0x0D00, False),
}
_ANY_INDIC = re.compile(r"[ऀ-ൿ]+")


def script_of(ch: str) -> str | None:
    cp = ord(ch)
    for name, (start, _) in SCRIPTS.items():
        if start <= cp < start + 0x80:
            return name
    return None


def _to_devanagari(word: str, start: int) -> str:
    return "".join(chr(ord(c) - start + 0x0900) if start <= ord(c) < start + 0x80 else c
                   for c in word)


def _indic_word(word: str) -> str:
    name = script_of(word[0])
    start, drop = SCRIPTS[name]
    deva = _to_devanagari(word, start) if start != 0x0900 else word
    # Tamil has no separate letters for aspirated or voiced sounds (க = k/g); the
    # matcher tolerates the difference.
    if drop:
        return word_to_latin(deva)
    u = _units(deva)
    if u and u[-1][3] == "n":                # word-final anusvara is "m" in the south (పథకం)
        u[-1][3] = "m"
    if name == "tamil":
        # usual English spelling of Tamil names: initial ச is "s" (Selvi), and a single
        # க / ட between vowels is voiced (Murugan, Vadivel)
        if u and u[0][0] == "ch":
            u[0][0] = "s"
        for k in range(1, len(u)):
            if u[k][0] in ("k", "t") and u[k][1] != "none" \
                    and u[k - 1][1] in ("inherent", "matra", "vowel"):
                u[k][0] = {"k": "g", "t": "d"}[u[k][0]]
    return "".join(c + v + n for c, _, v, n in u)


def to_latin(text: str) -> str:
    """Every Indian-script word in text in English letters; other text unchanged."""
    out = []
    for m in re.finditer(r"[ऀ-ൿ]+|[^ऀ-ൿ]+", text or ""):
        chunk = m.group(0)
        if not _ANY_INDIC.fullmatch(chunk):
            out.append(chunk)
            continue
        # split a run that mixes scripts so each part uses its own rules
        runs, cur, cur_s = [], "", None
        for c in chunk:
            s = script_of(c)
            if cur and s != cur_s:
                runs.append(cur)
                cur = ""
            cur, cur_s = cur + c, s
        runs.append(cur)
        out.append("".join(_indic_word(r) for r in runs if r))
    return "".join(out)


def script_share(text: str, script: str) -> float:
    chars = [c for c in text if not c.isspace()]
    return sum(script_of(c) == script for c in chars) / len(chars) if chars else 0.0


def devanagari_share(text: str) -> float:
    return script_share(text, "devanagari")

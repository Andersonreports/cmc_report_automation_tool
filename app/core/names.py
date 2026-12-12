"""Letter case of hospital / clinic names.

A name typed or listed in FULL CAPS ('KIMS HOSPITAL - KURNOOL') is printed with
each word capitalised ('KIMS Hospital - Kurnool'); acronyms stay in capitals.
A name already in mixed case ('A4 Fertility Centre') is kept as written.
"""
import re

# Acronyms with a vowel (those without one, e.g. CMC, NCR, are found on their own).
ACRONYMS = {
    "ADSL", "AIIMS", "ART", "CMCHIS", "ESI", "ESIC", "ICH", "ICU", "IVF", "JIPMER",
    "KIMS", "NICU", "NIMHANS", "PGIMER", "PICU", "SAT", "SIMS", "USA", "UAE", "UK",
    "ENT", "IMH", "IOG", "KEM", "AIMS", "MIOT", "SRM", "SRMC", "PSG", "SKS",
}
# Vowel-less words that are not acronyms: titles and short forms ('Dr.', 'Pvt Ltd').
NOT_ACRONYMS = {"DR", "DRS", "MR", "MRS", "MS", "ST", "SR", "JR", "LTD", "PVT", "MT", "BLVD"}
# Small words in lower case, except as the first word.
SMALL = {"and", "of", "the", "for", "in", "at", "on", "to", "by"}

_WORD = re.compile(r"[A-Za-z0-9']+")


def _is_acronym(word: str, in_brackets: bool) -> bool:
    if word in ACRONYMS or in_brackets:
        return True
    if word in NOT_ACRONYMS:
        return False
    if any(c.isdigit() for c in word):            # A4, 9M
        return True
    letters = [c for c in word if c.isalpha()]
    return len(letters) > 1 and not any(c in "AEIOUY" for c in letters)   # CMC, NCR, GGAMCCC


def hospital_case(name: str) -> str:
    """'EGMORE CHILDREN HOSPITAL' -> 'Egmore Children Hospital';
    'NATIONAL INSTITUTE ... (NIMHANS) - BANGALORE' keeps 'NIMHANS';
    a name with any lower-case letter is returned unchanged."""
    name = name or ""
    if not any(c.isalpha() for c in name) or any(c.islower() for c in name):
        return name
    out, first = [], True
    pos = 0
    for m in _WORD.finditer(name):
        word = m.group(0)
        out.append(name[pos:m.start()])
        in_brackets = name.count("(", 0, m.start()) > name.count(")", 0, m.start())
        if _is_acronym(word, in_brackets):
            new = word
        elif not first and word.lower() in SMALL:
            new = word.lower()
        else:
            new = word[:1] + word[1:].lower()
        out.append(new)
        first = False
        pos = m.end()
    out.append(name[pos:])
    return "".join(out)

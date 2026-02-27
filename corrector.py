#!/usr/bin/env python3
"""
fix_spanish_csv.py
==================
Repairs CSV files where Spanish special characters (á, é, í, ó, ú, ñ, ü, ¿, ¡, etc.)
were irreversibly replaced by U+FFFD (Unicode Replacement Character) during a botched
encoding conversion.

Because the original bytes are destroyed (all became 0xEF 0xBF 0xBD), this script
reconstructs them using:
  1. Spanish dictionary lookup (via pyspellchecker) with frequency-based ranking
  2. Morphological suffix stripping for conjugated/pluralized forms
  3. A curated list of common Spanish words the spellchecker misses
  4. Positional heuristics for ¿ and ¡ punctuation marks
  5. Common pattern rules as final fallback

Usage:
    python corrector.py [input.csv] [output.csv]

    Defaults:
      - input.csv:  evaluacionesCS.csv
      - output.csv: evaluaciones.csv

Requirements:
    pip install pyspellchecker
"""

import csv
import sys
import os
import re
import itertools
from spellchecker import SpellChecker

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------
REPLACEMENT = "\ufffd"

ACCENTED_LOWER = list("áéíóúñü")
ACCENTED_UPPER = list("ÁÉÍÓÚÑÜ")
ACCENTED_ALL = ACCENTED_LOWER + ACCENTED_UPPER

MAX_BRUTE_FORCE = 3  # max FFFD per word for combinatorial search
DEFAULT_INPUT_CSV = "evaluacionesCS.csv"
DEFAULT_OUTPUT_CSV = "evaluaciones.csv"

# ---------------------------------------------------------------------------
# Spanish spellchecker + extended dictionary
# ---------------------------------------------------------------------------
sp = SpellChecker(language="es")

EXTRA_WORDS = {
    # --- Interrogatives / pronouns / adverbs ---
    "quién", "quiénes", "cuál", "cuáles", "dónde", "adónde", "cómo",
    "cuándo", "cuánto", "cuánta", "cuántos", "cuántas", "qué", "porqué",
    "también", "además", "después", "según", "así", "aquí", "allí", "ahí",
    "todavía", "más", "aún", "sólo",
    # --- Short pronouns / function words ---
    "él", "tú", "mí", "sí", "sé",
    "está", "están", "estás", "esté", "estén",
    "será", "serán", "podrá", "podrán", "deberá", "deberán",
    "tendrá", "tendrán", "hará", "harán",
    # --- Verb forms pyspellchecker often misses ---
    "actúa", "actúan", "actúe", "actúen", "actúas",
    "evalúa", "evalúan", "evalúe", "evalúen",
    "continúa", "continúan", "continúe", "continúen",
    "efectúa", "efectúan", "efectúe", "efectúen",
    "sitúa", "sitúan", "sitúe", "sitúen",
    "habitúa", "habitúan", "insinúa", "insinúan",
    "acentúa", "acentúan", "atenúa", "atenúan",
    "perpetúa", "perpetúan",
    "poseerá", "poseerán", "mantendrá", "mantendrán",
    "obtendrá", "obtendrán", "contendrá", "contendrán",
    # --- Legal / financial / institutional Spanish ---
    "comité", "régimen", "vínculo", "crédito", "depósito",
    "título", "títulos", "término", "términos",
    "órgano", "órganos",
    "número", "mínimo", "mínimos", "máximo", "máxima", "límite",
    "carácter", "análoga", "análogo", "análisis",
    "anónima", "anónimas", "anónimo", "anónimos",
    "económica", "económico", "económicas", "económicos",
    "jurídica", "jurídico", "jurídicas", "jurídicos",
    "técnica", "técnico", "técnicas", "técnicos",
    "periódica", "periódico", "periódicas", "periódicos",
    "específica", "específico", "específicas", "específicos",
    "pública", "público", "públicas", "públicos",
    "física", "físico", "físicas", "físicos",
    "política", "políticas", "político", "políticos",
    "aritmético", "aritmética",
    "símbolos", "símbolo",
    "antigüedad", "antigüedades",
    "quórum",
    "año", "años", "daño", "daños",
    "oír", "señaladas", "señalados", "señalado", "señalada",
    "hábiles", "hábil",
    "ningún", "algún",
    "patrón", "patrones",
    "días", "día",
    "armonía", "garantía", "autonomía", "metodología",
    "mayoría", "mayorías",
    "propósito", "propósitos",
    "américas", "américa",
    "únicamente",
    "prevención", "previsión",
    "salario", "salarios",
}

EXTRA_WORDS_LOWER = {w.lower() for w in EXTRA_WORDS}


def is_known_spanish(word: str) -> bool:
    lower = word.lower()
    return lower in EXTRA_WORDS_LOWER or bool(sp.known([lower]))


def is_known_with_morphology(word: str) -> bool:
    if is_known_spanish(word):
        return True

    lower = word.lower()
    suffix_to_endings = {
        "s":     ["", "e"],
        "es":    ["", "e"],
        "as":    ["a", "o", "ar"],
        "os":    ["o", "a", "ar"],
        "mente": ["", "a", "o"],
        "ción":  ["", "ción"],
        "sión":  ["", "sión"],
        "iones": ["ión"],
        "ado":   ["ar", ""],
        "ada":   ["ar", "a"],
        "ados":  ["ar", "ado"],
        "adas":  ["ar", "ada"],
        "ido":   ["ir", "er", ""],
        "ida":   ["ir", "er", "a"],
        "idos":  ["ir", "ido"],
        "idas":  ["ir", "ida"],
        "ando":  ["ar"],
        "iendo": ["ir", "er"],
        "aba":   ["ar"],
        "aban":  ["ar"],
        "ía":    ["ir", "er", ""],
        "ían":   ["ir", "er"],
    }

    for suffix, endings in suffix_to_endings.items():
        if lower.endswith(suffix) and len(lower) > len(suffix) + 1:
            root = lower[: -len(suffix)]
            for end in endings:
                candidate = root + end
                if len(candidate) >= 2 and (
                    sp.known([candidate]) or candidate in EXTRA_WORDS_LOWER
                ):
                    return True
    return False


def get_word_frequency(word: str) -> float:
    freq = sp.word_usage_frequency(word.lower())
    if word.lower() in EXTRA_WORDS_LOWER:
        freq = max(freq, 1e-6)
    return freq


# ---------------------------------------------------------------------------
# Core fixer logic
# ---------------------------------------------------------------------------

def fix_word(word: str) -> str:
    """Fix a single word containing U+FFFD characters via brute-force + dictionary."""
    positions = [i for i, c in enumerate(word) if c == REPLACEMENT]
    if not positions:
        return word
    if len(positions) > MAX_BRUTE_FORCE:
        return _pattern_fallback(word)

    best_candidate = None
    best_freq = -1.0

    for combo in itertools.product(ACCENTED_ALL, repeat=len(positions)):
        chars = list(word)
        for pos, char in zip(positions, combo):
            chars[pos] = char
        candidate = "".join(chars)

        if is_known_with_morphology(candidate):
            freq = get_word_frequency(candidate)
            if freq > best_freq:
                best_freq = freq
                best_candidate = candidate

    if best_candidate is not None:
        return best_candidate

    return _pattern_fallback(word)


def _could_be_accented_word_start(text: str, pos: int) -> bool:
    """
    Check if FFFD at `pos` followed by letters could be the accented first
    letter of a valid Spanish word (e.g., órgano, único, él).
    """
    match = re.match(r"[a-zA-ZáéíóúñüÁÉÍÓÚÑÜ]+", text[pos + 1:])
    if not match:
        return False
    suffix = match.group()
    for ch in ACCENTED_ALL:
        candidate = ch + suffix
        if is_known_with_morphology(candidate):
            return True
    return False


def _pattern_fallback(word: str) -> str:
    """Apply common Spanish pattern rules when dictionary lookup fails."""
    result = word
    fffd = REPLACEMENT

    specific = [
        (f"m{fffd}s", "más"),
        (f"m{fffd}ximo", "máximo"), (f"m{fffd}xima", "máxima"),
        (f"m{fffd}nimo", "mínimo"), (f"m{fffd}nima", "mínima"),
        (f"l{fffd}mite", "límite"),
        (f"n{fffd}mero", "número"),
        (f"r{fffd}gimen", "régimen"),
        (f"t{fffd}tulo", "título"), (f"t{fffd}rmino", "término"),
        (f"cr{fffd}dito", "crédito"),
        (f"dep{fffd}sito", "depósito"),
        (f"car{fffd}cter", "carácter"),
        (f"prop{fffd}sito", "propósito"),
        (f"{fffd}rgano", "órgano"),
        (f"art{fffd}culo", "artículo"),
        (f"p{fffd}blico", "público"), (f"p{fffd}blica", "pública"),
        (f"comit{fffd}", "comité"),
        (f"seg{fffd}n", "según"),
        (f"v{fffd}nculo", "vínculo"),
        (f"s{fffd}mbolo", "símbolo"),
        (f"qu{fffd}rum", "quórum"),
        (f"ning{fffd}n", "ningún"), (f"alg{fffd}n", "algún"),
        (f"da{fffd}o", "daño"), (f"a{fffd}o", "año"),
        (f"se{fffd}al", "señal"),
        (f"trav{fffd}s", "través"), (f"adem{fffd}s", "además"),
        (f"qui{fffd}n", "quién"), (f"cu{fffd}l", "cuál"),
        (f"c{fffd}mo", "cómo"), (f"d{fffd}nde", "dónde"),
        (f"cu{fffd}ndo", "cuándo"),
        (f"cu{fffd}nto", "cuánto"), (f"cu{fffd}nta", "cuánta"),
        (f"qu{fffd}", "qué"),
        (f"o{fffd}r", "oír"), (f"d{fffd}a", "día"),
        (f"h{fffd}bil", "hábil"),
        (f"act{fffd}a", "actúa"),
        (f"est{fffd}", "está"), (f"s{fffd}", "sí"),
        (f"antig{fffd}edad", "antigüedad"),
        (f"{fffd}nicamente", "únicamente"),
        (f"podr{fffd}", "podrá"), (f"podr{fffd}n", "podrán"),
        (f"deber{fffd}", "deberá"), (f"deber{fffd}n", "deberán"),
        (f"tendr{fffd}", "tendrá"), (f"tendr{fffd}n", "tendrán"),
    ]

    for old, new in specific:
        result = re.sub(re.escape(old), new, result, flags=re.IGNORECASE)

    if REPLACEMENT not in result:
        return result

    # Generic suffix patterns
    for old, new in [(f"ci{fffd}n", "ción"), (f"si{fffd}n", "sión"), (f"i{fffd}n", "ión")]:
        result = result.replace(old, new)

    return result


# ---------------------------------------------------------------------------
# Text-level fixer
# ---------------------------------------------------------------------------

def fix_text(text: str) -> str:
    if REPLACEMENT not in text:
        return text

    # Phase 1: Fix ¿ and ¡ punctuation marks
    text = _fix_punctuation(text)
    if REPLACEMENT not in text:
        return text

    # Phase 2: Fix accented characters in words
    WORD_RE = re.compile(
        r"[a-zA-ZáéíóúñüÁÉÍÓÚÑÜ\ufffd]+|[^a-zA-ZáéíóúñüÁÉÍÓÚÑÜ\ufffd]+"
    )
    tokens = WORD_RE.findall(text)
    fixed_tokens = []
    for token in tokens:
        if REPLACEMENT in token and re.search(r"[a-zA-Z]", token):
            fixed_tokens.append(fix_word(token))
        else:
            fixed_tokens.append(token)

    result = "".join(fixed_tokens)

    # Phase 3: Last-ditch pattern fallback
    if REPLACEMENT in result:
        result = _pattern_fallback(result)

    return result


def _fix_punctuation(text: str) -> str:
    """
    Replace U+FFFD with ¿ or ¡ when it appears at positions consistent with
    Spanish inverted punctuation. Skips FFFD that could be an accented word start.
    """
    result = list(text)
    i = 0
    while i < len(result):
        if result[i] == REPLACEMENT:
            prev_is_letter = i > 0 and result[i - 1].isalpha()

            if not prev_is_letter:
                # Check if this could be an accented first letter of a word
                if _could_be_accented_word_start(text, i):
                    i += 1
                    continue

                rest = "".join(result[i + 1:])
                q_pos = rest.find("?")
                e_pos = rest.find("!")

                if q_pos != -1 and (e_pos == -1 or q_pos <= e_pos):
                    result[i] = "¿"
                elif e_pos != -1:
                    result[i] = "¡"
                elif i + 1 < len(result) and (result[i + 1].isalpha() or result[i + 1] == " "):
                    result[i] = "¿"
        i += 1

    return "".join(result)


# ---------------------------------------------------------------------------
# CSV processing
# ---------------------------------------------------------------------------

def detect_delimiter(filepath: str) -> str:
    with open(filepath, "r", encoding="utf-8", errors="replace") as f:
        sample = f.read(8192)
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
        return dialect.delimiter
    except csv.Error:
        return ","


def fix_csv(input_path: str, output_path: str) -> dict:
    delimiter = detect_delimiter(input_path)
    stats = {
        "total_cells": 0,
        "cells_fixed": 0,
        "chars_fixed": 0,
        "rows_processed": 0,
        "unfixed_chars": 0,
    }

    with open(input_path, "r", encoding="utf-8", errors="replace", newline="") as fin:
        reader = csv.reader(fin, delimiter=delimiter)
        with open(output_path, "w", encoding="utf-8", newline="") as fout:
            writer = csv.writer(fout, delimiter=delimiter)
            for row in reader:
                fixed_row = []
                for cell in row:
                    stats["total_cells"] += 1
                    fffd_count = cell.count(REPLACEMENT)
                    if fffd_count > 0:
                        fixed_cell = fix_text(cell)
                        remaining = fixed_cell.count(REPLACEMENT)
                        stats["cells_fixed"] += 1
                        stats["chars_fixed"] += fffd_count - remaining
                        stats["unfixed_chars"] += remaining
                        fixed_row.append(fixed_cell)
                    else:
                        fixed_row.append(cell)
                writer.writerow(fixed_row)
                stats["rows_processed"] += 1

    return stats


def main():
    if len(sys.argv) >= 2:
        input_path = sys.argv[1]
    else:
        input_path = DEFAULT_INPUT_CSV

    if not os.path.isfile(input_path):
        print(f"Error: File not found: {input_path}")
        print(
            "Tip: run as `python corrector.py <input.csv> [output.csv]` "
            "or place evaluacionesCS.csv in the project folder."
        )
        sys.exit(1)

    if len(sys.argv) >= 3:
        output_path = sys.argv[2]
    else:
        output_path = DEFAULT_OUTPUT_CSV

    print(f"Input:  {input_path}")
    print(f"Output: {output_path}")
    print()

    stats = fix_csv(input_path, output_path)

    print(f"Rows processed:       {stats['rows_processed']}")
    print(f"Cells containing U+FFFD:  {stats['cells_fixed']}")
    print(f"Characters repaired:  {stats['chars_fixed']}")
    print(f"Characters remaining: {stats['unfixed_chars']}")
    print()

    if stats["unfixed_chars"] == 0:
        print("All corrupted characters were successfully repaired.")
    else:
        print(f"{stats['unfixed_chars']} characters could not be resolved.")
        print("  Consider adding missing words to the EXTRA_WORDS set.")

    print(f"\nFixed file written to: {output_path}")


if __name__ == "__main__":
    main()
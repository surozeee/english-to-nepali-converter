"""
Convert English voter names to Nepali (Devanagari) script.
Reads from Excel and adds a new column with clear, correct Nepali words.
Uses nepali-unicode-converter library; correct spellings (e.g. क्षेत्री, न्यौपाने) applied for common names.
"""
import argparse
import sys
from pathlib import Path

import pandas as pd
from nepali_unicode_converter.convert import Converter


# Default paths
DEFAULT_INPUT = r"c:\Users\suroj.awal\Downloads\English Voter name final.xlsx"
NAME_COLUMN_INDEX = 0  # First column = names

# Correct Roman → Nepali for common surnames/words (so output matches standard Nepali)
CORRECT_NEPALI_WORDS = {
    "chetri": "क्षेत्री",
    "chhetri": "क्षेत्री",
    "tamang": "तामाङ",
    "baraili": "बराइली",
    "neupane": "न्यौपाने",
    "lama": "लामा",
    "karanjit": "कारञ्जित",
    "moktan": "मोक्तान",
    "rai": "राई",
    "mainali": "मैनाली",
    "upreti": "उप्रेती",
    "mahto": "महतो",
    "mahato": "महतो",
    "priyar": "परियार",
    "pariyar": "परियार",
    "simkhada": "सिंखडा",
    "pokharel": "पोख्रेल",
    "shrestha": "श्रेष्ठ",
    "srestha": "श्रेष्ठ",
    "gharati": "घर्ती",
    "gharti": "घर्ती",
    "thami": "थामी",
    "kapali": "कपाली",
    "sawaden": "सावदेन",
    "badra": "बाद्र",
    "bahadur": "बहादुर",
    "bdr": "बहादुर",
    "sherpa": "शेर्पा",
    "serpa": "शेर्पा",
    "narayan": "नारायण",
    "aaisha": "आइषा",
    "aaisa": "आइषा",
    "maya": "माया",
    "bajagain": "बजगाईं",
    "sahi": "शाही",
    "sunuwa": "सुनुवार",
    "sunuwar": "सुनुवार",
    "prasad": "प्रसाद",
    "bhattarai": "भट्टराई",
    "chaulagai": "चौलागाईं",
    "chaulagain": "चौलागाईं",
    "khadka": "खड्का",
    "aakriti": "आकृति",
    "pasang": "पासाङ",
    "thapa": "थापा",
    "karki": "कार्की",
    "dahal": "दाहाल",
    "bhandari": "भण्डारी",
    "sharma": "शर्मा",
    "khanal": "खनाल",
    "rayamacjhi": "रायमाझी",
    "rayamajhi": "रायमाझी",
    "pandit": "पण्डित",
    "asoshok": "अशोक",
    "ashok": "अशोक",
    "krishna": "कृष्ण",
    "sapkota": "सापकोटा",
    "chaudary": "चौधरी",
    "chaudhary": "चौधरी",
    "sunar": "सुनार",
    "siwakoti": "सिवाकोटी",
    "nepali": "नेपाली",
    "rana": "राणा",
    "ghatani": "घटानी",
    "bharati": "भारती",
    "dawadi": "दवाडी",
    "diyal": "दियाल",
    "k.c": "के.सी.",
    "k.c.": "के.सी.",
    "kc": "के.सी.",
    "akriti": "आकृति",
    "patel": "पटेल",
    "dhakal": "ढकाल",
    "ghalan": "घलान",
    "alex": "एलेक्स",
    "bishwokarma": "विश्वकर्मा",
    "vishwakarma": "विश्वकर्मा",
    "baniya": "बानियाँ",
    "baniyan": "बानियाँ",
    "raut": "राउत",
    "rokaya": "रोकाया",
    "sha": "शा",
    "adhikari": "अधिकारी",
    "dulal": "ढुलाल",
    "aryal": "अर्याल",
    "dhungel": "ढुङ्गेल",
    "dhungol": "ढुङ्गेल",
    "bista": "बिष्ट",
    "bist": "बिष्ट",
    "shresrta": "श्रेष्ठ",
    "tamanag": "तामाङ",
    "thakuri": "ठकुरी",
    "poudel": "पौडेल",
    "khatiwada": "खतिवडा",
    "dawa": "दावा",
    "aabash": "आबाश",
    "bishnu": "विष्णु",
    "dolma": "डोल्मा",
    "shrepa": "शेर्पा",
    "laxmi": "लक्ष्मी",
}

# Fix wrong transliteration → correct Nepali (post-process)
NEPALI_CORRECTIONS = [
    ("आबश ", "आबाश "),
    (" आबश ", " आबाश "),
    ("चेत्रि", "क्षेत्री"),
    ("बरइलि", "बराइली"),
    ("आदरस ", "आदर्सा "),
    ("नेउपने", "न्यौपाने"),
    ("आदरश ", "आदर्श "),
    (" लम ", " लामा "),
    (" लमा ", " लामा "),
    ("आदितय ", "आदित्य "),
    (" करनजित", " कारञ्जित"),
    ("मोकतन", "मोक्तान"),
    ("मइनलि", "मैनाली"),
    ("आहअन ", "आहान "),
    (" उप्रेति", " उप्रेती"),
    ("पृयर", "परियार"),
    ("सिमखद", "सिंखडा"),
    ("पोखरेल", "पोख्रेल"),
    ("घरति", "घर्ती"),
    ("आइ ", "आई "),
    (" आइ ", " आई "),
    ("थमि", "थामी"),
    ("कपलि", "कपाली"),
    ("सवदेन", "सावदेन"),
    ("आहान पोख्रेल", "आहाना पोख्रेल"),
    ("आहान श्रेष्ठ", "आहाना श्रेष्ठ"),
    ("आहन पोख्रेल", "आहाना पोख्रेल"),
    ("आहन श्रेष्ठ", "आहाना श्रेष्ठ"),
    ("शेर्पाा", "शेर्पा"),
    ("शेर्प", "शेर्पा"),
    ("नरयन्", "नारायण"),
    (" नरयन् ", " नारायण "),
    ("ब्द्र", "बहादुर"),
    ("सहि", "शाही"),
    (" सहि ", " शाही "),
    ("सुनुवा", "सुनुवार"),
    (" सुनुवा ", " सुनुवार "),
    ("प्रसद", "प्रसाद"),
    ("भटराइ", "भट्टराई"),
    (" भटराइ ", " भट्टराई "),
    ("चौलागैं", "चौलागाईं"),
    (" चौलागैं ", " चौलागाईं "),
    ("चौलागाइ", "चौलागाईं"),
    (" चौलागाइ ", " चौलागाईं "),
    ("खद्क", "खड्का"),
    (" खद्क ", " खड्का "),
    ("रयमझि", "रायमाझी"),
    (" रयमझि ", " रायमाझी "),
    ("अशोशोक", "अशोक"),
    (" अशोशोक ", " अशोक "),
    ("सुनुवारर", "सुनुवार"),
    (" सुनुवारर ", " सुनुवार "),
    ("धितल्", "धिताल"),
    (" धितल् ", " धिताल "),
    ("बजागैं", "बजगाईं"),
    (" बजागैं ", " बजगाईं "),
    ("आइशा", "आइषा"),
    (" आइशा ", " आइषा "),
    ("बज्गैन्", "बजगाईं"),
    (" बज्गैन् ", " बजगाईं "),
    ("के. सी.", "के.सी."),
    ("के सी", "के.सी."),
    ("बिश्वोकर्म", "विश्वकर्मा"),
    (" बिश्वोकर्म ", " विश्वकर्मा "),
    ("बनिय", "बानियाँ"),
    (" बनिय ", " बानियाँ "),
    ("रौत्", "राउत"),
    (" रौत् ", " राउत "),
    ("रज्", "राज"),
    (" रज् ", " राज "),
    ("रोकय", "रोकाया"),
    (" रोकय ", " रोकाया "),
    ("स्यङ्तन्", "स्याङ्तान"),
    (" स्यङ्तन् ", " स्याङ्तान "),
    ("अधकरि", "अधिकारी"),
    (" अधकरि ", " अधिकारी "),
    ("अधिकरि", "अधिकारी"),
    (" अधिकरि ", " अधिकारी "),
]


def apply_correct_nepali(name_roman: str, converter: Converter) -> str:
    """Convert name to Nepali using nepali-unicode-converter and correct spellings for known words."""
    name_roman = (name_roman or "").strip()
    if not name_roman:
        return ""
    parts = name_roman.split()
    out = []
    for part in parts:
        key = part.lower().strip()
        if key in CORRECT_NEPALI_WORDS:
            out.append(CORRECT_NEPALI_WORDS[key])
        else:
            try:
                # Pass lowercase so first letter converts (e.g. A -> आ); library expects lowercase roman
                out.append(converter.convert(part.lower()))
            except Exception:
                out.append(part)
    result = " ".join(out)
    for wrong, right in NEPALI_CORRECTIONS:
        result = result.replace(wrong, right)
    if result.endswith(" लम"):
        result = result[:-3] + " लामा"
    return result.strip()


def convert_english_to_nepali(text: str, converter: Converter) -> str:
    """Convert a single English/Roman name to correct Nepali (Devanagari)."""
    if not text or not isinstance(text, str):
        return ""
    text = str(text).strip()
    if not text:
        return ""
    try:
        return apply_correct_nepali(text, converter)
    except Exception:
        return text


def main():
    parser = argparse.ArgumentParser(description="Convert English names to Nepali (Devanagari) in Excel.")
    parser.add_argument("input", nargs="?", default=DEFAULT_INPUT, help="Input Excel file path")
    parser.add_argument("-o", "--output", default=None, help="Output Excel file (default: input name + _Nepali.xlsx)")
    args = parser.parse_args()

    input_path = Path(args.input)
    output_path = Path(args.output) if args.output else input_path.parent / f"{input_path.stem}_Nepali{input_path.suffix}"

    if not input_path.exists():
        print(f"Error: File not found: {input_path}")
        sys.exit(1)

    print(f"Reading: {input_path}")
    df = pd.read_excel(input_path, engine="openpyxl", header=None)

    # First column = names
    name_col = df.columns[NAME_COLUMN_INDEX]
    converter = Converter()

    print("Converting names to Nepali (Devanagari) using nepali-unicode-converter...")
    nepali_names = [
        convert_english_to_nepali(name, converter)
        for name in df[name_col]
    ]
    df["Name_Nepali"] = nepali_names

    output_path.parent.mkdir(parents=True, exist_ok=True)
    df.to_excel(output_path, index=False, engine="openpyxl")
    print(f"Saved: {output_path}")
    print(f"Converted {len(nepali_names)} names.")
    # Sample (skip Nepali print on Windows console if encoding fails)
    try:
        for i in range(min(5, len(df))):
            print(f"  {df[name_col].iloc[i]}  ->  {df['Name_Nepali'].iloc[i]}")
    except UnicodeEncodeError:
        print("  (Open the output Excel to see Nepali names.)")


if __name__ == "__main__":
    main()

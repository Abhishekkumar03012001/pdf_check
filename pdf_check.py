import os, re, difflib
import pandas as pd
import fitz  # PyMuPDF

# === PATHS ===
base_dir = r"C:\Users\DELL\talk2books\backend"
pdf_path = os.path.join(base_dir, "Determine the Underlying Unmodified Auto Liability.pdf")
excel_path = os.path.join(base_dir, "Commercial_Umbrella_Rule3.xlsx")

# === STEP 1: Extract text ===
def extract_pdf_text(pdf_file):
    text = ""
    with fitz.open(pdf_file) as doc:
        for page in doc:
            text += page.get_text("text")
    # collapse whitespace
    return re.sub(r"\s+", " ", text).strip().lower()

pdf_text = extract_pdf_text(pdf_path)

# === STEP 2: Load Excel ===
rule_df = pd.read_excel(excel_path, sheet_name="RULE 3", engine="openpyxl")
control_df = pd.read_excel(excel_path, sheet_name="Control", engine="openpyxl")
rule_df.columns = rule_df.columns.str.strip()
control_df.columns = control_df.columns.str.strip()

# === STEP 3: get state and edition dynamically ===
state = ""
edition = ""
for col in control_df.columns:
    header = col.strip().lower()
    vals = control_df[col].dropna().astype(str).tolist()
    if not vals:
        continue
    val = vals[0].strip().lower()
    if "state" in header and not state:
        state = val
    if "edition" in header and not edition:
        edition = val
print(f"Detected state: {state or 'N/A'} | edition: {edition or 'N/A'}")

# === STEP 4: Normalization helpers ===
def normalize(t: str) -> str:
    t = str(t).lower()
    t = re.sub(r"header:|footer:|custom word search|blank pages|text anomaly|text color.*", "", t)
    t = re.sub(r"[^\w©]+", " ", t)
    return re.sub(r"\s+", " ", t).strip()

pdf_norm = normalize(pdf_text)

def fuzzy_match(phrase: str, pdf_text: str) -> bool:
    phrase = normalize(phrase)
    if not phrase:
        return False

    # Dynamic keywords
    if "state name" in phrase and state:
        return state in pdf_text
    if "edition" in phrase and edition:
        return edition in pdf_text

    # quick direct inclusion
    if phrase in pdf_text:
        return True

    # Fuzzy token overlap
    pdf_tokens = set(pdf_text.split())
    phrase_tokens = set(phrase.split())
    if not phrase_tokens:
        return False
    overlap = len(pdf_tokens & phrase_tokens) / len(phrase_tokens)
    if overlap >= 0.6:  # at least 60% word overlap
        return True

    # Fallback: sequence matcher ratio
    ratio = difflib.SequenceMatcher(None, phrase, pdf_text).quick_ratio()
    return ratio > 0.75

# === STEP 5: Compare each row ===
results = []
for _, row in rule_df.iterrows():
    qc_text = row.get("QC", "")
    rule_text = row.get("Rules", "")

    qc_match = fuzzy_match(qc_text, pdf_norm)
    rule_match = fuzzy_match(rule_text, pdf_norm)

    results.append("yes" if qc_match or rule_match else "no")

rule_df["Result"] = results

# === STEP 6: Write results back ===
with pd.ExcelWriter(excel_path, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
    rule_df.to_excel(writer, sheet_name="RULE 3", index=False)

print("✅ RULE 3 sheet updated — fuzzy matching applied successfully.")

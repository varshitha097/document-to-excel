import pdfplumber
import docx
import pandas as pd
import re
import os


def extract_text(file_path):
    ext = os.path.splitext(file_path)[1]
    text = ""

    if ext == ".pdf":
        with pdfplumber.open(file_path) as pdf:
            for page in pdf.pages:
                text += page.extract_text() + " "

    elif ext == ".docx":
        doc = docx.Document(file_path)
        for para in doc.paragraphs:
            text += para.text + " "

    elif ext == ".xlsx":
        df = pd.read_excel(file_path)
        text = " ".join(df.astype(str).values.flatten())

    else:
        raise Exception("Unsupported file type")

    return text


def split_sentences(text):
    sentences = re.split(r'\.\s+', text)
    return [s.strip() for s in sentences if s.strip()]


def classify_sentence(sentence):
    s = sentence.lower()

    if s.startswith("if"):
        return "Conditional"
    elif "should" in s or "must" in s:
        return "Recommendation"
    elif "because" in s:
        return "Reason / Cause"
    elif "is" in s or "are" in s:
        return "Statement"
    else:
        return "Other"


def match_keywords(sentence, keywords):
    matched = [k for k in keywords if k.lower() in sentence.lower()]
    return ", ".join(matched) if matched else "None"


def create_excel(sentences, keywords):
    data = []

    for i, sentence in enumerate(sentences, start=1):
        data.append([
            i,
            sentence,
            classify_sentence(sentence),
            match_keywords(sentence, keywords)
        ])

    df = pd.DataFrame(
        data,
        columns=["S.No", "Sentence", "Structure", "Keyword Match"]
    )

    df.to_excel("output.xlsx", index=False)


# ---------- RUN PROGRAM ----------
file_path = "input_files/sample.pdf"   # <-- your PDF
keywords = ["AI", "data", "security", "cloud"]

text = extract_text(file_path)
sentences = split_sentences(text)
create_excel(sentences, keywords)

print("✅ Excel file created successfully!")
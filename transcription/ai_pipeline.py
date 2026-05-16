import os
import warnings
warnings.filterwarnings("ignore")
os.environ["PATH"] += os.pathsep + r"C:\ffmpeg\bin"

import whisper
import spacy

# Load models once when server starts
whisper_model = whisper.load_model("base")
nlp = spacy.load("en_core_web_sm")

MEDICAL_ABBREVIATIONS = {
    "pt":  "patient",
    "hx":  "history",
    "dx":  "diagnosis",
    "rx":  "prescription",
    "tx":  "treatment",
    "bp":  "blood pressure",
    "hr":  "heart rate",
    "sob": "shortness of breath",
    "c/o": "complaining of",
    "h/o": "history of",
    "yo":  "year old",
    "htn": "hypertension",
    "dm":  "diabetes mellitus",
    "cad": "coronary artery disease",
}

def transcribe_audio(audio_path):
    """Step 1: Whisper converts audio → raw text"""
    result = whisper_model.transcribe(audio_path)
    return result["text"]

def process_nlp(raw_text):
    """Step 2: Clean text, expand abbreviations, extract entities"""
    text = raw_text.lower()

    # Expand medical abbreviations
    for abbr, full in MEDICAL_ABBREVIATIONS.items():
        text = text.replace(f" {abbr} ", f" {full} ")

    # spaCy processing
    doc = nlp(text)

    # Extract named entities
    entities = [(ent.text, ent.label_) for ent in doc.ents]

    # Rebuild sentences with proper capitalisation
    sentences = [sent.text.strip().capitalize() for sent in doc.sents]
    processed = ". ".join(s for s in sentences if s)

    return processed, entities

def structure_clinical_document(processed_text, entities):
    """Step 3: Sort sentences into clinical sections"""
    sections = {
        "chief_complaint": "",
        "history":         "",
        "examination":     "",
        "diagnosis":       "",
        "prescription":    "",
        "treatment_plan":  "",
        "follow_up":       "",
    }

    lines = processed_text.split(". ")

    for line in lines:
        line = line.strip()
        if not line:
            continue
        lower = line.lower()

        if any(w in lower for w in ["complain", "present", "symptom", "chief", "came in", "c/o", "reports"]):
            sections["chief_complaint"] += line + ".\n"
        elif any(w in lower for w in ["history", "past", "previous", "family", "surgical", "allerg", "born"]):
            sections["history"] += line + ".\n"
        elif any(w in lower for w in ["examin", "found", "noted", "vital", "pulse", "blood pressure", "temperature", "auscult", "palpat"]):
            sections["examination"] += line + ".\n"
        elif any(w in lower for w in ["diagnos", "condition", "disorder", "disease", "impression", "assess"]):
            sections["diagnosis"] += line + ".\n"
        elif any(w in lower for w in ["prescri", "tablet", "capsule", "mg", "dose", "drug", "medicine", "medic", "syrup", "inject"]):
            sections["prescription"] += line + ".\n"
        elif any(w in lower for w in ["follow", "review", "return", "next visit", "come back", "appointment"]):
            sections["follow_up"] += line + ".\n"
        else:
            sections["treatment_plan"] += line + ".\n"

    return sections
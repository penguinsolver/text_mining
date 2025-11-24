#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
textmining.py
Doel: Topic-modellering via kernwoordmatching.
- Leest texts.xlsx en topics.xlsx.
- Genereert dummydata als deze bestanden ontbreken.
- Matcht topics aan teksten op basis van keywords.
- Output: output.xlsx met gematchte topics.
- Resultaten worden opgeslagen in de map 'results_textmining'.
"""

import os
import re
import math
import shlex
import pandas as pd
from typing import List, Tuple, Dict

# ==========================
# === CONFIGURATIE ===
# ==========================
CONFIG = {
    "TEXTS_FILE": "texts.xlsx",
    "TOPICS_FILE": "topics.xlsx",
    "OUTPUT_DIR": "results_textmining",
    "OUTPUT_FILE": "output.xlsx",
    
    "TEXT_COLUMN": "text",
    "TOPIC_COLUMN": "topic",
    "KEYWORDS_COLUMN": "keywords",
    
    "GENERATE_DUMMY_IF_MISSING": True,
}

def info(msg): print(f"[INFO] {msg}")
def warn(msg): print(f"[WAARSCHUWING] {msg}")
def err(msg):  print(f"[FOUT] {msg}")

def ensure_output_dir(directory: str):
    if not os.path.exists(directory):
        os.makedirs(directory)
        info(f"Map aangemaakt: {directory}")

def get_path(filename: str) -> str:
    return os.path.join(CONFIG["OUTPUT_DIR"], filename)

# ---------- Dummy Data ----------
def genereer_dummy_bestanden():
    texts_path = CONFIG["TEXTS_FILE"]
    topics_path = CONFIG["TOPICS_FILE"]
    
    if not os.path.exists(texts_path):
        df_t = pd.DataFrame({
            "id": [1, 2, 3, 4, 5],
            "text": [
                "Kunstmatige intelligentie verandert de manier waarop we werken.",
                "De economie groeit door nieuwe investeringen in technologie.",
                "Sport en gezondheid worden steeds belangrijker in de samenleving.",
                "Machine learning en AI worden gebruikt in medische toepassingen.",
                "Politiek debat over klimaatverandering en duurzaamheid.",
            ]
        })
        df_t.to_excel(texts_path, index=False)
        info(f"Dummy aangemaakt: {texts_path}")

    if not os.path.exists(topics_path):
        df_tp = pd.DataFrame({
            "topic": ["technologie", "economie", "gezondheid", "sport", "milieu"],
            "keywords": [
                "ai, kunstmatige intelligentie, machine learning",
                "economie, investering, markt",
                "gezondheid, medisch, ziekenhuis",
                "sport, voetbal, fitness",
                "klimaat, duurzaamheid, energie",
            ]
        })
        df_tp.to_excel(topics_path, index=False)
        info(f"Dummy aangemaakt: {topics_path}")

# ---------- Logica ----------
def _naar_lower_str(x) -> str:
    if x is None or (isinstance(x, float) and math.isnan(x)):
        return ""
    return str(x).strip().lower()

def parseer_kernwoorden(celwaarde: object) -> List[str]:
    s = _naar_lower_str(celwaarde)
    if not s:
        return []
    if "," in s or ";" in s:
        delen = re.split(r"[,;]", s)
        return [d.strip() for d in delen if d.strip()]
    try:
        delen = shlex.split(s)
    except ValueError:
        delen = s.split()
    return [d.strip() for d in delen if d.strip()]

def bouw_topic_index(df_topics: pd.DataFrame, topic_kolom: str, kw_kolom: str) -> Tuple[List[str], Dict[str, List[re.Pattern]]]:
    topics_volgorde = []
    topic_naar_patronen = {}

    for _, rij in df_topics.iterrows():
        topic = _naar_lower_str(rij.get(topic_kolom, ""))
        if not topic: continue
        kernwoorden = parseer_kernwoorden(rij.get(kw_kolom))
        if not kernwoorden: continue
        
        patronen = [re.compile(rf"(?<!\w){re.escape(kw)}(?!\w)", flags=re.IGNORECASE) for kw in kernwoorden]
        if topic not in topic_naar_patronen:
            topics_volgorde.append(topic)
            topic_naar_patronen[topic] = []
        topic_naar_patronen[topic].extend(patronen)

    return topics_volgorde, topic_naar_patronen

def match_topics(tekst: str, topics_volgorde: List[str], topic_naar_patronen: Dict[str, List[re.Pattern]]) -> List[str]:
    tekst_norm = _naar_lower_str(tekst)
    matches = []
    for topic in topics_volgorde:
        patronen = topic_naar_patronen.get(topic, [])
        if any(p.search(tekst_norm) for p in patronen):
            matches.append(topic)
    return matches

def main():
    print("=== START TEXT MINING ===")
    try:
        ensure_output_dir(CONFIG["OUTPUT_DIR"])
        
        # Check input files
        if CONFIG["GENERATE_DUMMY_IF_MISSING"]:
            if not os.path.exists(CONFIG["TEXTS_FILE"]) or not os.path.exists(CONFIG["TOPICS_FILE"]):
                warn("Invoerbestanden ontbreken. Dummydata wordt gemaakt.")
                genereer_dummy_bestanden()
        
        if not os.path.exists(CONFIG["TEXTS_FILE"]):
            err(f"Bestand '{CONFIG['TEXTS_FILE']}' niet gevonden.")
            return
        if not os.path.exists(CONFIG["TOPICS_FILE"]):
            err(f"Bestand '{CONFIG['TOPICS_FILE']}' niet gevonden.")
            return

        # Load data
        df_texts = pd.read_excel(CONFIG["TEXTS_FILE"])
        if CONFIG["TEXT_COLUMN"] not in df_texts.columns:
            err(f"Kolom '{CONFIG['TEXT_COLUMN']}' niet gevonden in {CONFIG['TEXTS_FILE']}.")
            return
            
        df_topics = pd.read_excel(CONFIG["TOPICS_FILE"])
        if CONFIG["TOPIC_COLUMN"] not in df_topics.columns or CONFIG["KEYWORDS_COLUMN"] not in df_topics.columns:
            err(f"Kolommen '{CONFIG['TOPIC_COLUMN']}' en/of '{CONFIG['KEYWORDS_COLUMN']}' niet gevonden in {CONFIG['TOPICS_FILE']}.")
            return

        # Process
        info("Index opbouwen...")
        topics_volgorde, topic_naar_patronen = bouw_topic_index(df_topics, CONFIG["TOPIC_COLUMN"], CONFIG["KEYWORDS_COLUMN"])
        
        info(f"Matchen van {len(df_texts)} teksten...")
        gevonden_labels = []
        for _, rij in df_texts.iterrows():
            tekstwaarde = rij.get(CONFIG["TEXT_COLUMN"], "")
            labels = match_topics(tekstwaarde, topics_volgorde, topic_naar_patronen)
            gevonden_labels.append(labels)

        df_texts["topics_matched"] = [", ".join(lbls) if lbls else "" for lbls in gevonden_labels]
        
        out_path = get_path(CONFIG["OUTPUT_FILE"])
        df_texts.to_excel(out_path, index=False)
        info(f"Klaar! Resultaat opgeslagen in: {out_path}")

    except Exception as e:
        err(f"Er is een onverwachte fout opgetreden:\n{e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    main()

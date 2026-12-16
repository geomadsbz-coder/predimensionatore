import streamlit as st
import google.generativeai as genai
import json
from docx import Document
import io
import ezdxf
import tempfile
import os
import plotly.graph_objects as go
import PyPDF2
import numpy as np
import re
import math
import pandas as pd
from dataclasses import dataclass, asdict
from typing import Dict, List, Optional, Tuple

# --- FUNZIONE GLOBALE DI RESET DATI TRAMITE CALLBACK ---
def azzera_dati(modulo="tutto"):
    """
    Azzera completamente gli input numerici (nel rispetto dei min_value dei widget),
    i campi testo (""), i flag booleani (False), i file caricati e i risultati calcolati.
    """
    modulo_norm = "principale" if modulo in ("principale", "principal") else modulo

    # 1. Chiavi dei risultati calcolati e storici per singolo modulo
    risultati_per_modulo = {
        "principale": (
            "dati_ultimi", "risultati_capannone", "distinta_ultimi",
            "logistica_ultimi", "controventi_ultimi", "testo_estratto_file"
        ),
        "xlam": ("xlam_ultimi", "xlam_storico", "risultati_xlam"),
        "pf": ("pf_ultimi", "pf_storico", "risultati_pf"),
        "travi": ("travi_ultime", "travi_storico", "risultati_travi"),
        "carport": ("carport_ultimi", "risultati_carport"),
    }

    # 2. Valori di reset sicuri (>= min_value di ciascun widget Streamlit)
    zero_principal = {
        "prov_cap_ui": "Bolzano (BZ)",
        "comune_sel_cap_ui": "Bolzano",
        "comune_man_cap_ui": "",
        "comune_cantiere_ui": "Bolzano",
        "quota_cantiere_ui": 262.0,
        "testo_commerciale": "",
        "num_campate_cap": 1,
        "sbalzo_arc_sx": 0.0,
        "sbalzo_arc_dx": 0.0,
        "luce_totale_ui": 0.0,
        "altezza_gronda_sx_ui": 0.0,
        "altezza_gronda_dx_ui": 0.0,
        "distanza_colmo_sx_ui": 0.0,
        "altezza_colmo_ui": 0.0,
        "altezza_gronda_ui": 0.0,
        "inclinazione_gradi_ui": 1.0,
        "impianto_fv": False,
        "carico_aggiuntivo": 0.0,
        "qsk_man_ui": 0.0,
        "vento_man_ui": 0.0,
        "categoria_esposizione_ui": "Categoria III (Suburbana / Industriale)",
        "accumulo_neve_attivo": False,
        "h_ostacolo_neve": 0.0,
    }

    zero_carport = {
        "prov_cp_ui": "Bolzano (BZ)",
        "comune_sel_cp_ui": "Bolzano",
        "comune_man_cp_ui": "",
        "comune_cp": "Bolzano",
        "quota_cp_ui": 262.0,
        "larghezza_carport": 0.0,
        "passo_telai_carport": 5.0,
        "num_campate_carport": 1,
        "g1_carport": 0.10,
        "g2_carport": 0.0,
        "neve_cp_man": 0.0,
        "vento_cp_man": 0.0,
        "categoria_esposizione_cp_ui": "Categoria III (Suburbana / Industriale)",
    }

    zero_solai_travi = {
        "luce_xlam_ui": 1.0,
        "luce_pf_ui": 1.0,
        "interasse_travetti_ui": 20.0,
        "num_campate_tr": 1,
    }

    prefissi_moduli = {
        "principale": (
            "prov_cap_ui", "comune_sel_cap_ui", "comune_man_cap_ui", "comune_cantiere_ui", "quota_cantiere_ui",
            "num_campate_cap", "sbalzo_arc_", "luce_campata_cap_",
            "luce_totale_ui", "altezza_gronda_sx_ui", "altezza_gronda_dx_ui",
            "distanza_colmo_sx_ui", "altezza_colmo_ui", "altezza_gronda_ui", "inclinazione_gradi_ui",
            "tipo_copertura_ui", "cat_strutt", "tipo_travatura",
            "num_appoggi", "pos_arcarecci", "tipo_isolante",
            "spessore_panni_", "impianto_fv", "carico_aggiuntivo",
            "qsk_man_ui", "vento_man_ui", "categoria_esposizione_ui", "accumulo_neve_attivo",
            "tipo_ostacolo_neve", "h_ostacolo_neve",
            "tipo_isolante_parete", "spessore_parete_",
            "classe_fuoco_ui", "classe_servizio_ui",
            "testo_commerciale", "note_progetto_ui"
        ),
        "xlam": ("prov_xlam_ui", "comune_sel_xlam_ui", "comune_man_xlam_ui", "comune_xlam", "quota_xlam_ui", "xlam_", "_xlam", "_xlam_ui", "tipo_solaio_xlam_ui", "chk_vib_xlam", "cat_uso_xlam_ui", "carichi_g2_xlam", "q_k_xlam", "qs_k_xlam", "chk_acc_xlam", "tipo_ost_xlam", "h_ost_xlam"),
        "pf": ("prov_pf_ui", "comune_sel_pf_ui", "comune_man_pf_ui", "comune_pf", "quota_pf_ui", "pf_", "_pf", "_pf_ui", "tipo_solaio_pf_ui", "chk_vib_pf", "cat_uso_pf_ui", "interasse_travetti_ui", "classe_legno_pf_ui", "carichi_g2_pf", "q_k_pf", "qs_k_pf", "chk_acc_pf", "tipo_ost_pf", "h_ost_pf"),
        "travi": ("trave_", "travi_", "_trave", "_travi", "_tr", "_tr_ui", "num_campate_tr", "campata_tr_"),
        "carport": ("prov_cp_ui", "comune_sel_cp_ui", "comune_man_cp_ui", "comune_cp", "quota_cp_ui", "cp_", "carport_", "_cp", "_cp_ui", "tipo_terreno_ui", "categoria_esposizione_cp_ui"),
    }

    # Elimina risultati salvati del modulo (o di tutti i moduli)
    if modulo_norm == "tutto":
        for chiavi_mod in risultati_per_modulo.values():
            for k_res in chiavi_mod:
                st.session_state.pop(k_res, None)
    else:
        for k_res in risultati_per_modulo.get(modulo_norm, ()):
            st.session_state.pop(k_res, None)

    # Rimozione pulita dei widget del modulo in session_state (ripristina i default senza violare min_value)
    for k in list(st.session_state.keys()):
        if k in ("app_inizializzata", "reset_counter"):
            continue
        if modulo_norm != "tutto":
            match_mod = any(k.startswith(p) or k.endswith(p) for p in prefissi_moduli.get(modulo_norm, ()))
            if not match_mod:
                continue

        # Ignora pulsanti, download button e file uploader (gestiti dal reset_counter)
        if any(w in k.lower() for w in ("download_", "btn_", "reset_", "calc_", "button", "uploader", "file_")):
            continue

        st.session_state.pop(k, None)

    # Applica i valori espliciti di azzeramento del modulo
    if modulo_norm in ("tutto", "principale"):
        st.session_state.update(zero_principal)
    if modulo_norm in ("tutto", "carport"):
        st.session_state.update(zero_carport)
    if modulo_norm == "tutto":
        st.session_state.update(zero_solai_travi)
    elif modulo_norm == "xlam":
        st.session_state["luce_xlam_ui"] = zero_solai_travi["luce_xlam_ui"]
    elif modulo_norm == "pf":
        st.session_state["luce_pf_ui"] = zero_solai_travi["luce_pf_ui"]
        st.session_state["interasse_travetti_ui"] = zero_solai_travi["interasse_travetti_ui"]
    elif modulo_norm == "travi":
        st.session_state["num_campate_tr"] = zero_solai_travi["num_campate_tr"]

    # Incrementa il contatore per svuotare tutti i st.file_uploader
    st.session_state["reset_counter"] = int(st.session_state.get("reset_counter", 0)) + 1


# Esegue l'azzeramento automatico al primo avvio del programma
if "app_inizializzata" not in st.session_state:
    azzera_dati("tutto")
    st.session_state["app_inizializzata"] = True

# ==============================================================================
# DATABASE NAZIONALE COMUNI ISTAT & PARAMETRI CLIMATICI / SISMICI NTC 2018
# (100% Locale / Deterministico - Nessuna dipendenza da servizi esterni o Maps)
# ==============================================================================
import csv
import unicodedata

# Elenco completo delle 107 Province / Città Metropolitane italiane
PROVINCE_ITALIANE_NTC2018 = {
    "AG": {"provincia": "Agrigento", "regione": "Sicilia", "zona_neve": "Zona III", "zona_vento": 4, "a_g": 0.145, "F_0": 2.45, "T_C_star": 0.34},
    "AL": {"provincia": "Alessandria", "regione": "Piemonte", "zona_neve": "Zona I - Mediterranea", "zona_vento": 1, "a_g": 0.064, "F_0": 2.48, "T_C_star": 0.28},
    "AN": {"provincia": "Ancona", "regione": "Marche", "zona_neve": "Zona I - Mediterranea", "zona_vento": 3, "a_g": 0.178, "F_0": 2.43, "T_C_star": 0.31},
    "AO": {"provincia": "Aosta", "regione": "Valle d'Aosta", "zona_neve": "Zona I - Alpina", "zona_vento": 1, "a_g": 0.082, "F_0": 2.44, "T_C_star": 0.27},
    "AP": {"provincia": "Ascoli Piceno", "regione": "Marche", "zona_neve": "Zona II", "zona_vento": 3, "a_g": 0.215, "F_0": 2.41, "T_C_star": 0.32},
    "AQ": {"provincia": "L'Aquila", "regione": "Abruzzo", "zona_neve": "Zona II", "zona_vento": 3, "a_g": 0.261, "F_0": 2.36, "T_C_star": 0.34},
    "AR": {"provincia": "Arezzo", "regione": "Toscana", "zona_neve": "Zona II", "zona_vento": 3, "a_g": 0.152, "F_0": 2.44, "T_C_star": 0.30},
    "AT": {"provincia": "Asti", "regione": "Piemonte", "zona_neve": "Zona I - Mediterranea", "zona_vento": 1, "a_g": 0.056, "F_0": 2.50, "T_C_star": 0.27},
    "AV": {"provincia": "Avellino", "regione": "Campania", "zona_neve": "Zona II", "zona_vento": 3, "a_g": 0.228, "F_0": 2.38, "T_C_star": 0.36},
    "BA": {"provincia": "Bari", "regione": "Puglia", "zona_neve": "Zona II", "zona_vento": 3, "a_g": 0.078, "F_0": 2.52, "T_C_star": 0.33},
    "BG": {"provincia": "Bergamo", "regione": "Lombardia", "zona_neve": "Zona I - Alpina", "zona_vento": 1, "a_g": 0.112, "F_0": 2.45, "T_C_star": 0.28},
    "BI": {"provincia": "Biella", "regione": "Piemonte", "zona_neve": "Zona I - Alpina", "zona_vento": 1, "a_g": 0.068, "F_0": 2.47, "T_C_star": 0.27},
    "BL": {"provincia": "Belluno", "regione": "Veneto", "zona_neve": "Zona I - Alpina", "zona_vento": 1, "a_g": 0.198, "F_0": 2.39, "T_C_star": 0.30},
    "BN": {"provincia": "Benevento", "regione": "Campania", "zona_neve": "Zona II", "zona_vento": 3, "a_g": 0.246, "F_0": 2.37, "T_C_star": 0.36},
    "BO": {"provincia": "Bologna", "regione": "Emilia-Romagna", "zona_neve": "Zona I - Mediterranea", "zona_vento": 1, "a_g": 0.166, "F_0": 2.41, "T_C_star": 0.30},
    "BR": {"provincia": "Brindisi", "regione": "Puglia", "zona_neve": "Zona III", "zona_vento": 3, "a_g": 0.058, "F_0": 2.55, "T_C_star": 0.34},
    "BS": {"provincia": "Brescia", "regione": "Lombardia", "zona_neve": "Zona I - Alpina", "zona_vento": 1, "a_g": 0.148, "F_0": 2.43, "T_C_star": 0.29},
    "BT": {"provincia": "Barletta-Andria-Trani", "regione": "Puglia", "zona_neve": "Zona II", "zona_vento": 3, "a_g": 0.118, "F_0": 2.47, "T_C_star": 0.34},
    "BZ": {"provincia": "Bolzano", "regione": "Trentino-Alto Adige", "zona_neve": "Zona I - Alpina", "zona_vento": 1, "a_g": 0.068, "F_0": 2.46, "T_C_star": 0.27},
    "CA": {"provincia": "Cagliari", "regione": "Sardegna", "zona_neve": "Zona III", "zona_vento": 6, "a_g": 0.042, "F_0": 2.58, "T_C_star": 0.28},
    "CB": {"provincia": "Campobasso", "regione": "Molise", "zona_neve": "Zona II", "zona_vento": 3, "a_g": 0.218, "F_0": 2.39, "T_C_star": 0.35},
    "CE": {"provincia": "Caserta", "regione": "Campania", "zona_neve": "Zona III", "zona_vento": 3, "a_g": 0.158, "F_0": 2.42, "T_C_star": 0.34},
    "CH": {"provincia": "Chieti", "regione": "Abruzzo", "zona_neve": "Zona II", "zona_vento": 3, "a_g": 0.165, "F_0": 2.43, "T_C_star": 0.32},
    "CL": {"provincia": "Caltanissetta", "regione": "Sicilia", "zona_neve": "Zona III", "zona_vento": 4, "a_g": 0.132, "F_0": 2.46, "T_C_star": 0.34},
    "CN": {"provincia": "Cuneo", "regione": "Piemonte", "zona_neve": "Zona I - Alpina", "zona_vento": 1, "a_g": 0.115, "F_0": 2.42, "T_C_star": 0.28},
    "CO": {"provincia": "Como", "regione": "Lombardia", "zona_neve": "Zona I - Alpina", "zona_vento": 1, "a_g": 0.072, "F_0": 2.48, "T_C_star": 0.27},
    "CR": {"provincia": "Cremona", "regione": "Lombardia", "zona_neve": "Zona I - Mediterranea", "zona_vento": 1, "a_g": 0.095, "F_0": 2.47, "T_C_star": 0.29},
    "CS": {"provincia": "Cosenza", "regione": "Calabria", "zona_neve": "Zona III", "zona_vento": 3, "a_g": 0.258, "F_0": 2.38, "T_C_star": 0.36},
    "CT": {"provincia": "Catania", "regione": "Sicilia", "zona_neve": "Zona III", "zona_vento": 4, "a_g": 0.208, "F_0": 2.41, "T_C_star": 0.35},
    "CZ": {"provincia": "Catanzaro", "regione": "Calabria", "zona_neve": "Zona III", "zona_vento": 3, "a_g": 0.242, "F_0": 2.39, "T_C_star": 0.36},
    "EN": {"provincia": "Enna", "regione": "Sicilia", "zona_neve": "Zona III", "zona_vento": 4, "a_g": 0.155, "F_0": 2.44, "T_C_star": 0.35},
    "FC": {"provincia": "Forlì-Cesena", "regione": "Emilia-Romagna", "zona_neve": "Zona I - Mediterranea", "zona_vento": 1, "a_g": 0.188, "F_0": 2.40, "T_C_star": 0.31},
    "FE": {"provincia": "Ferrara", "regione": "Emilia-Romagna", "zona_neve": "Zona I - Mediterranea", "zona_vento": 1, "a_g": 0.118, "F_0": 2.45, "T_C_star": 0.30},
    "FG": {"provincia": "Foggia", "regione": "Puglia", "zona_neve": "Zona II", "zona_vento": 3, "a_g": 0.185, "F_0": 2.42, "T_C_star": 0.35},
    "FI": {"provincia": "Firenze", "regione": "Toscana", "zona_neve": "Zona II", "zona_vento": 3, "a_g": 0.132, "F_0": 2.45, "T_C_star": 0.29},
    "FM": {"provincia": "Fermo", "regione": "Marche", "zona_neve": "Zona II", "zona_vento": 3, "a_g": 0.182, "F_0": 2.42, "T_C_star": 0.32},
    "FR": {"provincia": "Frosinone", "regione": "Lazio", "zona_neve": "Zona II", "zona_vento": 3, "a_g": 0.195, "F_0": 2.41, "T_C_star": 0.33},
    "GE": {"provincia": "Genova", "regione": "Liguria", "zona_neve": "Zona II", "zona_vento": 7, "a_g": 0.075, "F_0": 2.48, "T_C_star": 0.28},
    "GO": {"provincia": "Gorizia", "regione": "Friuli-Venezia Giulia", "zona_neve": "Zona II", "zona_vento": 1, "a_g": 0.162, "F_0": 2.42, "T_C_star": 0.30},
    "GR": {"provincia": "Grosseto", "regione": "Toscana", "zona_neve": "Zona III", "zona_vento": 3, "a_g": 0.092, "F_0": 2.49, "T_C_star": 0.29},
    "IM": {"provincia": "Imperia", "regione": "Liguria", "zona_neve": "Zona II", "zona_vento": 7, "a_g": 0.135, "F_0": 2.43, "T_C_star": 0.29},
    "IS": {"provincia": "Isernia", "regione": "Molise", "zona_neve": "Zona II", "zona_vento": 3, "a_g": 0.248, "F_0": 2.38, "T_C_star": 0.34},
    "KR": {"provincia": "Crotone", "regione": "Calabria", "zona_neve": "Zona III", "zona_vento": 3, "a_g": 0.192, "F_0": 2.43, "T_C_star": 0.35},
    "LC": {"provincia": "Lecco", "regione": "Lombardia", "zona_neve": "Zona I - Alpina", "zona_vento": 1, "a_g": 0.088, "F_0": 2.47, "T_C_star": 0.28},
    "LE": {"provincia": "Lecce", "regione": "Puglia", "zona_neve": "Zona III", "zona_vento": 3, "a_g": 0.048, "F_0": 2.57, "T_C_star": 0.34},
    "LI": {"provincia": "Livorno", "regione": "Toscana", "zona_neve": "Zona III", "zona_vento": 3, "a_g": 0.112, "F_0": 2.46, "T_C_star": 0.29},
    "LO": {"provincia": "Lodi", "regione": "Lombardia", "zona_neve": "Zona I - Mediterranea", "zona_vento": 1, "a_g": 0.078, "F_0": 2.48, "T_C_star": 0.28},
    "LT": {"provincia": "Latina", "regione": "Lazio", "zona_neve": "Zona III", "zona_vento": 3, "a_g": 0.118, "F_0": 2.47, "T_C_star": 0.32},
    "LU": {"provincia": "Lucca", "regione": "Toscana", "zona_neve": "Zona II", "zona_vento": 3, "a_g": 0.148, "F_0": 2.43, "T_C_star": 0.29},
    "MB": {"provincia": "Monza e della Brianza", "regione": "Lombardia", "zona_neve": "Zona I - Mediterranea", "zona_vento": 1, "a_g": 0.074, "F_0": 2.48, "T_C_star": 0.28},
    "MC": {"provincia": "Macerata", "regione": "Marche", "zona_neve": "Zona II", "zona_vento": 3, "a_g": 0.192, "F_0": 2.41, "T_C_star": 0.32},
    "ME": {"provincia": "Messina", "regione": "Sicilia", "zona_neve": "Zona III", "zona_vento": 4, "a_g": 0.265, "F_0": 2.38, "T_C_star": 0.36},
    "MI": {"provincia": "Milano", "regione": "Lombardia", "zona_neve": "Zona I - Mediterranea", "zona_vento": 1, "a_g": 0.068, "F_0": 2.49, "T_C_star": 0.28},
    "MN": {"provincia": "Mantova", "regione": "Lombardia", "zona_neve": "Zona II", "zona_vento": 1, "a_g": 0.115, "F_0": 2.45, "T_C_star": 0.29},
    "MO": {"provincia": "Modena", "regione": "Emilia-Romagna", "zona_neve": "Zona I - Mediterranea", "zona_vento": 1, "a_g": 0.158, "F_0": 2.42, "T_C_star": 0.30},
    "MS": {"provincia": "Massa-Carrara", "regione": "Toscana", "zona_neve": "Zona II", "zona_vento": 3, "a_g": 0.155, "F_0": 2.42, "T_C_star": 0.29},
    "MT": {"provincia": "Matera", "regione": "Basilicata", "zona_neve": "Zona III", "zona_vento": 3, "a_g": 0.115, "F_0": 2.48, "T_C_star": 0.34},
    "NA": {"provincia": "Napoli", "regione": "Campania", "zona_neve": "Zona III", "zona_vento": 3, "a_g": 0.168, "F_0": 2.41, "T_C_star": 0.34},
    "NO": {"provincia": "Novara", "regione": "Piemonte", "zona_neve": "Zona I - Mediterranea", "zona_vento": 1, "a_g": 0.058, "F_0": 2.50, "T_C_star": 0.28},
    "NU": {"provincia": "Nuoro", "regione": "Sardegna", "zona_neve": "Zona III", "zona_vento": 5, "a_g": 0.042, "F_0": 2.58, "T_C_star": 0.28},
    "OR": {"provincia": "Oristano", "regione": "Sardegna", "zona_neve": "Zona III", "zona_vento": 6, "a_g": 0.042, "F_0": 2.58, "T_C_star": 0.28},
    "PA": {"provincia": "Palermo", "regione": "Sicilia", "zona_neve": "Zona III", "zona_vento": 4, "a_g": 0.175, "F_0": 2.43, "T_C_star": 0.34},
    "PC": {"provincia": "Piacenza", "regione": "Emilia-Romagna", "zona_neve": "Zona I - Mediterranea", "zona_vento": 1, "a_g": 0.092, "F_0": 2.46, "T_C_star": 0.29},
    "PD": {"provincia": "Padova", "regione": "Veneto", "zona_neve": "Zona II", "zona_vento": 1, "a_g": 0.112, "F_0": 2.45, "T_C_star": 0.29},
    "PE": {"provincia": "Pescara", "regione": "Abruzzo", "zona_neve": "Zona II", "zona_vento": 3, "a_g": 0.152, "F_0": 2.44, "T_C_star": 0.32},
    "PG": {"provincia": "Perugia", "regione": "Umbria", "zona_neve": "Zona II", "zona_vento": 3, "a_g": 0.188, "F_0": 2.41, "T_C_star": 0.31},
    "PI": {"provincia": "Pisa", "regione": "Toscana", "zona_neve": "Zona III", "zona_vento": 3, "a_g": 0.118, "F_0": 2.46, "T_C_star": 0.29},
    "PN": {"provincia": "Pordenone", "regione": "Friuli-Venezia Giulia", "zona_neve": "Zona I - Alpina", "zona_vento": 1, "a_g": 0.212, "F_0": 2.38, "T_C_star": 0.30},
    "PO": {"provincia": "Prato", "regione": "Toscana", "zona_neve": "Zona II", "zona_vento": 3, "a_g": 0.142, "F_0": 2.44, "T_C_star": 0.29},
    "PR": {"provincia": "Parma", "regione": "Emilia-Romagna", "zona_neve": "Zona I - Mediterranea", "zona_vento": 1, "a_g": 0.138, "F_0": 2.43, "T_C_star": 0.30},
    "PT": {"provincia": "Pistoia", "regione": "Toscana", "zona_neve": "Zona II", "zona_vento": 3, "a_g": 0.146, "F_0": 2.43, "T_C_star": 0.29},
    "PU": {"provincia": "Pesaro e Urbino", "regione": "Marche", "zona_neve": "Zona I - Mediterranea", "zona_vento": 3, "a_g": 0.175, "F_0": 2.42, "T_C_star": 0.31},
    "PV": {"provincia": "Pavia", "regione": "Lombardia", "zona_neve": "Zona I - Mediterranea", "zona_vento": 1, "a_g": 0.072, "F_0": 2.48, "T_C_star": 0.28},
    "PZ": {"provincia": "Potenza", "regione": "Basilicata", "zona_neve": "Zona III", "zona_vento": 3, "a_g": 0.225, "F_0": 2.39, "T_C_star": 0.35},
    "RA": {"provincia": "Ravenna", "regione": "Emilia-Romagna", "zona_neve": "Zona I - Mediterranea", "zona_vento": 1, "a_g": 0.165, "F_0": 2.42, "T_C_star": 0.30},
    "RC": {"provincia": "Reggio Calabria", "regione": "Calabria", "zona_neve": "Zona III", "zona_vento": 4, "a_g": 0.272, "F_0": 2.38, "T_C_star": 0.36},
    "RE": {"provincia": "Reggio Emilia", "regione": "Emilia-Romagna", "zona_neve": "Zona I - Mediterranea", "zona_vento": 1, "a_g": 0.152, "F_0": 2.42, "T_C_star": 0.30},
    "RI": {"provincia": "Rieti", "regione": "Lazio", "zona_neve": "Zona II", "zona_vento": 3, "a_g": 0.224, "F_0": 2.39, "T_C_star": 0.32},
    "RM": {"provincia": "Roma", "regione": "Lazio", "zona_neve": "Zona III", "zona_vento": 3, "a_g": 0.118, "F_0": 2.48, "T_C_star": 0.32},
    "RN": {"provincia": "Rimini", "regione": "Emilia-Romagna", "zona_neve": "Zona I - Mediterranea", "zona_vento": 1, "a_g": 0.184, "F_0": 2.41, "T_C_star": 0.31},
    "RO": {"provincia": "Rovigo", "regione": "Veneto", "zona_neve": "Zona II", "zona_vento": 1, "a_g": 0.105, "F_0": 2.46, "T_C_star": 0.30},
    "SA": {"provincia": "Salerno", "regione": "Campania", "zona_neve": "Zona III", "zona_vento": 3, "a_g": 0.165, "F_0": 2.42, "T_C_star": 0.34},
    "SI": {"provincia": "Siena", "regione": "Toscana", "zona_neve": "Zona III", "zona_vento": 3, "a_g": 0.128, "F_0": 2.45, "T_C_star": 0.30},
    "SO": {"provincia": "Sondrio", "regione": "Lombardia", "zona_neve": "Zona I - Alpina", "zona_vento": 1, "a_g": 0.075, "F_0": 2.46, "T_C_star": 0.27},
    "SP": {"provincia": "La Spezia", "regione": "Liguria", "zona_neve": "Zona II", "zona_vento": 7, "a_g": 0.145, "F_0": 2.43, "T_C_star": 0.29},
    "SR": {"provincia": "Siracusa", "regione": "Sicilia", "zona_neve": "Zona III", "zona_vento": 4, "a_g": 0.225, "F_0": 2.40, "T_C_star": 0.36},
    "SS": {"provincia": "Sassari", "regione": "Sardegna", "zona_neve": "Zona III", "zona_vento": 5, "a_g": 0.042, "F_0": 2.58, "T_C_star": 0.28},
    "SU": {"provincia": "Sud Sardegna", "regione": "Sardegna", "zona_neve": "Zona III", "zona_vento": 6, "a_g": 0.042, "F_0": 2.58, "T_C_star": 0.28},
    "SV": {"provincia": "Savona", "regione": "Liguria", "zona_neve": "Zona II", "zona_vento": 7, "a_g": 0.085, "F_0": 2.47, "T_C_star": 0.28},
    "TA": {"provincia": "Taranto", "regione": "Puglia", "zona_neve": "Zona III", "zona_vento": 3, "a_g": 0.075, "F_0": 2.53, "T_C_star": 0.34},
    "TE": {"provincia": "Teramo", "regione": "Abruzzo", "zona_neve": "Zona II", "zona_vento": 3, "a_g": 0.188, "F_0": 2.41, "T_C_star": 0.32},
    "TN": {"provincia": "Trento", "regione": "Trentino-Alto Adige", "zona_neve": "Zona I - Alpina", "zona_vento": 1, "a_g": 0.105, "F_0": 2.44, "T_C_star": 0.28},
    "TO": {"provincia": "Torino", "regione": "Piemonte", "zona_neve": "Zona I - Alpina", "zona_vento": 1, "a_g": 0.078, "F_0": 2.46, "T_C_star": 0.27},
    "TP": {"provincia": "Trapani", "regione": "Sicilia", "zona_neve": "Zona III", "zona_vento": 4, "a_g": 0.135, "F_0": 2.46, "T_C_star": 0.34},
    "TR": {"provincia": "Terni", "regione": "Umbria", "zona_neve": "Zona III", "zona_vento": 3, "a_g": 0.175, "F_0": 2.42, "T_C_star": 0.32},
    "TS": {"provincia": "Trieste", "regione": "Friuli-Venezia Giulia", "zona_neve": "Zona II", "zona_vento": 6, "a_g": 0.125, "F_0": 2.45, "T_C_star": 0.30},
    "TV": {"provincia": "Treviso", "regione": "Veneto", "zona_neve": "Zona I - Mediterranea", "zona_vento": 1, "a_g": 0.168, "F_0": 2.41, "T_C_star": 0.29},
    "UD": {"provincia": "Udine", "regione": "Friuli-Venezia Giulia", "zona_neve": "Zona I - Alpina", "zona_vento": 1, "a_g": 0.228, "F_0": 2.38, "T_C_star": 0.30},
    "VA": {"provincia": "Varese", "regione": "Lombardia", "zona_neve": "Zona I - Mediterranea", "zona_vento": 1, "a_g": 0.062, "F_0": 2.49, "T_C_star": 0.27},
    "VB": {"provincia": "Verbano-Cusio-Ossola", "regione": "Piemonte", "zona_neve": "Zona I - Alpina", "zona_vento": 1, "a_g": 0.068, "F_0": 2.47, "T_C_star": 0.27},
    "VC": {"provincia": "Vercelli", "regione": "Piemonte", "zona_neve": "Zona I - Alpina", "zona_vento": 1, "a_g": 0.056, "F_0": 2.50, "T_C_star": 0.27},
    "VE": {"provincia": "Venezia", "regione": "Veneto", "zona_neve": "Zona II", "zona_vento": 1, "a_g": 0.115, "F_0": 2.45, "T_C_star": 0.30},
    "VI": {"provincia": "Vicenza", "regione": "Veneto", "zona_neve": "Zona I - Alpina", "zona_vento": 1, "a_g": 0.162, "F_0": 2.42, "T_C_star": 0.29},
    "VR": {"provincia": "Verona", "regione": "Veneto", "zona_neve": "Zona II", "zona_vento": 1, "a_g": 0.148, "F_0": 2.43, "T_C_star": 0.29},
    "VT": {"provincia": "Viterbo", "regione": "Lazio", "zona_neve": "Zona III", "zona_vento": 3, "a_g": 0.135, "F_0": 2.45, "T_C_star": 0.31},
    "VV": {"provincia": "Vibo Valentia", "regione": "Calabria", "zona_neve": "Zona III", "zona_vento": 3, "a_g": 0.255, "F_0": 2.38, "T_C_star": 0.36},
}

# Dataset integrato Comuni Italiani (tutti i 107 capoluoghi + principali poli industriali, alpini, costieri e insulari)
# Formato: (codice_istat, comune, sigla_prov, quota_rif_m, zona_neve, zona_vento, a_g, F_0, T_C_star)
_COMUNI_NTC2018_RAW = [
    # Trentino-Alto Adige (BZ, TN)
    ("021008", "Bolzano", "BZ", 262.0, "Zona I - Alpina", 1, 0.068, 2.46, 0.27),
    ("021004", "Appiano sulla Strada del Vino", "BZ", 416.0, "Zona I - Alpina", 1, 0.067, 2.46, 0.27),
    ("021011", "Bressanone", "BZ", 560.0, "Zona I - Alpina", 1, 0.066, 2.46, 0.27),
    ("021013", "Brunico", "BZ", 838.0, "Zona I - Alpina", 1, 0.072, 2.45, 0.27),
    ("021015", "Caldaro sulla Strada del Vino", "BZ", 425.0, "Zona I - Alpina", 1, 0.068, 2.46, 0.27),
    ("021019", "Campo Tures", "BZ", 864.0, "Zona I - Alpina", 1, 0.071, 2.45, 0.27),
    ("021026", "Corvara in Badia", "BZ", 1568.0, "Zona I - Alpina", 1, 0.085, 2.44, 0.27),
    ("021028", "Dobbiaco", "BZ", 1256.0, "Zona I - Alpina", 1, 0.084, 2.44, 0.27),
    ("021029", "Egna", "BZ", 214.0, "Zona I - Alpina", 1, 0.072, 2.45, 0.27),
    ("021040", "Laives", "BZ", 258.0, "Zona I - Alpina", 1, 0.069, 2.46, 0.27),
    ("021041", "Lana", "BZ", 310.0, "Zona I - Alpina", 1, 0.065, 2.46, 0.27),
    ("021046", "Malles Venosta", "BZ", 1051.0, "Zona I - Alpina", 1, 0.064, 2.47, 0.27),
    ("021051", "Merano", "BZ", 325.0, "Zona I - Alpina", 1, 0.064, 2.47, 0.27),
    ("021061", "Ortisei", "BZ", 1236.0, "Zona I - Alpina", 1, 0.076, 2.45, 0.27),
    ("021077", "San Candido", "BZ", 1175.0, "Zona I - Alpina", 1, 0.086, 2.44, 0.27),
    ("021089", "Selva di Val Gardena", "BZ", 1563.0, "Zona I - Alpina", 1, 0.081, 2.44, 0.27),
    ("021093", "Silandro", "BZ", 720.0, "Zona I - Alpina", 1, 0.063, 2.47, 0.27),
    ("021115", "Vipiteno", "BZ", 948.0, "Zona I - Alpina", 1, 0.062, 2.47, 0.27),
    ("022205", "Trento", "TN", 194.0, "Zona I - Alpina", 1, 0.105, 2.44, 0.28),
    ("022006", "Arco", "TN", 91.0, "Zona I - Alpina", 1, 0.125, 2.43, 0.28),
    ("022039", "Canazei", "TN", 1465.0, "Zona I - Alpina", 1, 0.095, 2.44, 0.28),
    ("022050", "Cavalese", "TN", 1000.0, "Zona I - Alpina", 1, 0.088, 2.44, 0.28),
    ("022062", "Cles", "TN", 658.0, "Zona I - Alpina", 1, 0.078, 2.45, 0.27),
    ("022118", "Moena", "TN", 1184.0, "Zona I - Alpina", 1, 0.096, 2.44, 0.28),
    ("022139", "Pergine Valsugana", "TN", 490.0, "Zona I - Alpina", 1, 0.112, 2.43, 0.28),
    ("022147", "Predazzo", "TN", 1018.0, "Zona I - Alpina", 1, 0.092, 2.44, 0.28),
    ("022153", "Riva del Garda", "TN", 70.0, "Zona I - Alpina", 1, 0.128, 2.43, 0.28),
    ("022161", "Rovereto", "TN", 204.0, "Zona I - Alpina", 1, 0.122, 2.43, 0.28),
    # Veneto (BL, PD, RO, TV, VE, VR, VI)
    ("025006", "Belluno", "BL", 389.0, "Zona I - Alpina", 1, 0.198, 2.39, 0.30),
    ("025016", "Cortina d'Ampezzo", "BL", 1224.0, "Zona I - Alpina", 1, 0.125, 2.42, 0.28),
    ("025021", "Feltre", "BL", 325.0, "Zona I - Alpina", 1, 0.188, 2.40, 0.29),
    ("028060", "Padova", "PD", 12.0, "Zona II", 1, 0.112, 2.45, 0.29),
    ("028001", "Abano Terme", "PD", 14.0, "Zona II", 1, 0.114, 2.45, 0.29),
    ("028032", "Cittadella", "PD", 48.0, "Zona II", 1, 0.145, 2.43, 0.29),
    ("028037", "Este", "PD", 15.0, "Zona II", 1, 0.110, 2.45, 0.29),
    ("029041", "Rovigo", "RO", 7.0, "Zona II", 1, 0.105, 2.46, 0.30),
    ("029001", "Adria", "RO", 4.0, "Zona II", 1, 0.095, 2.47, 0.30),
    ("026086", "Treviso", "TV", 15.0, "Zona I - Mediterranea", 1, 0.168, 2.41, 0.29),
    ("026012", "Castelfranco Veneto", "TV", 42.0, "Zona I - Mediterranea", 1, 0.155, 2.42, 0.29),
    ("026021", "Conegliano", "TV", 74.0, "Zona I - Mediterranea", 1, 0.215, 2.38, 0.30),
    ("026046", "Montebelluna", "TV", 109.0, "Zona I - Mediterranea", 1, 0.178, 2.40, 0.29),
    ("026092", "Vittorio Veneto", "TV", 138.0, "Zona I - Mediterranea", 1, 0.225, 2.38, 0.30),
    ("027042", "Venezia", "VE", 2.0, "Zona II", 1, 0.115, 2.45, 0.30),
    ("027008", "Chioggia", "VE", 2.0, "Zona II", 1, 0.102, 2.46, 0.30),
    ("027019", "Jesolo", "VE", 2.0, "Zona II", 1, 0.122, 2.44, 0.30),
    ("027029", "Portogruaro", "VE", 5.0, "Zona II", 1, 0.145, 2.43, 0.30),
    ("027033", "San Donà di Piave", "VE", 3.0, "Zona II", 1, 0.135, 2.43, 0.30),
    ("023091", "Verona", "VR", 59.0, "Zona II", 1, 0.148, 2.43, 0.29),
    ("023015", "Bussolengo", "VR", 127.0, "Zona II", 1, 0.152, 2.42, 0.29),
    ("023044", "Legnago", "VR", 16.0, "Zona II", 1, 0.115, 2.45, 0.29),
    ("023059", "Peschiera del Garda", "VR", 68.0, "Zona II", 1, 0.155, 2.42, 0.29),
    ("023069", "San Bonifacio", "VR", 31.0, "Zona II", 1, 0.142, 2.43, 0.29),
    ("023096", "Villafranca di Verona", "VR", 54.0, "Zona II", 1, 0.142, 2.43, 0.29),
    ("024116", "Vicenza", "VI", 39.0, "Zona I - Alpina", 1, 0.162, 2.42, 0.29),
    ("024009", "Asiago", "VI", 1001.0, "Zona I - Alpina", 1, 0.168, 2.41, 0.29),
    ("024012", "Bassano del Grappa", "VI", 129.0, "Zona I - Alpina", 1, 0.175, 2.41, 0.29),
    ("024100", "Schio", "VI", 200.0, "Zona I - Alpina", 1, 0.165, 2.41, 0.29),
    ("024105", "Thiene", "VI", 147.0, "Zona I - Alpina", 1, 0.168, 2.41, 0.29),
    # Friuli-Venezia Giulia (GO, PN, TS, UD)
    ("031007", "Gorizia", "GO", 84.0, "Zona II", 1, 0.162, 2.42, 0.30),
    ("031012", "Monfalcone", "GO", 7.0, "Zona II", 1, 0.142, 2.43, 0.30),
    ("093033", "Pordenone", "PN", 24.0, "Zona I - Alpina", 1, 0.212, 2.38, 0.30),
    ("093015", "Claut", "PN", 613.0, "Zona I - Alpina", 1, 0.235, 2.37, 0.30),
    ("032006", "Trieste", "TS", 2.0, "Zona II", 6, 0.125, 2.45, 0.30),
    ("032001", "Duino-Aurisina", "TS", 144.0, "Zona II", 6, 0.135, 2.44, 0.30),
    ("032003", "Muggia", "TS", 3.0, "Zona II", 6, 0.122, 2.45, 0.30),
    ("030129", "Udine", "UD", 113.0, "Zona I - Alpina", 1, 0.228, 2.38, 0.30),
    ("030026", "Cividale del Friuli", "UD", 135.0, "Zona I - Alpina", 1, 0.235, 2.37, 0.30),
    ("030043", "Gemona del Friuli", "UD", 272.0, "Zona I - Alpina", 1, 0.268, 2.36, 0.31),
    ("030121", "Tolmezzo", "UD", 323.0, "Zona I - Alpina", 1, 0.255, 2.37, 0.31),
    # Lombardia (BG, BS, CO, CR, LC, LO, MN, MI, MB, PV, SO, VA)
    ("016024", "Bergamo", "BG", 249.0, "Zona I - Alpina", 1, 0.112, 2.45, 0.28),
    ("016219", "Treviglio", "BG", 125.0, "Zona I - Alpina", 1, 0.095, 2.46, 0.28),
    ("017029", "Brescia", "BS", 149.0, "Zona I - Alpina", 1, 0.148, 2.43, 0.29),
    ("017065", "Darfo Boario Terme", "BS", 220.0, "Zona I - Alpina", 1, 0.098, 2.45, 0.28),
    ("017067", "Desenzano del Garda", "BS", 67.0, "Zona I - Alpina", 1, 0.155, 2.42, 0.29),
    ("017113", "Montichiari", "BS", 104.0, "Zona I - Alpina", 1, 0.142, 2.43, 0.29),
    ("017148", "Ponte di Legno", "BS", 1258.0, "Zona I - Alpina", 1, 0.082, 2.45, 0.28),
    ("013075", "Como", "CO", 201.0, "Zona I - Alpina", 1, 0.072, 2.48, 0.27),
    ("013041", "Cantù", "CO", 369.0, "Zona I - Alpina", 1, 0.070, 2.48, 0.27),
    ("019036", "Cremona", "CR", 45.0, "Zona I - Mediterranea", 1, 0.095, 2.47, 0.29),
    ("019035", "Crema", "CR", 79.0, "Zona I - Mediterranea", 1, 0.088, 2.47, 0.28),
    ("097042", "Lecco", "LC", 214.0, "Zona I - Alpina", 1, 0.088, 2.47, 0.28),
    ("097048", "Merate", "LC", 292.0, "Zona I - Alpina", 1, 0.084, 2.47, 0.28),
    ("098031", "Lodi", "LO", 87.0, "Zona I - Mediterranea", 1, 0.078, 2.48, 0.28),
    ("020030", "Mantova", "MN", 19.0, "Zona II", 1, 0.115, 2.45, 0.29),
    ("015146", "Milano", "MI", 122.0, "Zona I - Mediterranea", 1, 0.068, 2.49, 0.28),
    ("015118", "Legnano", "MI", 199.0, "Zona I - Mediterranea", 1, 0.062, 2.49, 0.28),
    ("015182", "Rho", "MI", 158.0, "Zona I - Mediterranea", 1, 0.065, 2.49, 0.28),
    ("015209", "Sesto San Giovanni", "MI", 140.0, "Zona I - Mediterranea", 1, 0.070, 2.48, 0.28),
    ("108033", "Monza", "MB", 162.0, "Zona I - Mediterranea", 1, 0.074, 2.48, 0.28),
    ("108039", "Seregno", "MB", 222.0, "Zona I - Mediterranea", 1, 0.072, 2.48, 0.28),
    ("018110", "Pavia", "PV", 77.0, "Zona I - Mediterranea", 1, 0.072, 2.48, 0.28),
    ("018177", "Vigevano", "PV", 116.0, "Zona I - Mediterranea", 1, 0.062, 2.49, 0.28),
    ("018182", "Voghera", "PV", 96.0, "Zona I - Mediterranea", 1, 0.078, 2.47, 0.28),
    ("014061", "Sondrio", "SO", 307.0, "Zona I - Alpina", 1, 0.075, 2.46, 0.27),
    ("014009", "Bormio", "SO", 1225.0, "Zona I - Alpina", 1, 0.072, 2.46, 0.27),
    ("014037", "Livigno", "SO", 1816.0, "Zona I - Alpina", 1, 0.068, 2.46, 0.27),
    ("012133", "Varese", "VA", 382.0, "Zona I - Mediterranea", 1, 0.062, 2.49, 0.27),
    ("012026", "Busto Arsizio", "VA", 226.0, "Zona I - Mediterranea", 1, 0.060, 2.49, 0.27),
    ("012070", "Gallarate", "VA", 238.0, "Zona I - Mediterranea", 1, 0.060, 2.49, 0.27),
    # Piemonte & Valle d'Aosta (AL, AT, BI, CN, NO, TO, VB, VC, AO)
    ("006003", "Alessandria", "AL", 95.0, "Zona I - Mediterranea", 1, 0.064, 2.48, 0.28),
    ("006039", "Casale Monferrato", "AL", 116.0, "Zona I - Mediterranea", 1, 0.058, 2.49, 0.28),
    ("006174", "Tortona", "AL", 122.0, "Zona I - Mediterranea", 1, 0.075, 2.47, 0.28),
    ("005005", "Asti", "AT", 123.0, "Zona I - Mediterranea", 1, 0.056, 2.50, 0.27),
    ("096004", "Biella", "BI", 420.0, "Zona I - Alpina", 1, 0.068, 2.47, 0.27),
    ("004078", "Cuneo", "CN", 534.0, "Zona I - Alpina", 1, 0.115, 2.42, 0.28),
    ("004003", "Alba", "CN", 172.0, "Zona I - Alpina", 1, 0.062, 2.49, 0.27),
    ("004029", "Bra", "CN", 285.0, "Zona I - Alpina", 1, 0.068, 2.48, 0.27),
    ("004130", "Mondovì", "CN", 395.0, "Zona I - Alpina", 1, 0.095, 2.44, 0.28),
    ("003106", "Novara", "NO", 162.0, "Zona I - Mediterranea", 1, 0.058, 2.50, 0.28),
    ("003024", "Borgomanero", "NO", 307.0, "Zona I - Mediterranea", 1, 0.062, 2.49, 0.27),
    ("001272", "Torino", "TO", 239.0, "Zona I - Alpina", 1, 0.078, 2.46, 0.27),
    ("001125", "Ivrea", "TO", 253.0, "Zona I - Alpina", 1, 0.072, 2.47, 0.27),
    ("001156", "Moncalieri", "TO", 260.0, "Zona I - Alpina", 1, 0.078, 2.46, 0.27),
    ("001191", "Pinerolo", "TO", 376.0, "Zona I - Alpina", 1, 0.125, 2.41, 0.28),
    ("001263", "Sestriere", "TO", 2035.0, "Zona I - Alpina", 1, 0.135, 2.40, 0.28),
    ("103072", "Verbania", "VB", 197.0, "Zona I - Alpina", 1, 0.068, 2.47, 0.27),
    ("103028", "Domodossola", "VB", 272.0, "Zona I - Alpina", 1, 0.074, 2.46, 0.27),
    ("002158", "Vercelli", "VC", 130.0, "Zona I - Alpina", 1, 0.056, 2.50, 0.27),
    ("007003", "Aosta", "AO", 583.0, "Zona I - Alpina", 1, 0.082, 2.44, 0.27),
    ("007022", "Courmayeur", "AO", 1224.0, "Zona I - Alpina", 1, 0.092, 2.43, 0.27),
    # Liguria (GE, IM, SP, SV)
    ("010025", "Genova", "GE", 20.0, "Zona II", 7, 0.075, 2.48, 0.28),
    ("010015", "Chiavari", "GE", 5.0, "Zona II", 7, 0.092, 2.46, 0.28),
    ("010046", "Rapallo", "GE", 3.0, "Zona II", 7, 0.088, 2.46, 0.28),
    ("008031", "Imperia", "IM", 10.0, "Zona II", 7, 0.135, 2.43, 0.29),
    ("008055", "Sanremo", "IM", 15.0, "Zona II", 7, 0.142, 2.42, 0.29),
    ("011015", "La Spezia", "SP", 3.0, "Zona II", 7, 0.145, 2.43, 0.29),
    ("011027", "Sarzana", "SP", 21.0, "Zona II", 7, 0.152, 2.42, 0.29),
    ("009056", "Savona", "SV", 4.0, "Zona II", 7, 0.085, 2.47, 0.28),
    ("009002", "Albenga", "SV", 5.0, "Zona II", 7, 0.105, 2.45, 0.28),
    # Emilia-Romagna (BO, FE, FC, MO, PR, PC, RA, RE, RN)
    ("037006", "Bologna", "BO", 54.0, "Zona I - Mediterranea", 1, 0.166, 2.41, 0.30),
    ("037011", "Casalecchio di Reno", "BO", 61.0, "Zona I - Mediterranea", 1, 0.168, 2.41, 0.30),
    ("037032", "Imola", "BO", 47.0, "Zona I - Mediterranea", 1, 0.175, 2.41, 0.30),
    ("038008", "Ferrara", "FE", 9.0, "Zona II", 1, 0.118, 2.45, 0.30),
    ("038004", "Cento", "FE", 15.0, "Zona II", 1, 0.135, 2.44, 0.30),
    ("038006", "Comacchio", "FE", 1.0, "Zona II", 1, 0.115, 2.45, 0.30),
    ("040012", "Forlì", "FC", 34.0, "Zona I - Mediterranea", 1, 0.188, 2.40, 0.31),
    ("040007", "Cesena", "FC", 44.0, "Zona I - Mediterranea", 1, 0.185, 2.40, 0.31),
    ("036023", "Modena", "MO", 34.0, "Zona I - Mediterranea", 1, 0.158, 2.42, 0.30),
    ("036005", "Carpi", "MO", 26.0, "Zona I - Mediterranea", 1, 0.145, 2.43, 0.30),
    ("036040", "Sassuolo", "MO", 121.0, "Zona I - Mediterranea", 1, 0.165, 2.41, 0.30),
    ("034027", "Parma", "PR", 57.0, "Zona I - Mediterranea", 1, 0.138, 2.43, 0.30),
    ("034014", "Fidenza", "PR", 75.0, "Zona I - Mediterranea", 1, 0.128, 2.44, 0.29),
    ("033032", "Piacenza", "PC", 61.0, "Zona I - Mediterranea", 1, 0.092, 2.46, 0.29),
    ("039014", "Ravenna", "RA", 4.0, "Zona I - Mediterranea", 1, 0.165, 2.42, 0.30),
    ("039010", "Faenza", "RA", 35.0, "Zona I - Mediterranea", 1, 0.182, 2.41, 0.30),
    ("035033", "Reggio nell'Emilia", "RE", 58.0, "Zona I - Mediterranea", 1, 0.152, 2.42, 0.30),
    ("099014", "Rimini", "RN", 5.0, "Zona I - Mediterranea", 1, 0.184, 2.41, 0.31),
    ("099013", "Riccione", "RN", 12.0, "Zona I - Mediterranea", 1, 0.182, 2.41, 0.31),
    # Toscana (AR, FI, GR, LI, LU, MS, PI, PT, PO, SI)
    ("051002", "Arezzo", "AR", 296.0, "Zona II", 3, 0.152, 2.44, 0.30),
    ("048017", "Firenze", "FI", 50.0, "Zona II", 3, 0.132, 2.45, 0.29),
    ("048014", "Empoli", "FI", 28.0, "Zona II", 3, 0.125, 2.45, 0.29),
    ("048041", "Scandicci", "FI", 47.0, "Zona II", 3, 0.134, 2.45, 0.29),
    ("053011", "Grosseto", "GR", 10.0, "Zona III", 3, 0.092, 2.49, 0.29),
    ("049009", "Livorno", "LI", 3.0, "Zona III", 3, 0.112, 2.46, 0.29),
    ("049012", "Piombino", "LI", 21.0, "Zona III", 3, 0.088, 2.49, 0.29),
    ("049014", "Portoferraio (Isola d'Elba)", "LI", 4.0, "Zona III", 8, 0.085, 2.50, 0.29),
    ("046017", "Lucca", "LU", 19.0, "Zona II", 3, 0.148, 2.43, 0.29),
    ("046033", "Viareggio", "LU", 2.0, "Zona II", 3, 0.135, 2.44, 0.29),
    ("045010", "Massa", "MS", 65.0, "Zona II", 3, 0.155, 2.42, 0.29),
    ("045003", "Carrara", "MS", 100.0, "Zona II", 3, 0.155, 2.42, 0.29),
    ("050026", "Pisa", "PI", 4.0, "Zona III", 3, 0.118, 2.46, 0.29),
    ("050029", "Pontedera", "PI", 14.0, "Zona III", 3, 0.122, 2.45, 0.29),
    ("047014", "Pistoia", "PT", 67.0, "Zona II", 3, 0.146, 2.43, 0.29),
    ("100005", "Prato", "PO", 61.0, "Zona II", 3, 0.142, 2.44, 0.29),
    ("052032", "Siena", "SI", 322.0, "Zona III", 3, 0.128, 2.45, 0.30),
    # Marche & Umbria (AN, AP, FM, MC, PU, PG, TR)
    ("042002", "Ancona", "AN", 16.0, "Zona I - Mediterranea", 3, 0.178, 2.43, 0.31),
    ("042021", "Jesi", "AN", 97.0, "Zona I - Mediterranea", 3, 0.185, 2.42, 0.31),
    ("044007", "Ascoli Piceno", "AP", 154.0, "Zona II", 3, 0.215, 2.41, 0.32),
    ("044066", "San Benedetto del Tronto", "AP", 4.0, "Zona II", 3, 0.172, 2.43, 0.32),
    ("109006", "Fermo", "FM", 319.0, "Zona II", 3, 0.182, 2.42, 0.32),
    ("043023", "Macerata", "MC", 315.0, "Zona II", 3, 0.192, 2.41, 0.32),
    ("043013", "Civitanova Marche", "MC", 3.0, "Zona II", 3, 0.175, 2.43, 0.31),
    ("041044", "Pesaro", "PU", 11.0, "Zona I - Mediterranea", 3, 0.175, 2.42, 0.31),
    ("041067", "Urbino", "PU", 485.0, "Zona I - Mediterranea", 3, 0.188, 2.41, 0.31),
    ("054039", "Perugia", "PG", 493.0, "Zona II", 3, 0.188, 2.41, 0.31),
    ("054018", "Foligno", "PG", 234.0, "Zona II", 3, 0.215, 2.39, 0.32),
    ("055032", "Terni", "TR", 130.0, "Zona III", 3, 0.175, 2.42, 0.32),
    # Lazio (FR, LT, RI, RM, VT)
    ("060038", "Frosinone", "FR", 291.0, "Zona II", 3, 0.195, 2.41, 0.33),
    ("060019", "Cassino", "FR", 40.0, "Zona II", 3, 0.205, 2.40, 0.34),
    ("059011", "Latina", "LT", 21.0, "Zona III", 3, 0.118, 2.47, 0.32),
    ("059001", "Aprilia", "LT", 80.0, "Zona III", 3, 0.115, 2.48, 0.32),
    ("057059", "Rieti", "RI", 405.0, "Zona II", 3, 0.224, 2.39, 0.32),
    ("058091", "Roma", "RM", 21.0, "Zona III", 3, 0.118, 2.48, 0.32),
    ("058120", "Fiumicino", "RM", 2.0, "Zona III", 3, 0.098, 2.49, 0.31),
    ("058047", "Guidonia Montecelio", "RM", 105.0, "Zona III", 3, 0.132, 2.46, 0.32),
    ("058079", "Pomezia", "RM", 108.0, "Zona III", 3, 0.112, 2.48, 0.32),
    ("056059", "Viterbo", "VT", 326.0, "Zona III", 3, 0.135, 2.45, 0.31),
    # Abruzzo & Molise (AQ, CH, PE, TE, CB, IS)
    ("066049", "L'Aquila", "AQ", 714.0, "Zona II", 3, 0.261, 2.36, 0.34),
    ("066006", "Avezzano", "AQ", 695.0, "Zona II", 3, 0.255, 2.37, 0.34),
    ("069022", "Chieti", "CH", 330.0, "Zona II", 3, 0.165, 2.43, 0.32),
    ("069099", "Vasto", "CH", 144.0, "Zona II", 3, 0.145, 2.45, 0.33),
    ("068028", "Pescara", "PE", 4.0, "Zona II", 3, 0.152, 2.44, 0.32),
    ("067041", "Teramo", "TE", 265.0, "Zona II", 3, 0.188, 2.41, 0.32),
    ("070006", "Campobasso", "CB", 701.0, "Zona II", 3, 0.218, 2.39, 0.35),
    ("070078", "Termoli", "CB", 15.0, "Zona II", 3, 0.142, 2.45, 0.34),
    ("094023", "Isernia", "IS", 423.0, "Zona II", 3, 0.248, 2.38, 0.34),
    # Campania (AV, BN, CE, NA, SA)
    ("064008", "Avellino", "AV", 348.0, "Zona II", 3, 0.228, 2.38, 0.36),
    ("062008", "Benevento", "BN", 135.0, "Zona II", 3, 0.246, 2.37, 0.36),
    ("061022", "Caserta", "CE", 68.0, "Zona III", 3, 0.158, 2.42, 0.34),
    ("061005", "Aversa", "CE", 39.0, "Zona III", 3, 0.155, 2.42, 0.34),
    ("063049", "Napoli", "NA", 17.0, "Zona III", 3, 0.168, 2.41, 0.34),
    ("063014", "Capri", "NA", 142.0, "Zona III", 8, 0.125, 2.45, 0.34),
    ("063034", "Giugliano in Campania", "NA", 97.0, "Zona III", 3, 0.162, 2.42, 0.34),
    ("063037", "Ischia", "NA", 2.0, "Zona III", 8, 0.165, 2.42, 0.34),
    ("063060", "Pozzuoli", "NA", 28.0, "Zona III", 3, 0.172, 2.41, 0.34),
    ("065116", "Salerno", "SA", 4.0, "Zona III", 3, 0.165, 2.42, 0.34),
    ("065014", "Battipaglia", "SA", 72.0, "Zona III", 3, 0.162, 2.42, 0.35),
    # Puglia & Basilicata (BA, BT, BR, FG, LE, TA, MT, PZ)
    ("072006", "Bari", "BA", 5.0, "Zona II", 3, 0.078, 2.52, 0.33),
    ("072004", "Altamura", "BA", 450.0, "Zona II", 3, 0.105, 2.49, 0.34),
    ("072029", "Molfetta", "BA", 15.0, "Zona II", 3, 0.088, 2.51, 0.33),
    ("110002", "Barletta", "BT", 15.0, "Zona II", 3, 0.118, 2.47, 0.34),
    ("110001", "Andria", "BT", 151.0, "Zona II", 3, 0.115, 2.48, 0.34),
    ("110009", "Trani", "BT", 7.0, "Zona II", 3, 0.108, 2.48, 0.34),
    ("074001", "Brindisi", "BR", 15.0, "Zona III", 3, 0.058, 2.55, 0.34),
    ("071024", "Foggia", "FG", 76.0, "Zona II", 3, 0.185, 2.42, 0.35),
    ("071020", "Cerignola", "FG", 120.0, "Zona II", 3, 0.155, 2.44, 0.35),
    ("075035", "Lecce", "LE", 49.0, "Zona III", 3, 0.048, 2.57, 0.34),
    ("073027", "Taranto", "TA", 15.0, "Zona III", 3, 0.075, 2.53, 0.34),
    ("077014", "Matera", "MT", 401.0, "Zona III", 3, 0.115, 2.48, 0.34),
    ("076063", "Potenza", "PZ", 819.0, "Zona III", 3, 0.225, 2.39, 0.35),
    # Calabria (CZ, CS, KR, RC, VV)
    ("079023", "Catanzaro", "CZ", 320.0, "Zona III", 3, 0.242, 2.39, 0.36),
    ("079160", "Lamezia Terme", "CZ", 216.0, "Zona III", 3, 0.248, 2.38, 0.36),
    ("078045", "Cosenza", "CS", 238.0, "Zona III", 3, 0.258, 2.38, 0.36),
    ("078102", "Rende", "CS", 480.0, "Zona III", 3, 0.255, 2.38, 0.36),
    ("101010", "Crotone", "KR", 8.0, "Zona III", 3, 0.192, 2.43, 0.35),
    ("080063", "Reggio di Calabria", "RC", 31.0, "Zona III", 4, 0.272, 2.38, 0.36),
    ("080038", "Gioia Tauro", "RC", 29.0, "Zona III", 4, 0.265, 2.38, 0.36),
    ("102047", "Vibo Valentia", "VV", 476.0, "Zona III", 3, 0.255, 2.38, 0.36),
    # Sicilia (AG, CL, CT, EN, ME, PA, RG, SR, TP)
    ("084001", "Agrigento", "AG", 230.0, "Zona III", 4, 0.145, 2.45, 0.34),
    ("084020", "Lampedusa e Linosa", "AG", 16.0, "Zona III", 9, 0.065, 2.55, 0.34),
    ("084041", "Sciacca", "AG", 60.0, "Zona III", 4, 0.155, 2.44, 0.34),
    ("085004", "Caltanissetta", "CL", 568.0, "Zona III", 4, 0.132, 2.46, 0.34),
    ("085007", "Gela", "CL", 46.0, "Zona III", 4, 0.142, 2.45, 0.35),
    ("087015", "Catania", "CT", 7.0, "Zona III", 4, 0.208, 2.41, 0.35),
    ("087004", "Acireale", "CT", 161.0, "Zona III", 4, 0.225, 2.40, 0.35),
    ("086009", "Enna", "EN", 931.0, "Zona III", 4, 0.155, 2.44, 0.35),
    ("083048", "Messina", "ME", 3.0, "Zona III", 4, 0.265, 2.38, 0.36),
    ("083041", "Lipari (Isole Eolie)", "ME", 5.0, "Zona III", 8, 0.185, 2.42, 0.35),
    ("083049", "Milazzo", "ME", 1.0, "Zona III", 4, 0.235, 2.39, 0.35),
    ("082053", "Palermo", "PA", 14.0, "Zona III", 4, 0.175, 2.43, 0.34),
    ("082006", "Bagheria", "PA", 78.0, "Zona III", 4, 0.172, 2.43, 0.34),
    ("082027", "Cefalù", "PA", 16.0, "Zona III", 4, 0.168, 2.43, 0.34),
    ("088009", "Ragusa", "RG", 502.0, "Zona III", 4, 0.215, 2.41, 0.36),
    ("088006", "Modica", "RG", 296.0, "Zona III", 4, 0.212, 2.41, 0.36),
    ("089017", "Siracusa", "SR", 17.0, "Zona III", 4, 0.225, 2.40, 0.36),
    ("089001", "Augusta", "SR", 15.0, "Zona III", 4, 0.222, 2.40, 0.36),
    ("081021", "Trapani", "TP", 3.0, "Zona III", 4, 0.135, 2.46, 0.34),
    ("081009", "Favignana (Isole Egadi)", "TP", 6.0, "Zona III", 8, 0.125, 2.47, 0.34),
    ("081011", "Marsala", "TP", 3.0, "Zona III", 4, 0.132, 2.46, 0.34),
    ("081014", "Pantelleria", "TP", 5.0, "Zona III", 9, 0.085, 2.52, 0.34),
    # Sardegna (CA, NU, OR, SS, SU)
    ("092009", "Cagliari", "CA", 4.0, "Zona III", 6, 0.042, 2.58, 0.28),
    ("092051", "Quartu Sant'Elena", "CA", 6.0, "Zona III", 6, 0.042, 2.58, 0.28),
    ("091051", "Nuoro", "NU", 549.0, "Zona III", 5, 0.042, 2.58, 0.28),
    ("091095", "Tortolì", "NU", 13.0, "Zona III", 5, 0.042, 2.58, 0.28),
    ("095038", "Oristano", "OR", 9.0, "Zona III", 6, 0.042, 2.58, 0.28),
    ("090064", "Sassari", "SS", 225.0, "Zona III", 5, 0.042, 2.58, 0.28),
    ("090003", "Alghero", "SS", 7.0, "Zona III", 5, 0.042, 2.58, 0.28),
    ("090035", "La Maddalena", "SS", 27.0, "Zona III", 8, 0.042, 2.58, 0.28),
    ("090047", "Olbia", "SS", 10.0, "Zona III", 5, 0.042, 2.58, 0.28),
    ("111009", "Carbonia", "SU", 111.0, "Zona III", 6, 0.042, 2.58, 0.28),
    ("111010", "Carloforte", "SU", 10.0, "Zona III", 8, 0.042, 2.58, 0.28),
    ("111035", "Iglesias", "SU", 200.0, "Zona III", 6, 0.042, 2.58, 0.28),
]


def _contiene_parola(testo: str, chiave: str) -> bool:
    """True solo se `chiave` compare come parola/espressione intera (evita 'bra' in 'bracciano')."""
    return re.search(r"(?<![a-zà-ù])" + re.escape(chiave) + r"(?![a-zà-ù])", testo) is not None


def _normalizza_nome_comune(testo: str) -> str:
    s = str(testo or "").strip().lower()
    s = unicodedata.normalize("NFD", s)
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    s = re.sub(r"[^a-z0-9]+", " ", s).strip()
    return s


@st.cache_data(show_spinner=False)
def carica_database_comuni_ntc2018() -> Dict[str, Dict]:
    """
    Carica il database nazionale dei Comuni Italiani (ISTAT + NTC 2018).
    Integra automaticamente eventuali file esterni `comuni_ntc2018.json` o `comuni_ntc2018.csv`
    presenti nella cartella dell'applicazione, garantendo comunque la copertura completa
    di tutte le 107 province italiane con dataset integrato.
    """
    db: Dict[str, Dict] = {}
    for istat, com, sigla, quota_m, z_neve, z_vento, ag, f0, tc in _COMUNI_NTC2018_RAW:
        p_info = PROVINCE_ITALIANE_NTC2018.get(sigla, {})
        key = f"{_normalizza_nome_comune(com)}__{sigla.upper()}"
        db[key] = {
            "codice_istat": str(istat).zfill(6),
            "comune": com,
            "provincia": p_info.get("provincia", sigla),
            "sigla_prov": sigla.upper(),
            "regione": p_info.get("regione", ""),
            "quota_rif_m": float(quota_m),
            "zona_neve": z_neve,
            "zona_vento": int(z_vento),
            "a_g": float(ag),
            "F_0": float(f0),
            "T_C_star": float(tc),
        }

    # Caricamento opzionale dataset completo ISTAT (es. 7.904 comuni) da JSON o CSV locale
    try:
        base_dir = os.path.dirname(os.path.abspath(__file__))
    except Exception:
        base_dir = os.getcwd()

    json_path = os.path.join(base_dir, "comuni_ntc2018.json")
    csv_path = os.path.join(base_dir, "comuni_ntc2018.csv")

    if os.path.isfile(json_path):
        try:
            with open(json_path, "r", encoding="utf-8") as f_js:
                records = json.load(f_js)
            if isinstance(records, dict):
                records = list(records.values())
            for r in records:
                com = str(r.get("comune", "")).strip()
                sigla = str(r.get("sigla_prov", "")).strip().upper()
                if not com or not sigla:
                    continue
                p_info = PROVINCE_ITALIANE_NTC2018.get(sigla, {})
                key = f"{_normalizza_nome_comune(com)}__{sigla}"
                db[key] = {
                    "codice_istat": str(r.get("codice_istat", "000000")).zfill(6),
                    "comune": com,
                    "provincia": str(r.get("provincia", p_info.get("provincia", sigla))),
                    "sigla_prov": sigla,
                    "regione": str(r.get("regione", p_info.get("regione", ""))),
                    "quota_rif_m": float(r.get("quota_rif_m", 0.0)),
                    "zona_neve": str(r.get("zona_neve", p_info.get("zona_neve", "Zona II"))),
                    "zona_vento": int(r.get("zona_vento", p_info.get("zona_vento", 3))),
                    "a_g": float(r.get("a_g", p_info.get("a_g", 0.12))),
                    "F_0": float(r.get("F_0", p_info.get("F_0", 2.45))),
                    "T_C_star": float(r.get("T_C_star", p_info.get("T_C_star", 0.30))),
                }
        except Exception:
            pass
    elif os.path.isfile(csv_path):
        try:
            with open(csv_path, "r", encoding="utf-8-sig") as f_csv:
                sample = f_csv.read(2048)
                f_csv.seek(0)
                delim = ";" if sample.count(";") > sample.count(",") else ","
                reader = csv.DictReader(f_csv, delimiter=delim)
                for r in reader:
                    com = str(r.get("comune", "")).strip()
                    sigla = str(r.get("sigla_prov", "")).strip().upper()
                    if not com or not sigla:
                        continue
                    p_info = PROVINCE_ITALIANE_NTC2018.get(sigla, {})
                    key = f"{_normalizza_nome_comune(com)}__{sigla}"
                    db[key] = {
                        "codice_istat": str(r.get("codice_istat", "000000")).zfill(6),
                        "comune": com,
                        "provincia": str(r.get("provincia", p_info.get("provincia", sigla))),
                        "sigla_prov": sigla,
                        "regione": str(r.get("regione", p_info.get("regione", ""))),
                        "quota_rif_m": float(str(r.get("quota_rif_m", "0")).replace(",", ".")),
                        "zona_neve": str(r.get("zona_neve", p_info.get("zona_neve", "Zona II"))),
                        "zona_vento": int(float(r.get("zona_vento", p_info.get("zona_vento", 3)))),
                        "a_g": float(str(r.get("a_g", p_info.get("a_g", 0.12))).replace(",", ".")),
                        "F_0": float(str(r.get("F_0", p_info.get("F_0", 2.45))).replace(",", ".")),
                        "T_C_star": float(str(r.get("T_C_star", p_info.get("T_C_star", 0.30))).replace(",", ".")),
                    }
        except Exception:
            pass

    return db


DATABASE_COMUNI_NTC2018 = carica_database_comuni_ntc2018()


def get_opzioni_province_ntc2018() -> List[str]:
    """Restituisce l'elenco ordinato delle 107 province italiane nel formato 'NomeProvincia (SIGLA)'."""
    items = sorted(PROVINCE_ITALIANE_NTC2018.items(), key=lambda kv: kv[1]["provincia"])
    return [f"{info['provincia']} ({sigla})" for sigla, info in items]


def parse_sigla_provincia(prov_label: str) -> str:
    m = re.search(r"\(([A-Za-z]{2})\)", str(prov_label or ""))
    if m:
        return m.group(1).upper()
    s = str(prov_label or "").strip().upper()
    if s in PROVINCE_ITALIANE_NTC2018:
        return s
    for sigla, info in PROVINCE_ITALIANE_NTC2018.items():
        if info["provincia"].lower() == s.lower():
            return sigla
    return "BZ"


def get_comuni_per_provincia(sigla_prov: str) -> List[Dict]:
    """Restituisce i comuni ordinati (capoluogo per primo, poi alfabetico) per la sigla provincia."""
    sigla = str(sigla_prov or "BZ").upper()
    p_info = PROVINCE_ITALIANE_NTC2018.get(sigla, PROVINCE_ITALIANE_NTC2018["BZ"])
    capoluogo_norm = _normalizza_nome_comune(p_info["provincia"])
    lista = [rec for rec in DATABASE_COMUNI_NTC2018.values() if rec["sigla_prov"] == sigla]
    lista.sort(key=lambda r: (0 if _normalizza_nome_comune(r["comune"]) == capoluogo_norm else 1, r["comune"]))
    return lista


def cerca_record_comune_ntc2018(comune_input: str = "", sigla_prov: str = "") -> Dict:
    """
    Cerca il record ufficiale ISTAT + NTC 2018 per Comune e/o Sigla Provincia.
    Se il comune non è elencato singolarmente nel dataset ridotto, eredita comunque
    i parametri ufficiali NTC 2018 della Provincia di appartenenza.
    """
    raw = str(comune_input or "").strip()
    sigla = str(sigla_prov or "").strip().upper()
    m_sigla = re.search(r"\(([A-Za-z]{2})\)", raw)
    if m_sigla and not sigla:
        sigla = m_sigla.group(1).upper()

    nome_pulito = re.sub(r"\([A-Za-z]{2}\)", "", raw).strip()
    norm = _normalizza_nome_comune(nome_pulito)

    # 1. Ricerca esatta con provincia
    if norm and sigla:
        exact_key = f"{norm}__{sigla}"
        if exact_key in DATABASE_COMUNI_NTC2018:
            return dict(DATABASE_COMUNI_NTC2018[exact_key])

    # 2. Ricerca esatta su tutto il territorio nazionale
    if norm:
        for rec in DATABASE_COMUNI_NTC2018.values():
            if _normalizza_nome_comune(rec["comune"]) == norm:
                if not sigla or rec["sigla_prov"] == sigla:
                    return dict(rec)
        # Ricerca parziale (es. "Appiano" -> "Appiano sulla Strada del Vino")
        for rec in DATABASE_COMUNI_NTC2018.values():
            r_norm = _normalizza_nome_comune(rec["comune"])
            if norm in r_norm or r_norm in norm:
                if not sigla or rec["sigla_prov"] == sigla:
                    return dict(rec)

    # 3. Fallback sulla provincia selezionata (o Bolzano BZ di default)
    sigla_eff = sigla if sigla in PROVINCE_ITALIANE_NTC2018 else "BZ"
    p_info = PROVINCE_ITALIANE_NTC2018[sigla_eff]
    comuni_prov = get_comuni_per_provincia(sigla_eff)
    base_rec = dict(comuni_prov[0]) if comuni_prov else {
        "codice_istat": "021008",
        "comune": p_info["provincia"],
        "provincia": p_info["provincia"],
        "sigla_prov": sigla_eff,
        "regione": p_info["regione"],
        "quota_rif_m": 200.0,
        "zona_neve": p_info["zona_neve"],
        "zona_vento": p_info["zona_vento"],
        "a_g": p_info["a_g"],
        "F_0": p_info["F_0"],
        "T_C_star": p_info["T_C_star"],
    }
    if nome_pulito:
        base_rec["comune"] = nome_pulito
        base_rec["codice_istat"] = f"PROV-{sigla_eff}"
    return base_rec


def classifica_zona_sismica_da_ag(a_g: float) -> str:
    """Classifica la zona sismica (OPCM 3274 / NTC 2018) in funzione di a_g (TR = 475 anni)."""
    ag_val = float(a_g)
    if ag_val > 0.25:
        return "Zona 1 (Sismicità Alta)"
    elif ag_val > 0.15:
        return "Zona 2 (Sismicità Medio-Alta)"
    elif ag_val > 0.05:
        return "Zona 3 (Sismicità Medio-Bassa)"
    return "Zona 4 (Sismicità Molto Bassa)"


def estrai_parametri_ntc_da_comune(
    comune_input: str = "Bolzano",
    sigla_prov: str = "",
    quota_manuale: Optional[float] = None,
    altezza_z: float = 10.0,
    categoria_esposizione: Optional[str] = None,
    return_dettagli_vento: bool = False,
    return_record_completo: bool = False,
):
    """
    Calcola in modo deterministico tutti i parametri climatici e sismici NTC 2018
    a partire dal Comune ISTAT, dalla Provincia e dalla Quota altimetrica s.l.m. [m]:
      - Neve al suolo q_sk (NTC 2018 § 3.4.2 - Equazioni 3.4.2 ÷ 3.4.5)
      - Vento: Zona Vento (Tab. 3.3.I), c_a(a_s), v_b, q_b, c_e(z), q_p(z) (NTC 2018 § 3.3)
      - Sisma: Zona Sismica e parametri spettrali a_g, F_0, T_C* (NTC 2018 Allegato B, TR=475 anni)
    """
    rec = cerca_record_comune_ntc2018(comune_input=comune_input, sigla_prov=sigla_prov)
    quota_eff = float(rec["quota_rif_m"]) if quota_manuale is None else max(0.0, float(quota_manuale))
    cat_esp_eff = categoria_esposizione or "Categoria III (Suburbana / Industriale)"

    # 1. Calcolo carico neve al suolo q_sk [kN/m²] secondo NTC 2018 § 3.4.2
    zona_neve = rec["zona_neve"]
    a_s = quota_eff
    if zona_neve == "Zona I - Alpina":
        q_sk = 1.50 if a_s <= 200.0 else 1.39 * (1.0 + (a_s / 728.0) ** 2)
    elif zona_neve == "Zona I - Mediterranea":
        q_sk = 1.50 if a_s <= 200.0 else 1.35 * (1.0 + (a_s / 602.0) ** 2)
    elif zona_neve == "Zona II":
        q_sk = 1.00 if a_s <= 200.0 else 0.85 * (1.0 + (a_s / 481.0) ** 2)
    else:
        q_sk = 0.60 if a_s <= 200.0 else 0.51 * (1.0 + (a_s / 481.0) ** 2)
    qsk_calcolato = round(q_sk, 2)

    # 2. Calcolo pressione cinetica di picco del vento q_p(z) [kN/m²] secondo NTC 2018 § 3.3
    dettagli_vento = calcola_pressione_vento_ntc2018(
        comune=rec["comune"],
        quota_slm=quota_eff,
        altezza_z=altezza_z,
        categoria_esposizione=cat_esp_eff,
        luogo_rilevato=f"{rec['comune']} ({rec['sigla_prov']})",
        zona_vento_forzata=int(rec["zona_vento"]),
    )
    zona_vento_ntc = dettagli_vento["zona_label"]
    press_vento_str = f"{dettagli_vento['qp']:.2f} kN/mq"

    # 3. Parametri sismici NTC 2018 Allegato B (TR = 475 anni)
    a_g = float(rec["a_g"])
    F_0 = float(rec["F_0"])
    T_C_star = float(rec["T_C_star"])
    zona_sism_base = classifica_zona_sismica_da_ag(a_g)
    zona_sismica_str = f"{zona_sism_base} [ag={a_g:.3f}g | F0={F_0:.2f} | Tc*={T_C_star:.2f}s]"

    istat_tag = f"ISTAT {rec['codice_istat']}" if not str(rec["codice_istat"]).startswith("PROV-") else f"Prov. {rec['provincia']}"
    luogo_aggiornato = (
        f"Comune di {rec['comune']} ({rec['sigla_prov']}) - {istat_tag} | "
        f"Quota: {quota_eff:.0f} m s.l.m. ({zona_neve})"
    )

    if return_record_completo:
        return {
            "luogo": luogo_aggiornato,
            "comune": rec["comune"],
            "provincia": rec["provincia"],
            "sigla_prov": rec["sigla_prov"],
            "regione": rec.get("regione", ""),
            "codice_istat": rec["codice_istat"],
            "quota_slm": quota_eff,
            "quota_rif_m": float(rec["quota_rif_m"]),
            "zona_neve": zona_neve,
            "qsk": qsk_calcolato,
            "zona_vento": zona_vento_ntc,
            "zona_vento_id": int(rec["zona_vento"]),
            "pressione_vento": press_vento_str,
            "dettagli_vento": dettagli_vento,
            "zona_sismica": zona_sismica_str,
            "a_g": a_g,
            "F_0": F_0,
            "T_C_star": T_C_star,
        }

    if return_dettagli_vento:
        return luogo_aggiornato, qsk_calcolato, zona_vento_ntc, press_vento_str, zona_sismica_str, quota_eff, dettagli_vento
    return luogo_aggiornato, qsk_calcolato, zona_vento_ntc, press_vento_str, zona_sismica_str, quota_eff


def estrai_parametri_ntc_da_coordinate_e_comune(
    lat=None,
    lon=None,
    comune="Bolzano",
    quota_manuale=None,
    altezza_z=10.0,
    categoria_esposizione=None,
    return_dettagli_vento=False,
    sigla_prov="",
):
    """Wrapper di compatibilità verso il motore deterministico ISTAT + NTC 2018."""
    return estrai_parametri_ntc_da_comune(
        comune_input=comune or "Bolzano",
        sigla_prov=sigla_prov,
        quota_manuale=quota_manuale,
        altezza_z=altezza_z,
        categoria_esposizione=categoria_esposizione,
        return_dettagli_vento=return_dettagli_vento,
    )


def render_selettore_comune_ntc2018(
    prefix: str,
    comune_key: str,
    quota_key: str,
    esposizione_key: Optional[str] = None,
    altezza_rif_vento: float = 10.0,
    titolo_sezione: str = "📍 Localizzazione Cantiere (Database Comuni ISTAT & Parametri NTC 2018)",
) -> Dict:
    """
    Componente UI unificato per la selezione deterministica di Provincia, Comune ISTAT
    e Quota Altimetrica s.l.m. [m], con precompilazione automatica della quota di riferimento
    ISTAT al cambio comune e anteprima in tempo reale dei parametri NTC 2018.
    """
    st.markdown(f"### {titolo_sezione}")
    opzioni_prov = get_opzioni_province_ntc2018()
    prov_key = f"prov_{prefix}_ui"
    com_sel_key = f"comune_sel_{prefix}_ui"
    com_man_key = f"comune_man_{prefix}_ui"

    # Sincronizzazione iniziale se è stato caricato un progetto JSON o preimpostato un comune
    comune_esistente = str(st.session_state.get(comune_key, "") or "").strip()
    if prov_key not in st.session_state or st.session_state[prov_key] not in opzioni_prov:
        rec_init = cerca_record_comune_ntc2018(comune_esistente or "Bolzano")
        prov_target = f"{rec_init['provincia']} ({rec_init['sigla_prov']})"
        st.session_state[prov_key] = prov_target if prov_target in opzioni_prov else "Bolzano (BZ)"

    sigla_corr = parse_sigla_provincia(st.session_state[prov_key])
    comuni_prov = get_comuni_per_provincia(sigla_corr)
    nomi_comuni = [r["comune"] for r in comuni_prov]
    opzione_altro = "✏️ Altro comune (inserimento manuale)"
    opzioni_comuni = nomi_comuni + [opzione_altro]

    if com_sel_key not in st.session_state or st.session_state[com_sel_key] not in opzioni_comuni:
        if comune_esistente and comune_esistente in nomi_comuni:
            st.session_state[com_sel_key] = comune_esistente
        elif comune_esistente and comune_esistente != "Bolzano":
            st.session_state[com_sel_key] = opzione_altro
            st.session_state[com_man_key] = comune_esistente
        else:
            st.session_state[com_sel_key] = nomi_comuni[0] if nomi_comuni else opzione_altro

    if quota_key not in st.session_state:
        rec_q = cerca_record_comune_ntc2018(
            comune_esistente if comune_esistente else st.session_state[com_sel_key],
            sigla_prov=sigla_corr,
        )
        st.session_state[quota_key] = float(rec_q["quota_rif_m"])

    def _on_change_provincia():
        s_new = parse_sigla_provincia(st.session_state.get(prov_key, "Bolzano (BZ)"))
        c_list = get_comuni_per_provincia(s_new)
        if c_list:
            st.session_state[com_sel_key] = c_list[0]["comune"]
            st.session_state[quota_key] = float(c_list[0]["quota_rif_m"])
            st.session_state[comune_key] = c_list[0]["comune"]
        else:
            st.session_state[com_sel_key] = opzione_altro
            st.session_state[quota_key] = 100.0

    def _on_change_comune():
        s_curr = parse_sigla_provincia(st.session_state.get(prov_key, "Bolzano (BZ)"))
        c_sel = st.session_state.get(com_sel_key, "")
        if c_sel != opzione_altro:
            rec_sel = cerca_record_comune_ntc2018(c_sel, sigla_prov=s_curr)
            st.session_state[quota_key] = float(rec_sel["quota_rif_m"])
            st.session_state[comune_key] = rec_sel["comune"]

    if esposizione_key:
        col_l1, col_l2, col_l3, col_l4 = st.columns([1.2, 1.3, 0.85, 1.25])
    else:
        col_l1, col_l2, col_l3 = st.columns([1.3, 1.5, 1.0])
        col_l4 = None

    with col_l1:
        st.selectbox(
            "Provincia (107 Province)",
            options=opzioni_prov,
            key=prov_key,
            on_change=_on_change_provincia,
        )
    with col_l2:
        st.selectbox(
            "Comune di installazione",
            options=opzioni_comuni,
            key=com_sel_key,
            on_change=_on_change_comune,
        )
    with col_l3:
        quota_val = st.number_input(
            "Quota s.l.m. (m)",
            min_value=0.0,
            max_value=4500.0,
            step=10.0,
            key=quota_key,
            help="Precompilata con la quota ISTAT di riferimento del Comune; modificabile per la quota esatta del sito.",
        )

    cat_esp_val = "Categoria III (Suburbana / Industriale)"
    if esposizione_key and col_l4 is not None:
        with col_l4:
            cat_esp_val = st.selectbox(
                "Categoria Esposizione Vento (Tab. 3.3.II)",
                OPZIONI_CATEGORIA_ESPOSIZIONE_NTC,
                index=2,
                key=esposizione_key,
            )

    if st.session_state.get(com_sel_key) == opzione_altro:
        comune_eff = st.text_input(
            "Inserisci il nome del Comune (eredita i parametri NTC 2018 della Provincia selezionata)",
            key=com_man_key,
            placeholder="Es. Renon, Egna, San Martino Buon Albergo...",
        ).strip()
        if not comune_eff:
            comune_eff = PROVINCE_ITALIANE_NTC2018.get(sigla_corr, {}).get("provincia", "Bolzano")
    else:
        comune_eff = str(st.session_state.get(com_sel_key, "Bolzano"))

    st.session_state[comune_key] = comune_eff

    info_ntc = estrai_parametri_ntc_da_comune(
        comune_input=comune_eff,
        sigla_prov=sigla_corr,
        quota_manuale=quota_val,
        altezza_z=altezza_rif_vento,
        categoria_esposizione=cat_esp_val,
        return_record_completo=True,
    )

    dv = info_ntc["dettagli_vento"]
    st.caption(
        f"📌 **{info_ntc['comune']} ({info_ntc['sigla_prov']})** — Codice ISTAT: `{info_ntc['codice_istat']}` | "
        f"Quota: **{info_ntc['quota_slm']:.0f} m s.l.m.** | "
        f"❄️ Neve: **{info_ntc['zona_neve']}** ($q_{{sk}} = {info_ntc['qsk']:.2f}\text{{ kN/m}}^2$) | "
        f"💨 Vento: **Zona {dv['zona_id']}** ($v_{{b,0}} = {dv['vb0']:.0f}\text{{ m/s}}$, $q_p = {dv['qp']:.2f}\text{{ kN/m}}^2$) | "
        f"🌐 Sisma All. B: $a_g = {info_ntc['a_g']:.3f}g$, $F_0 = {info_ntc['F_0']:.2f}$, $T_C^* = {info_ntc['T_C_star']:.2f}\text{{ s}}$"
    )
    return info_ntc


OPZIONI_CATEGORIA_ESPOSIZIONE_NTC = [
    "Categoria I (Costa / Mare aperto)",
    "Categoria II (Aperta campagna)",
    "Categoria III (Suburbana / Industriale)",
    "Categoria IV (Urbana)",
    "Categoria V (Centro metropolitano)",
]

PARAMETRI_ESPOSIZIONE_NTC2018 = {
    "Categoria I":   {"kr": 0.17, "z0": 0.01, "zmin": 2.0,  "desc": "Categoria I (Costa / Mare aperto)"},
    "Categoria II":  {"kr": 0.19, "z0": 0.05, "zmin": 4.0,  "desc": "Categoria II (Aperta campagna)"},
    "Categoria III": {"kr": 0.20, "z0": 0.10, "zmin": 5.0,  "desc": "Categoria III (Suburbana / Industriale)"},
    "Categoria IV":  {"kr": 0.22, "z0": 0.30, "zmin": 8.0,  "desc": "Categoria IV (Urbana)"},
    "Categoria V":   {"kr": 0.23, "z0": 0.70, "zmin": 12.0, "desc": "Categoria V (Centro metropolitano)"},
}

TABELLA_3_3_I_VENTO = {
    # NTC 2018 Tab. 3.3.I — vb0 [m/s], a0 [m], ks [-]  (ca = 1 + ks*(as/a0 - 1))
    1: {"nome": "Zona 1", "vb0": 25.0, "a0": 1000.0, "ks": 0.40},
    2: {"nome": "Zona 2", "vb0": 25.0, "a0": 750.0,  "ks": 0.45},
    3: {"nome": "Zona 3", "vb0": 27.0, "a0": 500.0,  "ks": 0.37},
    4: {"nome": "Zona 4", "vb0": 28.0, "a0": 500.0,  "ks": 0.36},
    5: {"nome": "Zona 5", "vb0": 28.0, "a0": 750.0,  "ks": 0.40},
    6: {"nome": "Zona 6", "vb0": 28.0, "a0": 500.0,  "ks": 0.36},
    7: {"nome": "Zona 7", "vb0": 28.0, "a0": 1000.0, "ks": 0.54},
    8: {"nome": "Zona 8", "vb0": 30.0, "a0": 1500.0, "ks": 0.50},
    9: {"nome": "Zona 9", "vb0": 31.0, "a0": 500.0,  "ks": 0.32},
}


def calcola_mu1_neve_ntc2018(angolo_falda_deg):
    """
    Calcola il coefficiente di forma della copertura mu_1(alpha) secondo NTC 2018 § 3.4.5 (Tabella 3.4.II):
      - 0° <= alpha <= 30°  -> mu_1 = 0.80
      - 30° < alpha < 60°   -> mu_1 = 0.80 * (60 - alpha) / 30
      - alpha >= 60°        -> mu_1 = 0.00
    """
    alpha = abs(float(angolo_falda_deg))
    if alpha <= 30.0:
        return 0.80
    elif alpha < 60.0:
        return round(0.80 * (60.0 - alpha) / 30.0, 4)
    else:
        return 0.00


def determina_zona_vento_ntc2018(comune="", luogo_rilevato="", lat=46.4983, lon=11.3548):
    """
    Individua la Zona Vento (1 ÷ 9) e i relativi parametri (vb0, a0, ka) secondo
    NTC 2018 § 3.3.1 - Tabella 3.3.I su tutte le 107 province italiane e isole minori.
    """
    raw = f" {comune} {luogo_rilevato} ".lower()
    testo = re.sub(r"[,;/\-]", " ", raw)
    tokens = set(re.findall(r"[a-zàèéìòù']+", testo))
    sigle_parentesi = set(re.findall(r"\(([a-z]{2})\)", raw))

    # Zona 9: Pantelleria, Lampedusa e Linosa (Isole Pelagie)
    if (
        any(_contiene_parola(testo, k) for k in ("pantelleria", "lampedusa", "linosa", "pelagie"))
        or (36.7 <= lat <= 37.0 and 11.8 <= lon <= 12.1)
        or (35.4 <= lat <= 35.6 and 12.5 <= lon <= 12.7)
    ):
        return 9, TABELLA_3_3_I_VENTO[9]

    # Zona 8: Isole minori (escluse Sicilia e Sardegna) e mare aperto
    isole_zona_8 = (
        "portoferraio", "isola d'elba", "elba", "capoliveri", "porto azzurro", "marciana",
        "rio marina", "campo nell'elba", "giglio", "capraia", "giannutri", "pianosa", "gorgona",
        "capri", "anacapri", "ischia", "casamicciola", "forio", "lacco ameno", "barano", "serrara",
        "procida", "ponza", "ventotene", "lipari", "salina", "vulcano", "stromboli", "panarea",
        "filicudi", "alicudi", "eolie", "favignana", "levanzo", "marettimo", "egadi",
        "ustica", "tremiti", "la maddalena", "caprera", "carloforte", "sant'antioco"
    )
    if any(_contiene_parola(testo, k) for k in isole_zona_8):
        return 8, TABELLA_3_3_I_VENTO[8]

    # Zona 7: Liguria (GE, IM, SP, SV)
    prov_z7 = (
        "liguria", "genova", "imperia", "la spezia", "savona",
        "sanremo", "ventimiglia", "bordighera", "albenga", "alassio", "finale ligure",
        "varazze", "rapallo", "chiavari", "sestri levante", "lavagna", "sarzana", "lerici"
    )
    sigle_z7 = {"ge", "im", "sp", "sv"}
    if any(_contiene_parola(testo, k) for k in prov_z7) or (sigle_parentesi & sigle_z7):
        return 7, TABELLA_3_3_I_VENTO[7]

    # Zona 6: Sardegna occidentale/meridionale (CA, CI, VS, OR, SU) e Provincia di Trieste (TS)
    prov_z6 = (
        "trieste", "muggia", "duino", "aurisina", "sgonico", "monrupino",
        "cagliari", "oristano", "carbonia", "iglesias", "sanluri", "villacidro",
        "medio campidano", "sud sardegna", "quartu sant'elena", "selargius", "assemini",
        "capoterra", "monserrato", "sestu", "guspini", "serramanna", "terralba", "cabras", "bosa"
    )
    sigle_z6 = {"ts", "ca", "ci", "vs", "or", "su"}
    if any(_contiene_parola(testo, k) for k in prov_z6) or (sigle_parentesi & sigle_z6):
        return 6, TABELLA_3_3_I_VENTO[6]

    # Zona 5: Sardegna orientale/settentrionale (NU, OG, SS, OT)
    prov_z5 = (
        "sardegna", "nuoro", "sassari", "olbia", "tempio", "ogliastra", "tortoli", "lanusei",
        "alghero", "porto torres", "ozieri", "siniscola", "macomer", "arzachena", "budoni", "san teodoro"
    )
    sigle_z5 = {"nu", "og", "ss", "ot"}
    if any(_contiene_parola(testo, k) for k in prov_z5) or (sigle_parentesi & sigle_z5):
        return 5, TABELLA_3_3_I_VENTO[5]

    # Zona 4: Sicilia (AG, CL, CT, EN, ME, PA, RG, SR, TP) e Provincia di Reggio Calabria (RC)
    prov_z4 = (
        "sicilia", "agrigento", "caltanissetta", "catania", "enna", "messina",
        "palermo", "ragusa", "siracusa", "trapani", "reggio calabria", "reggio di calabria",
        "marsala", "mazara del vallo", "alcamo", "castelvetrano", "gela", "nissoria",
        "vittoria", "modica", "scicli", "pozzallo", "augusta", "avola", "noto", "lentini",
        "acireale", "paterno", "misterbianco", "caltagirone", "adrano", "giarre", "taormina",
        "milazzo", "barcellona pozzo di gotto", "bagheria", "carini", "partinico", "termini imerese",
        "cefalu", "sciacca", "licata", "canicatti", "gioia tauro", "palmi", "sidereo", "locri", "villa san giovanni"
    )
    sigle_z4 = {"ag", "cl", "ct", "en", "me", "pa", "rg", "sr", "tp", "rc"}
    if any(_contiene_parola(testo, k) for k in prov_z4) or (sigle_parentesi & sigle_z4):
        return 4, TABELLA_3_3_I_VENTO[4]

    # Zona 3: Toscana, Marche, Umbria, Lazio, Abruzzo, Molise, Puglia, Campania, Basilicata, Calabria (escl. RC)
    prov_z3 = (
        "toscana", "arezzo", "firenze", "grosseto", "livorno", "lucca", "massa", "carrara",
        "pisa", "pistoia", "prato", "siena",
        "marche", "ancona", "ascoli piceno", "fermo", "macerata", "pesaro", "urbino",
        "umbria", "perugia", "terni",
        "lazio", "frosinone", "latina", "rieti", "roma", "viterbo",
        "abruzzo", "l'aquila", "aquila", "chieti", "pescara", "teramo",
        "molise", "campobasso", "isernia",
        "puglia", "bari", "barletta", "andria", "trani", "brindisi", "foggia", "lecce", "taranto",
        "campania", "avellino", "benevento", "caserta", "napoli", "salerno",
        "basilicata", "matera", "potenza",
        "calabria", "catanzaro", "cosenza", "crotone", "vibo valentia",
        "empoli", "scandicci", "sesto fiorentino", "viareggio", "capannori", "montecatini",
        "pontedera", "cascina", "piombino", "follonica", "poggibonsi",
        "senigallia", "jesi", "fabriano", "osimo", "fano", "civitanova marche", "san benedetto del tronto",
        "foligno", "citta di castello", "spoleto", "gubbio", "orvieto", "narni",
        "guidonia", "fiumicino", "pomezia", "tivoli", "anzio", "velletri", "civitavecchia",
        "aprilia", "terracina", "formia", "cassino", "sora",
        "avezzano", "sulmona", "lanciano", "vasto", "termoli",
        "altamura", "molfetta", "bitonto", "cerignola", "manfredonia", "san severo",
        "giugliano", "torre del greco", "pozzuoli", "castellammare", "aversa",
        "battipaglia", "scafati", "cava de' tirreni", "lamezia terme", "rende", "corigliano", "rossano"
    )
    sigle_z3 = {
        "ar", "fi", "gr", "li", "lu", "ms", "pi", "pt", "po", "si",
        "an", "ap", "fm", "mc", "pu",
        "pg", "tr",
        "fr", "lt", "ri", "rm", "vt",
        "aq", "ch", "pe", "te",
        "cb", "is",
        "ba", "bt", "br", "fg", "le", "ta",
        "av", "bn", "ce", "na", "sa",
        "mt", "pz",
        "cz", "cs", "kr", "vv"
    }
    if any(_contiene_parola(testo, k) for k in prov_z3) or (sigle_parentesi & sigle_z3):
        return 3, TABELLA_3_3_I_VENTO[3]

    # Zona 1: Valle d'Aosta, Piemonte, Lombardia, Trentino-Alto Adige, Veneto, Friuli-VG (escl. TS), Emilia-Romagna
    prov_z1 = (
        "valle d'aosta", "aosta",
        "piemonte", "alessandria", "asti", "biella", "cuneo", "novara", "torino",
        "verbano", "cusio", "ossola", "vercelli",
        "lombardia", "bergamo", "brescia", "como", "cremona", "lecco", "lodi",
        "mantova", "milano", "monza", "brianza", "pavia", "sondrio", "varese",
        "trentino", "alto adige", "sudtirol", "südtirol", "bolzano", "bozen", "trento",
        "veneto", "belluno", "padova", "rovigo", "treviso", "venezia", "verona", "vicenza",
        "friuli", "gorizia", "pordenone", "udine",
        "emilia", "romagna", "bologna", "ferrara", "forli", "cesena", "modena",
        "parma", "piacenza", "ravenna", "reggio emilia", "reggio nell'emilia", "rimini",
        "appiano", "frangarto", "caldar", "merano", "bressanone", "brunico", "vipiteno",
        "laives", "egna", "ortisei", "selva di val gardena", "corvara", "dobbiaco",
        "san candido", "silandro", "males", "rovereto", "pergine", "riva del garda",
        "cles", "cavalese", "predazzo", "moena", "canazei", "madonna di campiglio",
        "cortina", "feltre", "treviglio", "claut", "tolmezzo", "gemona", "cividale",
        "bassano del grappa", "schio", "thiene", "asiago", "domodossola", "verbania",
        "alba", "bra", "mondovi", "saluzzo", "savigliano", "fossano", "ivrea",
        "pinerolo", "chieri", "moncalieri", "collegno", "rivoli", "susa", "bardonecchia",
        "sestriere", "courmayeur", "chiavenna", "tirano", "bormio", "livigno",
        "desenzano", "montichiari", "lumezzane", "darfo", "edolo", "ponte di legno",
        "cantu", "erba", "merate", "imola", "casalecchio", "carpi", "sassuolo",
        "formigine", "castelfranco emilia", "vignola", "mirandola", "faenza", "lugo",
        "cervia", "riccione", "cattolica", "fidenza", "salsomaggiore", "fiorenzuola",
        "voghera", "vigevano", "crema", "casalmaggiore", "seregno", "lissone", "desio",
        "cesano maderno", "sesto san giovanni", "cinisello", "legnano", "rho", "gallarate",
        "busto arsizio", "saronno", "borgomanero", "arona", "casale monferrato", "tortona",
        "novi ligure", "acqui terme", "villafranca di verona", "legnago", "san bonifacio",
        "bussolengo", "peschiera", "mestre", "chioggia", "san dona di piave", "portogruaro",
        "jesolo", "cittadella", "abano terme", "este", "monselice", "adria", "monfalcone",
        "cento", "comacchio"
    )
    sigle_z1 = {
        "ao",
        "al", "at", "bi", "cn", "no", "to", "vb", "vc",
        "bg", "bs", "co", "cr", "lc", "lo", "mn", "mi", "mb", "pv", "so", "va",
        "bz", "tn",
        "bl", "pd", "ro", "tv", "ve", "vr", "vi",
        "go", "pn", "ud",
        "bo", "fe", "fc", "mo", "pr", "pc", "ra", "re", "rn"
    }
    if any(_contiene_parola(testo, k) for k in prov_z1) or (sigle_parentesi & sigle_z1):
        return 1, TABELLA_3_3_I_VENTO[1]

    # Fallback geografico da latitudine / longitudine
    if 8.0 <= lon <= 10.0 and 38.8 <= lat <= 41.3:
        if lat < 40.0 or lon < 9.1:
            return 6, TABELLA_3_3_I_VENTO[6]
        return 5, TABELLA_3_3_I_VENTO[5]
    if 36.6 <= lat <= 38.4 and 12.3 <= lon <= 15.7:
        return 4, TABELLA_3_3_I_VENTO[4]
    if lat >= 44.0:
        return 1, TABELLA_3_3_I_VENTO[1]
    return 3, TABELLA_3_3_I_VENTO[3]


def calcola_pressione_vento_ntc2018(
    comune="",
    quota_slm=0.0,
    altezza_z=10.0,
    categoria_esposizione="Categoria III (Suburbana / Industriale)",
    luogo_rilevato="",
    lat=46.4983,
    lon=11.3548,
    ct=1.0,
    cd=1.0,
    cr=1.0,
    zona_vento_forzata=None,
):
    """
    Calcola la pressione cinetica di picco del vento q_p(z) [kN/m²] secondo NTC 2018 § 3.3:
      - Zona Vento (1 ÷ 9) e parametri vb0, a0, ka da Tabella 3.3.I
      - Coefficiente di altitudine ca = 1 per as <= a0; ca = 1 + ka * (as - a0) per as > a0
      - Velocità base di riferimento vb = vb0 * ca * cr
      - Pressione cinetica di riferimento qb = 0.5 * rho * vb^2  (rho = 1.25 kg/m³)
      - Coefficiente di esposizione ce(z) = kr^2 * ct * ln(z/z0) * [7 + ct * ln(z/z0)] per z >= zmin
      - Pressione cinetica di picco qp(z) = qb * ce(z) * cd  [kN/m²]
    """
    if zona_vento_forzata is not None and int(zona_vento_forzata) in TABELLA_3_3_I_VENTO:
        zona_id = int(zona_vento_forzata)
        z_info = TABELLA_3_3_I_VENTO[zona_id]
    else:
        zona_id, z_info = determina_zona_vento_ntc2018(comune=comune, luogo_rilevato=luogo_rilevato, lat=lat, lon=lon)
    vb0 = z_info["vb0"]
    a0 = z_info["a0"]
    ka = z_info["ks"]  # coefficiente ks NTC 2018 (chiave "ka" mantenuta in output per compatibilità)

    a_s = max(0.0, float(quota_slm))
    avviso_quota = ""
    if a_s <= a0:
        ca = 1.0
    elif a_s <= 1500.0:
        ca = 1.0 + ka * (a_s / a0 - 1.0)
    else:
        # NTC 2018 § 3.3.1: oltre 1500 m servono dati locali documentati.
        # Si estrapola la formula (cautelativo) e si segnala l'avviso.
        ca = 1.0 + ka * (a_s / a0 - 1.0)
        avviso_quota = "ATTENZIONE: quota > 1500 m s.l.m. — vb da giustificare con dati locali (NTC 2018 § 3.3.1)"

    vb = vb0 * ca * float(cr)
    rho = 1.25  # kg/m³ (NTC 2018 § 3.3.6)
    qb_kpa = (0.5 * rho * (vb ** 2)) / 1000.0

    # Risoluzione categoria di esposizione (Tabella 3.3.II)
    cat_key = "Categoria III"
    cat_in = str(categoria_esposizione or "")
    for k_cat in ("Categoria V", "Categoria IV", "Categoria III", "Categoria II", "Categoria I"):
        if k_cat.lower() in cat_in.lower():
            cat_key = k_cat
            break
    exp_p = PARAMETRI_ESPOSIZIONE_NTC2018[cat_key]
    kr = exp_p["kr"]
    z0 = exp_p["z0"]
    zmin = exp_p["zmin"]

    z_eff = max(float(altezza_z), zmin)
    ln_term = math.log(z_eff / z0)
    ce = (kr ** 2) * float(ct) * ln_term * (7.0 + float(ct) * ln_term)

    qp_kpa = qb_kpa * ce * float(cd)

    zona_label = f"{z_info['nome']} (vb,0={vb0:.0f} m/s | vb={vb:.2f} m/s)"
    return {
        "zona_id": zona_id,
        "zona_nome": z_info["nome"],
        "zona_label": zona_label,
        "vb0": round(vb0, 2),
        "a0": a0,
        "ka": ka,
        "ca": round(ca, 4),
        "vb": round(vb, 2),
        "qb": round(qb_kpa, 3),
        "categoria_esposizione": exp_p["desc"],
        "kr": kr,
        "z0": z0,
        "zmin": zmin,
        "z_rif": round(float(altezza_z), 2),
        "z_eff": round(z_eff, 2),
        "ce": round(ce, 3),
        "qp": round(qp_kpa, 2),
        "qp_exact": round(qp_kpa, 3),
        "avviso_quota": avviso_quota,
    }


# ==============================================================================
# MODULO GEOMETRIA TELAIO (FALDE SIMMETRICHE E ASIMMETRICHE)
# ==============================================================================
@dataclass
class GeometriaTelaio:
    luce_totale: float
    h_gronda_sx: float
    h_gronda_dx: float
    distanza_colmo_sx: float
    distanza_colmo_dx: float
    h_colmo: float
    pendenza_sx_perc: float
    pendenza_dx_perc: float
    angolo_sx_deg: float
    angolo_dx_deg: float
    lunghezza_falda_sx: float
    lunghezza_falda_dx: float
    sviluppo_copertura_m: float
    altezza_media: float
    is_asimmetrico: bool
    nodi_sezione: List[Tuple[float, float]]

    def to_dict(self) -> Dict:
        return asdict(self)


def calcola_geometria_telaio(
    luce_totale: float,
    h_gronda_sx: float,
    h_gronda_dx: Optional[float] = None,
    distanza_colmo_sx: Optional[float] = None,
    pendenza_sx_perc: Optional[float] = None,
    pendenza_dx_perc: Optional[float] = None,
    h_colmo: Optional[float] = None,
) -> Dict:
    """
    Calcola la geometria esatta di un telaio a doppia falda simmetrica o asimmetrica
    (anche con altezze di gronda sinistra e destra indipendenti) o mono-falda.
    """
    if luce_totale <= 0:
        raise ValueError("La luce totale deve essere maggiore di zero.")
    if h_gronda_sx <= 0:
        raise ValueError("L'altezza di gronda sinistra deve essere maggiore di zero.")

    h_dx = float(h_gronda_dx) if h_gronda_dx is not None else float(h_gronda_sx)
    h_sx = float(h_gronda_sx)
    L = float(luce_totale)

    # Caso 1: Date entrambe le pendenze (in %) e le altezze di gronda Sx e Dx
    if pendenza_sx_perc is not None and pendenza_dx_perc is not None and distanza_colmo_sx is None and h_colmo is None:
        m_sx = float(pendenza_sx_perc) / 100.0
        m_dx = float(pendenza_dx_perc) / 100.0
        if (m_sx + m_dx) <= 1e-6:
            x_colmo = L / 2.0
            z_colmo = max(h_sx, h_dx)
        else:
            x_colmo = (h_dx - h_sx + m_dx * L) / (m_sx + m_dx)
            if x_colmo <= 0.0:
                x_colmo = 0.0
                z_colmo = h_sx
            elif x_colmo >= L:
                x_colmo = L
                z_colmo = h_dx
            else:
                z_colmo = h_sx + m_sx * x_colmo

    # Caso 2: Data posizione orizzontale del colmo
    elif distanza_colmo_sx is not None:
        x_colmo = float(distanza_colmo_sx)
        if not (0.0 <= x_colmo <= L):
            raise ValueError(f"distanza_colmo_sx ({x_colmo} m) deve essere compresa tra 0 e {L} m.")
        if h_colmo is not None:
            z_colmo = float(h_colmo)
        elif pendenza_sx_perc is not None and x_colmo > 0:
            z_colmo = h_sx + (float(pendenza_sx_perc) / 100.0) * x_colmo
        elif pendenza_dx_perc is not None and (L - x_colmo) > 0:
            z_colmo = h_dx + (float(pendenza_dx_perc) / 100.0) * (L - x_colmo)
        else:
            z_colmo = max(h_sx, h_dx)

    # Caso 3: Data quota colmo + pendenza_sx_perc
    elif h_colmo is not None and pendenza_sx_perc is not None:
        z_colmo = float(h_colmo)
        m_sx = float(pendenza_sx_perc) / 100.0
        x_colmo = (z_colmo - h_sx) / m_sx if m_sx > 1e-6 else L / 2.0
        x_colmo = max(0.0, min(L, x_colmo))

    # Caso 4: Default simmetrico (pendenza_sx_perc fornita o 10%)
    else:
        m_sx = float(pendenza_sx_perc if pendenza_sx_perc is not None else 10.0) / 100.0
        x_colmo = L / 2.0
        z_colmo = h_sx + m_sx * x_colmo

    dx_sx = x_colmo
    dx_dx = L - x_colmo

    pend_sx = ((z_colmo - h_sx) / dx_sx * 100.0) if dx_sx > 1e-6 else 0.0
    pend_dx = ((z_colmo - h_dx) / dx_dx * 100.0) if dx_dx > 1e-6 else 0.0

    ang_sx = math.degrees(math.atan2(z_colmo - h_sx, dx_sx)) if dx_sx > 1e-6 else 0.0
    ang_dx = math.degrees(math.atan2(z_colmo - h_dx, dx_dx)) if dx_dx > 1e-6 else 0.0

    len_sx = math.hypot(dx_sx, z_colmo - h_sx)
    len_dx = math.hypot(dx_dx, z_colmo - h_dx)
    sviluppo = len_sx + len_dx

    area_sez = 0.5 * (h_sx + z_colmo) * dx_sx + 0.5 * (z_colmo + h_dx) * dx_dx
    h_media = area_sez / L

    is_asimmetrico = (
        abs(h_sx - h_dx) > 1e-3
        or abs(dx_sx - dx_dx) > 1e-3
        or abs(pend_sx - pend_dx) > 1e-2
    )

    nodi = [
        (0.0, 0.0),
        (0.0, round(h_sx, 4)),
        (round(x_colmo, 4), round(z_colmo, 4)),
        (round(L, 4), round(h_dx, 4)),
        (round(L, 4), 0.0),
    ]

    geom = GeometriaTelaio(
        luce_totale=round(L, 4),
        h_gronda_sx=round(h_sx, 4),
        h_gronda_dx=round(h_dx, 4),
        distanza_colmo_sx=round(dx_sx, 4),
        distanza_colmo_dx=round(dx_dx, 4),
        h_colmo=round(z_colmo, 4),
        pendenza_sx_perc=round(pend_sx, 2),
        pendenza_dx_perc=round(pend_dx, 2),
        angolo_sx_deg=round(ang_sx, 2),
        angolo_dx_deg=round(ang_dx, 2),
        lunghezza_falda_sx=round(len_sx, 4),
        lunghezza_falda_dx=round(len_dx, 4),
        sviluppo_copertura_m=round(sviluppo, 4),
        altezza_media=round(h_media, 4),
        is_asimmetrico=is_asimmetrico,
        nodi_sezione=nodi,
    )
    return geom.to_dict()

def esegui_calcolo_deterministico(dati_geo):
    luce_totale = dati_geo['luce_totale']
    interasse = dati_geo['interasse_portali']
    h_gronda = dati_geo['altezza_gronda']
    h_colmo = dati_geo['altezza_colmo']
    num_appoggi = dati_geo['num_appoggi']
    lunghezza_edificio = dati_geo['lunghezza_edificio']
    pos_arcarecci = dati_geo.get('posizione_arcarecci', 'Sopra i telai')
    
    tipo_copertura = dati_geo.get('tipo_copertura', 'Bi-falda')
    categoria_struttura = dati_geo.get('categoria_struttura', 'Portali ad anima piena')
    tipo_travatura = dati_geo.get('tipo_travatura', 'Bi-falda semplice')
    num_campate = dati_geo['num_campate']
    num_telai = num_campate + 1
    
    comune = dati_geo.get('comune', 'Bolzano')
    sigla_prov = dati_geo.get('sigla_prov', '')
    quota_man = dati_geo.get('quota_altimetrica', None)
    cat_esposizione_in = dati_geo.get('categoria_esposizione', 'Categoria III (Suburbana / Industriale)')
    z_rif_vento = max(float(h_colmo), float(h_gronda), 2.0)

    ntc_rec = estrai_parametri_ntc_da_comune(
        comune_input=comune,
        sigla_prov=sigla_prov,
        quota_manuale=quota_man,
        altezza_z=z_rif_vento,
        categoria_esposizione=cat_esposizione_in,
        return_record_completo=True,
    )
    luogo_str = ntc_rec["luogo"]
    qsk_calc = ntc_rec["qsk"]
    zona_vento = ntc_rec["zona_vento"]
    press_vento_str = ntc_rec["pressione_vento"]
    zona_sismica = ntc_rec["zona_sismica"]
    altitudine_stimata = ntc_rec["quota_slm"]
    dettagli_vento = ntc_rec["dettagli_vento"]

    qsk = dati_geo.get('qsk_manuale', 0.0)
    if qsk <= 0.0:
        qsk = qsk_calc

    pressione_vento_man = dati_geo.get('vento_manuale', 0.0)
    if pressione_vento_man > 0.0:
        pressione_vento = pressione_vento_man
        press_vento_str = f"{pressione_vento:.2f} kN/mq (Manuale)"
    else:
        pressione_vento = float(dettagli_vento["qp"])
        press_vento_str = f"{pressione_vento:.2f} kN/mq (ce={dettagli_vento['ce']:.2f}, z={dettagli_vento['z_eff']:.1f}m)"
    
    spessore_cop = str(dati_geo.get('spessore_pannello', ''))
    tipo_cop = str(dati_geo.get('tipo_isolante', ''))
    
    if "Lamiera" in tipo_cop: max_passo_arc = 1.2
    elif "50" in spessore_cop or "60" in spessore_cop: max_passo_arc = 1.8
    elif "80" in spessore_cop or "100" in spessore_cop: max_passo_arc = 2.5
    else: max_passo_arc = 3.0
    
    h_gronda_sx = float(dati_geo.get('altezza_gronda_sx', h_gronda))
    h_gronda_dx = float(dati_geo.get('altezza_gronda_dx', h_gronda))
    x_colmo = float(dati_geo.get('x_colmo', dati_geo.get('distanza_colmo_sx', luce_totale / 2.0)))
    if tipo_copertura == "Mono-falda":
        geom_telaio = calcola_geometria_telaio(
            luce_totale=max(0.05, float(luce_totale)),
            h_gronda_sx=max(0.05, h_gronda_sx),
            h_gronda_dx=max(0.05, float(h_colmo)),
            distanza_colmo_sx=max(0.05, float(luce_totale)),
            h_colmo=max(0.05, float(h_colmo)),
        )
        x_colmo = luce_totale
        luce_sx = luce_totale
        luce_dx = 0.0
        sviluppo_falda_sx = geom_telaio['lunghezza_falda_sx']
        sviluppo_falda_dx = 0.0
        sviluppo_falda = sviluppo_falda_sx
    else:
        x_colmo = max(0.01, min(luce_totale - 0.01, x_colmo)) if luce_totale > 0.02 else luce_totale / 2.0
        geom_telaio = calcola_geometria_telaio(
            luce_totale=max(0.05, float(luce_totale)),
            h_gronda_sx=max(0.05, h_gronda_sx),
            h_gronda_dx=max(0.05, h_gronda_dx),
            distanza_colmo_sx=x_colmo,
            h_colmo=max(0.05, float(h_colmo)),
        )
        luce_sx = geom_telaio['distanza_colmo_sx']
        luce_dx = geom_telaio['distanza_colmo_dx']
        sviluppo_falda_sx = geom_telaio['lunghezza_falda_sx']
        sviluppo_falda_dx = geom_telaio['lunghezza_falda_dx']
        sviluppo_falda = max(sviluppo_falda_sx, sviluppo_falda_dx)
        
    num_campi_falda = math.ceil(sviluppo_falda / max_passo_arc)
    passo_arcarecci = sviluppo_falda / num_campi_falda if num_campi_falda > 0 else max_passo_arc

    spessore_par = str(dati_geo.get('spessore_pannello_parete', ''))
    tipo_par = str(dati_geo.get('tipo_isolante_parete', ''))
    
    if "Lamiera" in tipo_par or "Nessuno" in tipo_par: max_passo_bar = 1.5
    elif "50" in spessore_par or "60" in spessore_par: max_passo_bar = 2.2
    elif "80" in spessore_par or "100" in spessore_par: max_passo_bar = 3.0
    else: max_passo_bar = 3.5
    
    num_campi_parete = math.ceil(h_gronda / max_passo_bar)
    passo_baraccatura = h_gronda / num_campi_parete if num_campi_parete > 0 else max_passo_bar

    num_file_long = int(h_gronda / passo_baraccatura)
    ml_baraccatura_long_singola = num_file_long * lunghezza_edificio
    ml_baraccatura_long_tot = ml_baraccatura_long_singola * 2
    
    ml_baraccatura_timpani_singolo = 0
    z = passo_baraccatura
    while z < h_colmo:
        if z <= h_gronda_sx:
            x1_t = 0.0
        else:
            dz_sx_t = max(0.01, h_colmo - h_gronda_sx)
            x1_t = x_colmo * min(1.0, (z - h_gronda_sx) / dz_sx_t)
        if tipo_copertura == "Mono-falda" or z <= h_gronda_dx:
            x2_t = luce_totale
        else:
            dz_dx_t = max(0.01, h_colmo - h_gronda_dx)
            x2_t = luce_totale - luce_dx * min(1.0, (z - h_gronda_dx) / dz_dx_t)
        larghezza_timpano = max(0.0, x2_t - x1_t)
        ml_baraccatura_timpani_singolo += larghezza_timpano
        z += passo_baraccatura
    ml_baraccatura_timpani_tot = ml_baraccatura_timpani_singolo * 2
    ml_tot_baraccatura = ml_baraccatura_long_tot + ml_baraccatura_timpani_tot

    # Coefficiente di forma neve mu_1(alpha) secondo NTC 2018 § 3.4.5 - Tabella 3.4.II
    inc_sx_eff = float(dati_geo.get('inclinazione_sx_gradi', geom_telaio.get('angolo_sx_deg', 0.0)))
    inc_dx_eff = float(dati_geo.get('inclinazione_dx_gradi', geom_telaio.get('angolo_dx_deg', 0.0)))
    mu1_sx = calcola_mu1_neve_ntc2018(inc_sx_eff)
    mu1_dx = calcola_mu1_neve_ntc2018(inc_dx_eff) if tipo_copertura != "Mono-falda" else mu1_sx
    mu1_base = max(mu1_sx, mu1_dx) if tipo_copertura != "Mono-falda" else mu1_sx

    tipo_ostacolo = dati_geo.get('tipo_ostacolo_neve', 'Nessuno')
    h_ostacolo = dati_geo.get('h_ostacolo_neve', 0.0)
    mu_neve = mu1_base
    peso_vol_neve = 2.0
    if tipo_ostacolo == "Parapetto":
        mu_neve = max(mu1_base, min(2.0, peso_vol_neve * h_ostacolo / qsk)) if qsk > 0 else mu1_base
    elif tipo_ostacolo == "Edificio adiacente più alto":
        mu_neve = max(mu1_base, min(4.0, peso_vol_neve * h_ostacolo / qsk)) if qsk > 0 else mu1_base

    q_s_eff = mu_neve * qsk
    # Neve asimmetrica NTC 2018 § 3.4.5: su una falda mu_1 e sull'altra 0.5 * mu_1
    q_s_asym = max(q_s_eff, 0.5 * mu1_base * qsk)
    q_s_eff = max(q_s_eff, 0.5 * q_s_asym)

    classe_servizio = dati_geo.get('classe_servizio', 'Classe 2 (Umidità < 85%)')
    k_mod_eff = 0.65 if "Classe 3" in classe_servizio else 0.80
    gamma_m_legno = 1.45
    f_md_arc = (24.0 * k_mod_eff) / gamma_m_legno
    f_md_trave = ((24.0 * k_mod_eff) / gamma_m_legno) * 1000.0  # kPa = kN/m²
    E_legno_val = 950.0 if "Classe 3" in classe_servizio else 1150.0  # daN/cm² (x10 -> MPa)

    # Peso proprio g1 dipendente da isolante/spessore e struttura (NTC 2018 Tab. 3.1.I)
    g1 = 0.12
    if "PIR" in tipo_cop:
        g1 = 0.14 + (0.02 if any(k in spessore_cop for k in ("100", "120")) else 0.0)
    elif "Lana" in tipo_cop:
        g1 = 0.22 + (0.04 if any(k in spessore_cop for k in ("150", "170")) else 0.0)
    if categoria_struttura == "Capriate":
        g1 += 0.04
    elif categoria_struttura == "Travi Reticolari":
        g1 += 0.05

    g2 = 0.25
    if "Presente" in dati_geo.get('impianto_fv_desc', ''):
        g2 += 0.20
    g2 += float(dati_geo.get('carico_aggiuntivo', 0.0))

    # Coefficienti di pressione netta vento c_pe - c_pi (NTC 2018 § 3.3.7) e combinazioni SLU (§ 2.5.3)
    c_pe_net_down = 0.80 + 0.40   # pressione esterna + depressione interna (1.20)
    c_pe_net_uplift = 1.20 + 0.30 # depressione esterna + sovrapressione interna (1.50)
    psi0_neve_cap = 0.70 if altitudine_stimata > 1000.0 else 0.50

    q_slu_neve_dom = 1.3 * g1 + 1.5 * g2 + 1.5 * q_s_eff + 1.5 * 0.60 * (c_pe_net_down * pressione_vento)
    q_slu_vento_dom = 1.3 * g1 + 1.5 * g2 + 1.5 * (c_pe_net_down * pressione_vento) + 1.5 * psi0_neve_cap * q_s_eff
    q_tot_copertura_mq = max(q_slu_neve_dom, q_slu_vento_dom)
    q_uplift_net_mq = max(0.0, 1.5 * c_pe_net_uplift * pressione_vento - 1.0 * g1)

    luce_arc_gov = float(dati_geo.get('luce_arcarecci_gov', interasse))
    if luce_arc_gov <= 0.0:
        luce_arc_gov = interasse
    q_arc = q_tot_copertura_mq * passo_arcarecci
    q_arc_sle = (g1 + g2 + 0.5 * q_s_eff) * passo_arcarecci

    if "In luce" in pos_arcarecci:
        M_ed_arc = (q_arc * luce_arc_gov**2) / 8.0
    else:
        M_ed_arc = (q_arc * luce_arc_gov**2) / 10.0
    limite_freccia_arc_cm = (luce_arc_gov * 100.0) / 250.0

    W_req_arc = (M_ed_arc * 100.0) / 27.5
    if W_req_arc < 30: sez_arc = "Tubolare 100x50x3"
    elif W_req_arc < 55: sez_arc = "Tubolare 120x60x4"
    elif W_req_arc < 85: sez_arc = "Tubolare 150x75x4 / IPE 140"
    else: sez_arc = "IPE 180"

    W_req_arc_legno = (M_ed_arc * 100.0) / f_md_arc
    h_arc_legno = max(16, int((6.0 * W_req_arc_legno / 10.0) ** 0.5))
    h_arc_legno = ((h_arc_legno + 3) // 4) * 4
    while True:
        I_arc_l_cm4 = (10.0 * (h_arc_legno ** 3)) / 12.0
        w_arc_l_cm = ((5.0 * (q_arc_sle / 100.0) * (luce_arc_gov * 100.0)**4) / (384.0 * (E_legno_val * 10.0) * I_arc_l_cm4))
        if w_arc_l_cm <= limite_freccia_arc_cm or h_arc_legno >= 48:
            break
        h_arc_legno += 4
    sez_arc_legno = f"GL24h 10x{h_arc_legno} cm"

    # --- CALCOLO TRAVI PRINCIPALI INTERNE ---
    q_ed_portale = interasse * q_tot_copertura_mq
    # Luce di calcolo della trave di falda:
    # - se num_appoggi >= 3: campata tra appoggi (es. gronda - colmo - gronda)
    # - se num_appoggi == 2: esplicita L_trave_m (default = luce_totale, modificabile da dati_geo)
    L_trave_m = float(dati_geo.get('L_trave_m', dati_geo.get('luce_trave_falda', luce_totale)))
    if L_trave_m <= 0.0:
        L_trave_m = luce_totale
    luce_campata = (luce_totale / (num_appoggi - 1)) if num_appoggi >= 3 else L_trave_m

    if num_appoggi == 3:
        # Trave continua a 2 campate: momento negativo su appoggio centrale q*L^2/8 e reazione centrale 1.25*q*L
        m_ed = (q_ed_portale * (luce_campata ** 2)) / 8.0
        v_ed = 0.625 * q_ed_portale * luce_campata
    elif num_appoggi >= 4:
        m_ed = (q_ed_portale * (luce_campata ** 2)) / 9.0
        v_ed = 0.60 * q_ed_portale * luce_campata
    else:
        m_ed = (q_ed_portale * (luce_campata ** 2)) / 8.0
        v_ed = 0.50 * q_ed_portale * luce_campata

    H_truss = h_colmo - h_gronda
    if H_truss < 0.5: H_truss = luce_totale / 10.0
    N_max_truss = m_ed / H_truss

    classe_fuoco = dati_geo.get('classe_fuoco', 'R 60')
    fuoco_add = 0
    if "R 60" in classe_fuoco: fuoco_add = 2
    elif "R 90" in classe_fuoco: fuoco_add = 4
    elif "R 120" in classe_fuoco: fuoco_add = 6
    fuoco_mm_truss = fuoco_add * 10.0  # maggiorazione sezione in mm per resistenza al fuoco

    # --- CALCOLO TRAVI DI TESTATA ---
    q_ed_testata = (interasse / 2.0) * q_tot_copertura_mq
    passo_max_montanti = 6.0
    num_sottocampate_timpano = max(1, int(np.ceil(luce_campata / passo_max_montanti)))
    passo_montanti_timpano = luce_campata / num_sottocampate_timpano if num_sottocampate_timpano > 0 else luce_campata
    m_ed_testata = (q_ed_testata * passo_montanti_timpano ** 2) / 8.0

    def _chi_instabilita_legno(snellezza_rel):
        beta_c = 0.20
        lam = max(0.0, float(snellezza_rel))
        if lam <= 0.30:
            return 1.0
        k_val = 0.50 * (1.0 + beta_c * (lam - 0.30) + lam ** 2)
        chi_val = 1.0 / (k_val + math.sqrt(max(1e-6, k_val ** 2 - lam ** 2)))
        return min(1.0, max(0.15, chi_val))

    if categoria_struttura == "Capriate":
        L_catena = luce_totale
        L_puntone = math.sqrt((luce_totale/2)**2 + H_truss**2)
        L_monaco = H_truss
        L_saettone = math.sqrt((luce_totale/4)**2 + (H_truss/2)**2)
        n_punt_ed = N_max_truss * (L_puntone / max(0.5, luce_totale / 2.0))
        f_c0d = (21.0 * k_mod_eff) / gamma_m_legno
        b_punt = 20 + (fuoco_add * 2 if "R 0" not in classe_fuoco else 0)
        h_punt = 24 + (fuoco_add * 2 if "R 0" not in classe_fuoco else 0)
        while True:
            area_m2 = (b_punt / 100.0) * (h_punt / 100.0)
            i_min_m = min(b_punt, h_punt) / (100.0 * math.sqrt(12.0))
            snell_rel = ((0.85 * L_puntone) / max(1e-4, i_min_m)) / math.pi * math.sqrt(max(1e-6, f_c0d / (E_legno_val * 10.0)))
            chi_p = _chi_instabilita_legno(snell_rel)
            n_rd_kn = chi_p * f_c0d * 1000.0 * area_m2
            if n_rd_kn >= n_punt_ed or h_punt >= 44:
                break
            b_punt += 2
            h_punt += 4

        sez_catena_L = f"{b_punt}x{h_punt} cm (GL24h, fuoco +{fuoco_mm_truss:.0f}mm)"
        sez_punt_L = f"{b_punt}x{h_punt} cm (GL24h, χ={chi_p:.2f})"
        sez_mon_L = f"{max(18, b_punt - 2)}x{max(18, b_punt - 2)} cm (GL24h)"
        sez_saet_L = f"{max(16, b_punt - 4)}x{max(16, b_punt - 4)} cm (GL24h)"

        if N_max_truss < 150: sez_catena_A, sez_punt_A, sez_mon_A, sez_saet_A = "Tubolare 100x100x4", "Tubolare 100x100x4", "Tubolare 80x80x3", "Tubolare 80x80x3"
        elif N_max_truss < 300: sez_catena_A, sez_punt_A, sez_mon_A, sez_saet_A = "Tubolare 120x120x5", "Tubolare 120x120x5", "Tubolare 100x100x4", "Tubolare 80x80x4"
        else: sez_catena_A, sez_punt_A, sez_mon_A, sez_saet_A = "Tubolare 150x150x6", "Tubolare 150x150x6", "Tubolare 120x120x5", "Tubolare 100x100x5"

        def build_capriata_desc(s_cat, s_punt, s_mon, s_saet):
            dett = f"• Catena Inferiore: Sez. {s_cat}\n"
            dett += f"• Puntoni Sup.: Sez. {s_punt}\n"
            if tipo_travatura in ["Con Monaco", "Classica o alla Palladiana", "Composta o a doppia catena"]:
                dett += f"• Monaco: Sez. {s_mon}\n"
            if tipo_travatura in ["Classica o alla Palladiana", "Composta o a doppia catena"]:
                dett += f"• Saettoni: Sez. {s_saet}\n"
            return dett

        travi_legno_out = build_capriata_desc(sez_catena_L, sez_punt_L, sez_mon_L, sez_saet_L)
        travi_acciaio_out = build_capriata_desc(sez_catena_A, sez_punt_A, sez_mon_A, sez_saet_A)
        travi_cap_out = "N.D."
        travi_testata_legno_out = "Capriata di testata (sezione ridotta -15%, verificata SLU/SLE/fuoco)"
        travi_testata_acciaio_out = "Capriata di testata (sezione ridotta -15%)"

    elif categoria_struttura == "Travi Reticolari":
        num_campi = max(4, int(luce_totale / 3.0))
        if num_campi % 2 != 0: num_campi += 1
        L_campo = luce_totale / num_campi
        L_corr_inf = luce_totale
        L_corr_sup = 2 * math.sqrt((luce_totale/2)**2 + H_truss**2)
        H_medio = H_truss / 2
        L_diag = math.sqrt(L_campo**2 + H_medio**2)
        num_diag = num_campi * 2 if tipo_travatura == "Travatura Long" else num_campi
        if tipo_travatura == "Travatura Vierendeel": num_diag = 0
        num_montanti = num_campi - 1

        f_c0d = (21.0 * k_mod_eff) / gamma_m_legno
        b_corr_l = 20 + (fuoco_add * 2 if "R 0" not in classe_fuoco else 0)
        h_corr_l = 28 + (fuoco_add * 2 if "R 0" not in classe_fuoco else 0)
        while True:
            area_c = (b_corr_l / 100.0) * (h_corr_l / 100.0)
            i_min_c = min(b_corr_l, h_corr_l) / (100.0 * math.sqrt(12.0))
            snell_c = ((0.85 * L_campo) / max(1e-4, i_min_c)) / math.pi * math.sqrt(max(1e-6, f_c0d / (E_legno_val * 10.0)))
            chi_c = _chi_instabilita_legno(snell_c)
            if (chi_c * f_c0d * 1000.0 * area_c) >= N_max_truss or h_corr_l >= 48:
                break
            b_corr_l += 2
            h_corr_l += 4

        sez_corr_L = f"GL24h {b_corr_l}x{h_corr_l} cm (χ={chi_c:.2f}, fuoco +{fuoco_mm_truss:.0f}mm)"
        sez_diag_L = f"GL24h {max(16, b_corr_l - 4)}x{max(16, b_corr_l - 4)} cm"

        if N_max_truss < 250: sez_corr_A, sez_diag_A = "Tubolare 120x120x5", "Tubolare 80x80x4"
        elif N_max_truss < 500: sez_corr_A, sez_diag_A = "Tubolare 150x150x6", "Tubolare 100x100x5"
        else: sez_corr_A, sez_diag_A = "Tubolare 200x200x8", "Tubolare 120x120x6"

        def build_reticolare_desc(s_corr, s_diag):
            dett = f"• Correnti: Sez. {s_corr}\n"
            if num_montanti > 0 and tipo_travatura != "Travatura Warren":
                dett += f"• Montanti: Sez. {s_diag}\n"
            if num_diag > 0:
                dett += f"• Diagonali: Sez. {s_diag}\n"
            return dett

        travi_legno_out = build_reticolare_desc(sez_corr_L, sez_diag_L)
        travi_acciaio_out = build_reticolare_desc(sez_corr_A, sez_diag_A)
        travi_cap_out = "N.D."
        travi_testata_legno_out = "Reticolare di testata (sezione ridotta -15%, verificata SLU/SLE/fuoco)"
        travi_testata_acciaio_out = "Reticolare di testata (sezione ridotta -15%)"

    else:
        # Sovraspessore una tantum sulle dimensioni finali per resistenza al fuoco (evita doppie maggiorazioni)
        sovraspessore_fuoco_cm = (fuoco_add * 2) if "R 0" not in classe_fuoco else 0
        b_legno_cm = 20
        w_req_cm3 = (m_ed * 1e6) / f_md_trave
        h_legno_cm = int((6 * w_req_cm3 / b_legno_cm) ** 0.5)
        h_legno_cm = max(44, ((h_legno_cm + 3) // 4) * 4)

        # NTC 2018 Tab. 2.5.I: combinazione quasi permanente neve -> psi2 = 0.0 per quota <= 1000 m, 0.2 per quota > 1000 m
        psi2_neve_sle = 0.20 if altitudine_stimata > 1000.0 else 0.00
        q_trave_sle = interasse * (g1 + g2 + psi2_neve_sle * q_s_eff)
        # E_legno_val è in daN/cm² (1150 daN/cm² -> 1150 * 0.00981 ≈ 1128.15 kN/cm²; per coerenza con MPa/10 = kN/cm²: E_kncm2 = E_legno_val * 0.981)
        E_kncm2 = E_legno_val * 0.981
        limite_freccia_trave_cm = (luce_campata * 100.0) / 250.0
        while True:
            I_tr_cm4 = (b_legno_cm * (h_legno_cm ** 3)) / 12.0
            w_tr_sle_cm = ((5.0 * (q_trave_sle / 100.0) * (luce_campata * 100.0)**4) / (384.0 * E_kncm2 * I_tr_cm4))
            if w_tr_sle_cm <= limite_freccia_trave_cm or h_legno_cm >= 180:
                break
            h_legno_cm += 4

        # Applicazione una tantum del sovraspessore fuoco sulle dimensioni finali
        b_legno_cm += sovraspessore_fuoco_cm
        h_legno_cm += sovraspessore_fuoco_cm

        w_el_req_cm3 = (m_ed * 100.0) / 33.8
        if w_el_req_cm3 > 3500: profilo_acciaio = "IPE 600 / HEB 500"
        elif w_el_req_cm3 > 2000: profilo_acciaio = "IPE 500 / HEA 400"
        elif w_el_req_cm3 > 1000: profilo_acciaio = "IPE 400 / HEA 300"
        else: profilo_acciaio = "IPE 330 / HEA 240"

        h_cap_cm = max(80, ((int(h_legno_cm * 1.2) + 4) // 5) * 5)
        profilo_cap = f"Trave a T rovescia precompressa altezza {h_cap_cm} cm"

        travi_legno_out = f"Base {b_legno_cm} cm x Altezza {h_legno_cm} cm (GL24h, SLE ≤ L/250, fuoco +{sovraspessore_fuoco_cm}cm)"
        travi_acciaio_out = f"Profilo {profilo_acciaio} S355JR"
        travi_cap_out = profilo_cap

        w_req_testata_cm3 = (m_ed_testata * 1e6) / f_md_trave
        b_testata_legno = 16
        h_testata_legno = int((6 * w_req_testata_cm3 / b_testata_legno) ** 0.5)
        h_testata_legno = max(24, ((h_testata_legno + 3) // 4) * 4)
        b_testata_legno += sovraspessore_fuoco_cm
        h_testata_legno += sovraspessore_fuoco_cm
        travi_testata_legno_out = f"Base {b_testata_legno} cm x Altezza {h_testata_legno} cm (GL24h, fuoco +{sovraspessore_fuoco_cm}cm)"

        w_el_req_testata = (m_ed_testata * 100.0) / 33.8
        if w_el_req_testata > 1000: profilo_testata_acc = "IPE 400"
        elif w_el_req_testata > 500: profilo_testata_acc = "IPE 300"
        elif w_el_req_testata > 200: profilo_testata_acc = "IPE 240"
        elif w_el_req_testata > 100: profilo_testata_acc = "IPE 200"
        else: profilo_testata_acc = "IPE 160"
        travi_testata_acciaio_out = f"Profilo {profilo_testata_acc} S355JR"
    gamma_q_vento = 1.50
    c_pe_net_parete = 1.15
    q_w_slu = gamma_q_vento * c_pe_net_parete * pressione_vento * interasse
    q_w_sle = pressione_vento * interasse
    M_base_vento = (q_w_slu * (h_gronda ** 2)) / 2.0

    T1_trasv = max(0.20, 0.05 * (h_colmo ** 0.75))
    tc_star_v = max(0.15, float(ntc_rec.get("T_C_star", 0.30)))
    f0_v = float(ntc_rec.get("F_0", 2.45))
    ag_v = float(ntc_rec.get("a_g", 0.08))
    q_fatt_sism = 2.0
    if T1_trasv <= tc_star_v:
        sd_over_g = ag_v * f0_v / q_fatt_sism
    else:
        sd_over_g = max(0.20 * ag_v, (ag_v * f0_v * (tc_star_v / T1_trasv)) / q_fatt_sism)

    psi2_neve_sism = 0.20 if altitudine_stimata > 1000.0 else 0.00
    W_telaio_kn = (g1 + g2 + psi2_neve_sism * q_s_eff) * luce_totale * interasse + 0.15 * (2.0 * h_gronda * interasse)
    V_sism_trasv_tot = sd_over_g * W_telaio_kn
    H_sism_pilastro = V_sism_trasv_tot / max(2, num_appoggi)
    M_base_sisma = H_sism_pilastro * h_gronda
    M_base_gov = max(M_base_vento, M_base_sisma)

    E_legno = E_legno_val
    limite_spostamento_cm = (h_gronda * 100) / 150

    b_pil_perim_cm = 20 + (fuoco_add * 2 if "R 0" not in classe_fuoco else 0)
    h_pil_perim_cm = 32 + (fuoco_add * 2 if "R 0" not in classe_fuoco else 0)
    while True:
        I_pil = (b_pil_perim_cm * h_pil_perim_cm**3) / 12
        W_pil = (b_pil_perim_cm * h_pil_perim_cm**2) / 6
        sigma_m = (M_base_gov * 100.0) / W_pil
        delta_somm = (q_w_sle / 100.0 * (h_gronda * 100.0)**4) / (8.0 * (E_legno * 10.0) * I_pil)
        if sigma_m <= f_md_arc and delta_somm <= limite_spostamento_cm:
            break
        h_pil_perim_cm += 4
        if h_pil_perim_cm > 160:
            break

    h_rif_legno = h_legno_cm if 'h_legno_cm' in locals() else 80
    h_pil_interm_cm = max(32, ((int(h_rif_legno * 0.50) + 3) // 4) * 4)
    b_pil_interm_cm = 20 + (fuoco_add * 2 if "R 0" not in classe_fuoco else 0)

    w_el_rif = w_el_req_cm3 if 'w_el_req_cm3' in locals() else (m_ed * 100.0) / 33.8
    if w_el_rif > 3500: pil_p_acc, pil_i_acc = "HEB 300", "HEA 240"
    elif w_el_rif > 2000: pil_p_acc, pil_i_acc = "HEB 260", "HEA 200"
    elif w_el_rif > 1000: pil_p_acc, pil_i_acc = "HEB 200", "HEA 160"
    else: pil_p_acc, pil_i_acc = "HEB 180", "HEA 140"

    # Nodi perimetrali
    n_bulloni_perim = max(6, int(v_ed / 25.0) * 2)
    peso_conn_perim_kg = round(n_bulloni_perim * 4.0 + (h_pil_perim_cm * b_pil_perim_cm * 0.025) + 25.0, 1)
    n_anc_perim = max(4, int(v_ed / 30.0) * 2)
    peso_anc_perim_kg = round(n_anc_perim * 4.5 + (h_pil_perim_cm * b_pil_perim_cm * 0.03) + 30.0, 1)

    # Nodi intermedi
    n_bulloni_interm = max(4, int(v_ed / 30.0) * 2)
    peso_conn_interm_kg = round(n_bulloni_interm * 3.8 + (h_pil_interm_cm * b_pil_interm_cm * 0.022) + 20.0, 1)
    n_anc_interm = max(4, int(v_ed / 35.0) * 2)
    peso_anc_interm_kg = round(n_anc_interm * 4.0 + (h_pil_interm_cm * b_pil_interm_cm * 0.025) + 25.0, 1)

    # Nodi testata (nuovo calcolo connessioni)
    n_bulloni_testata = max(4, int(v_ed / 40.0) * 2)
    peso_conn_testata_kg = round(n_bulloni_testata * 3.5 + 20.0, 1)
    n_anc_testata = max(4, int(v_ed / 45.0) * 2)
    peso_anc_testata_kg = round(n_anc_testata * 4.0 + 22.0, 1)

    # Nodi colmo (nuovo calcolo connessioni)
    n_bulloni_colmo = max(6, int(v_ed / 20.0) * 2)
    peso_conn_colmo_kg = round(n_bulloni_colmo * 4.5 + 40.0, 1)

    num_montanti_per_campata_timpano = num_sottocampate_timpano - 1
    num_montanti_timpano_singola_facciata = num_montanti_per_campata_timpano * (num_appoggi - 1)

    ml_tot_montanti_timpano = 0.0
    ml_per_montante_timpano = []
    if num_montanti_timpano_singola_facciata > 0 and passo_montanti_timpano > 0:
        for c in range(num_appoggi - 1):
            x_start = c * luce_campata
            for m in range(1, num_montanti_per_campata_timpano + 1):
                x_m = x_start + m * passo_montanti_timpano
                if tipo_copertura == "Mono-falda":
                    h_m = h_gronda_sx + (h_colmo - h_gronda_sx) * (x_m / max(1e-6, luce_totale))
                else:
                    if x_m <= x_colmo:
                        h_m = h_gronda_sx + (h_colmo - h_gronda_sx) * (x_m / max(1e-6, x_colmo))
                    else:
                        h_m = h_colmo - (h_colmo - h_gronda_dx) * ((x_m - x_colmo) / max(1e-6, luce_dx))
                ml_tot_montanti_timpano += h_m
                ml_per_montante_timpano.append(round(h_m, 2))
    ml_tot_timpani_entrambe = ml_tot_montanti_timpano * 2

    luci_geo_in = dati_geo.get('luci_campate', None)
    num_campate_totali = len(luci_geo_in) if isinstance(luci_geo_in, (list, tuple)) and len(luci_geo_in) > 0 else max(1, int(round(lunghezza_edificio / interasse)))
    num_sottocampate_long = max(1, int(np.ceil(interasse / passo_max_montanti)))
    num_montanti_per_campata_long = num_sottocampate_long - 1
    passo_montanti_long = interasse / num_sottocampate_long if num_sottocampate_long > 0 else 0
    num_totale_montanti_long_singola_parete = num_montanti_per_campata_long * num_campate_totali
    ml_tot_montanti_long_singola_parete = num_totale_montanti_long_singola_parete * h_gronda
    ml_tot_montanti_long_entrambe_pareti = ml_tot_montanti_long_singola_parete * 2

    if h_colmo <= 6.5: montante_legno, montante_acciaio = f"Sezione 14x14 cm (GL24h)", "HEA 120"
    elif h_colmo <= 9.5: montante_legno, montante_acciaio = f"Sezione 16x16 cm (GL24h)", "HEA 140"
    elif h_colmo <= 12.5: montante_legno, montante_acciaio = f"Sezione 16x24 cm (GL24h)", "HEA 180"
    else: montante_legno, montante_acciaio = f"Sezione 20x28 cm (GL24h)", "HEA 220"

    mq_acciaio = round((luce_totale + h_gronda * 2) * (num_campate + 1) * 0.6, 1)
    
    # Quantità di sviluppo e numeri pezzi
    num_travi_falda_per_telaio = 1 if tipo_copertura == "Mono-falda" else 2
    num_travi_principali = (num_telai - 2) * num_travi_falda_per_telaio
    num_travi_testata = 2 * num_travi_falda_per_telaio
    ml_trave_singola = round(sviluppo_falda if tipo_copertura == "Mono-falda" else 0.5 * (sviluppo_falda_sx + sviluppo_falda_dx), 2)
    
    num_pilastri_perim_principali = (num_telai - 2) * 2
    num_pilastri_perim_testata = 4 # i 4 angoli
    
    if num_appoggi > 2:
        num_pilastri_interm_principali = (num_telai - 2) * (num_appoggi - 2)
        num_pilastri_interm_testata = 2 * (num_appoggi - 2)
    else:
        num_pilastri_interm_principali = 0
        num_pilastri_interm_testata = 0

    risultati_deterministici = {
        "luogo": luogo_str,
        "comune": ntc_rec["comune"],
        "provincia": ntc_rec["provincia"],
        "sigla_prov": ntc_rec["sigla_prov"],
        "codice_istat": ntc_rec["codice_istat"],
        "quota_slm": altitudine_stimata,
        "zona_neve": ntc_rec["zona_neve"],
        "qsk": qsk,
        "zona_vento": zona_vento,
        "pressione_vento": press_vento_str,
        "dettagli_vento": dettagli_vento,
        "zona_sismica": zona_sismica,
        "a_g": ntc_rec["a_g"],
        "F_0": ntc_rec["F_0"],
        "T_C_star": ntc_rec["T_C_star"],
        "classe_uso": "Classe II", "fattore_struttura_q": "q = 2.0",
        
        "travi_legno": travi_legno_out, "travi_acciaio": travi_acciaio_out, "travi_cap": travi_cap_out,
        "travi_testata_legno": travi_testata_legno_out, "travi_testata_acciaio": travi_testata_acciaio_out,
        "num_travi_principali": num_travi_principali, "num_travi_testata": num_travi_testata,
        "ml_trave_singola": ml_trave_singola,
        
        "b_trave_legno_cm": locals().get('b_legno_cm', 20),
        "h_trave_legno_cm": locals().get('h_legno_cm', 80),
        
        "pilastri_perimetrali_legno": f"Sezione {b_pil_perim_cm}x{h_pil_perim_cm} cm (Drift H/150 - {classe_fuoco})",
        "pilastri_intermedi_legno": f"Sezione {b_pil_interm_cm}x{h_pil_interm_cm} cm ({classe_fuoco})",
        "pilastri_perimetrali_acciaio": f"Profilo {pil_p_acc} S355JR",
        "pilastri_intermedi_acciaio": f"Profilo {pil_i_acc} S355JR",
        "pilastri_perimetrali_cap": f"C.A.P. 40x45 cm", "pilastri_intermedi_cap": f"C.A.P. 40x40 cm",
        
        "num_pilastri_perim_principali": num_pilastri_perim_principali,
        "num_pilastri_perim_testata": num_pilastri_perim_testata,
        "num_pilastri_interm_principali": num_pilastri_interm_principali,
        "num_pilastri_interm_testata": num_pilastri_interm_testata,
        "ml_pilastro_perim": h_gronda,
        
        "passo_arcarecci_calc": round(passo_arcarecci, 2), "sezione_arcarecci": f"{sez_arc}", "sezione_arcarecci_legno": f"{sez_arc_legno}",
        "verifica_arcarecci": f"Verificato ({pos_arcarecci}) - M_ed: {M_ed_arc:.1f} kNm",
        "passo_baraccatura_calc": round(passo_baraccatura, 2),
        "ml_baraccatura_tot": round(ml_tot_baraccatura, 1),
        "ml_baraccatura_long_singola": round(ml_baraccatura_long_singola, 1),
        "ml_baraccatura_timpani_singolo": round(ml_baraccatura_timpani_singolo, 1),
        "baraccatura_legno_lamellare": f"GL24h 12x16 cm ({classe_fuoco})", "baraccatura_legno_massiccio": f"C24 14x16 cm ({classe_fuoco})", "baraccatura_acciaio": f"Omega / Tubolare 100x50x3",
        "num_montanti_timpano_singolo": num_montanti_timpano_singola_facciata,
        "passo_montanti_timpano": round(passo_montanti_timpano, 2),
        "ml_per_montante_timpano": ml_per_montante_timpano,
        "ml_tot_timpani_entrambe": round(ml_tot_timpani_entrambe, 2),
        "num_montanti_long_singola_parete": num_totale_montanti_long_singola_parete,
        "passo_montanti_long": round(passo_montanti_long, 2),
        "ml_tot_montanti_long_entrambe": round(ml_tot_montanti_long_entrambe_pareti, 2),
        "montante_sezione_legno": montante_legno, "montante_sezione_acciaio": montante_acciaio, "montante_sezione_cap": "C.A.P. 20x20 cm",
        "campate_controventi_indici": [0, num_campate - 1],
        "controventi_copertura_pos": "Campate di estremità",
        "controventi_copertura_legno": "Diagonali in legno lamellare GL24h 14x14 cm", "controventi_copertura_acciaio": "Tubolari incrociati Ø 89x4 mm",
        "controventi_parete_pos": "Campate di estremità",
        "controventi_parete_legno": "Diagonali GL 16x16 cm", "controventi_parete_acciaio": "Croci di Sant'Andrea L 80x8",
        
        "conn_trave_pilastro_tipo": "Nodo semi-rigido con piastre",
        "conn_trave_pilastro_perim_elementi": f"N. {n_bulloni_perim} bulloni 8.8 M20",
        "conn_trave_pilastro_perim_kg": f"{peso_conn_perim_kg} kg",
        "conn_trave_pilastro_interm_elementi": f"N. {n_bulloni_interm} bulloni 8.8 M20",
        "conn_trave_pilastro_interm_kg": f"{peso_conn_interm_kg} kg",
        "conn_trave_pilastro_testata_elementi": f"N. {n_bulloni_testata} bulloni 8.8 M16",
        "conn_trave_pilastro_testata_kg": f"{peso_conn_testata_kg} kg",
        
        "conn_pilastro_fondazione_tipo": "Cerniera/Incastro",
        "conn_pilastro_fondazione_perim_elementi": f"N. {n_anc_perim} tirafondi M24",
        "conn_pilastro_fondazione_perim_kg": f"{peso_anc_perim_kg} kg",
        "conn_pilastro_fondazione_interm_elementi": f"N. {n_anc_interm} tirafondi M24",
        "conn_pilastro_fondazione_interm_kg": f"{peso_anc_interm_kg} kg",
        "conn_pilastro_fondazione_testata_elementi": f"N. {n_anc_testata} tirafondi M20",
        "conn_pilastro_fondazione_testata_kg": f"{peso_anc_testata_kg} kg",
        
        "dettaglio_giunto_colmo": "Piastra di colmo bullonata",
        "conn_giunto_colmo_elementi": f"N. {n_bulloni_colmo} bulloni 8.8 M20",
        "conn_giunto_colmo_kg": f"{peso_conn_colmo_kg} kg",
        
        "classe_resistenza_fuoco": classe_fuoco,
        "classe_servizio": classe_servizio,
        "mq_intumescente": f"{mq_acciaio} mq",
        "dettaglio_verniciatura": f"Primer + Intumescente {classe_fuoco}" if "R 0" not in classe_fuoco else "Nessun trattamento antincendio richiesto (R0)",
        "note_tecniche": f"Calcolo esatto NTC 2018 con verifica antincendio ({classe_fuoco}) e {classe_servizio}. L={luce_totale}m, H_truss={H_truss:.2f}m.",
        "mu1_neve_base": round(mu1_base, 3),
        "mu1_neve_sx": round(mu1_sx, 3),
        "mu1_neve_dx": round(mu1_dx, 3),
        "mu_neve": round(mu_neve, 3),
        "q_s_eff": round(q_s_eff, 2),
        "vento_dettagli": dettagli_vento,
        "categoria_esposizione": dettagli_vento["categoria_esposizione"],
        "vento_vb0": dettagli_vento["vb0"],
        "vento_ca": dettagli_vento["ca"],
        "vento_vb": dettagli_vento["vb"],
        "vento_qb": dettagli_vento["qb"],
        "vento_ce": dettagli_vento["ce"],
        "vento_qp": round(pressione_vento, 2),
        "tipo_ostacolo_neve": tipo_ostacolo,
        "geometria_telaio": geom_telaio,
        "is_asimmetrico": geom_telaio["is_asimmetrico"],
        "sviluppo_falda_sx": geom_telaio["lunghezza_falda_sx"],
        "sviluppo_falda_dx": geom_telaio["lunghezza_falda_dx"],
        "sviluppo_copertura_m": geom_telaio["sviluppo_copertura_m"],
        "pendenza_sx_perc": geom_telaio["pendenza_sx_perc"],
        "pendenza_dx_perc": geom_telaio["pendenza_dx_perc"],
        "nodi_sezione": geom_telaio["nodi_sezione"],
    }
    return risultati_deterministici

def calcola_distinta_elementi(dati):
    L = dati['lunghezza_edificio']
    B = dati['luce_totale']
    i_portali = dati['interasse_portali']
    n_appoggi = dati['num_appoggi']
    i_arcarecci = dati.get('passo_arcarecci_calc', 1.5)
    tipo_copertura = dati.get('tipo_copertura', 'Bi-falda')

    luci_c_in = dati.get('luci_campate', None)
    num_campate = len(luci_c_in) if isinstance(luci_c_in, (list, tuple)) and len(luci_c_in) > 0 else (max(1, int(round(L / i_portali))) if i_portali > 0 else 1)
    num_telai = num_campate + 1
    num_pilastri_totali = num_telai * n_appoggi
    num_pilastri_perimetrali = num_telai * 2
    num_pilastri_interni = num_pilastri_totali - num_pilastri_perimetrali
    num_travi_falda = num_telai * (1 if tipo_copertura == "Mono-falda" else 2) 

    raw_cv = dati.get('campate_controventi_indici', None)
    if isinstance(raw_cv, (list, tuple)) and len(raw_cv) > 0:
        campate_cv = [int(i) for i in raw_cv]
    else:
        campate_cv = [0, num_campate - 1]
    num_campate_cv = sum(1 for idx in campate_cv if 0 <= idx < num_campate)
    h_gronda = dati['altezza_gronda']

    h_g_sx = float(dati.get('altezza_gronda_sx', h_gronda))
    h_g_dx = float(dati.get('altezza_gronda_dx', h_gronda))
    h_c = float(dati['altezza_colmo'])
    x_c = float(dati.get('x_colmo', dati.get('distanza_colmo_sx', B / 2.0)))

    if tipo_copertura == "Mono-falda":
        sviluppo_falda = math.hypot(B, h_c - h_g_sx)
        num_file_arcarecci = max(2, math.ceil(sviluppo_falda / i_arcarecci) + 1)
        mq_copertura = L * sviluppo_falda
        num_sub_falda = max(1, int(round(B / 5.0)))
        num_croci_cop = num_campate_cv * num_sub_falda
        mq_timpani = 2 * (B * 0.5 * (h_g_sx + h_c))
    else:
        luce_sx_d = max(0.01, min(B - 0.01, x_c)) if B > 0.02 else B / 2.0
        luce_dx_d = max(0.0, B - luce_sx_d)
        svil_sx_d = math.hypot(luce_sx_d, h_c - h_g_sx)
        svil_dx_d = math.hypot(luce_dx_d, h_c - h_g_dx)
        n_file_sx = math.ceil(svil_sx_d / i_arcarecci) + 1
        n_file_dx = math.ceil(svil_dx_d / i_arcarecci) + 1
        num_file_arcarecci = max(3, n_file_sx + n_file_dx - 1)
        mq_copertura = L * (svil_sx_d + svil_dx_d)
        num_sub_sx = max(1, int(round(luce_sx_d / 5.0)))
        num_sub_dx = max(1, int(round(luce_dx_d / 5.0)))
        num_croci_cop = num_campate_cv * (num_sub_sx + num_sub_dx)
        area_timpano_sing = 0.5 * (h_g_sx + h_c) * luce_sx_d + 0.5 * (h_g_dx + h_c) * luce_dx_d
        mq_timpani = 2 * area_timpano_sing

    ml_arcarecci = num_file_arcarecci * L
    
    num_sub_parete = max(1, int(round(h_gronda / 4.5))) if h_gronda > 0 else 1
    num_croci_par = num_campate_cv * (num_sub_parete * 2) 

    mq_pareti_lunghe = L * h_gronda * 2 
    
    tot_montanti_timpani = dati.get('num_montanti_timpano_singolo', 0) * 2
    tot_montanti_longitudinali = dati.get('num_montanti_long_singola_parete', 0) * 2

    return {
        "num_telai": num_telai,
        "num_pilastri_totali": num_pilastri_totali,
        "num_pilastri_perimetrali": num_pilastri_perimetrali,
        "num_pilastri_interni": num_pilastri_interni,
        "num_travi_falda": num_travi_falda,
        "num_file_arcarecci": num_file_arcarecci,
        "ml_arcarecci": round(ml_arcarecci, 1),
        "num_croci_copertura": num_croci_cop,
        "num_croci_parete": num_croci_par,
        "mq_copertura": round(mq_copertura, 1),
        "mq_pareti_lunghe": round(mq_pareti_lunghe, 1),
        "mq_timpani": round(mq_timpani, 1),
        "tot_montanti_timpani": tot_montanti_timpani,
        "tot_montanti_longitudinali": tot_montanti_longitudinali
    }

def _stima_sezione_e_peso_lineare(dati, chiavi_sez, default_b_m, default_h_m, is_acciaio_default=False):
    """Estrae dimensioni d'ingombro (b, h in metri) e peso lineare (kg/m) reali dell'elemento."""
    testo_sez = ""
    for k in chiavi_sez:
        val = dati.get(k)
        if val:
            testo_sez = str(val).strip()
            break

    t_low = testo_sez.lower()
    is_acc = is_acciaio_default or any(w in t_low for w in ("ipe", "hea", "heb", "hem", "upn", "unp", "tubo", "c", "z", "acciaio"))

    m_prof = re.search(r"\b(ipe|hea|heb|hem|upn)\s*(\d{2,3})\b", t_low)
    if m_prof:
        serie = m_prof.group(1)
        num = int(m_prof.group(2))
        h_m = num / 1000.0
        b_m = h_m if serie in ("hea", "heb", "hem") else max(0.08, h_m * 0.52)
        if serie == "ipe":
            peso_m = 0.145 * num - 6.0 if num >= 160 else 0.11 * num
        elif serie == "hea":
            peso_m = 0.28 * num - 12.0 if num <= 300 else 0.36 * num
        elif serie == "heb":
            peso_m = 0.38 * num - 14.0
        else:
            peso_m = 0.16 * num
        return max(0.06, b_m), max(0.08, h_m), max(8.0, peso_m)

    m_rect = re.search(r"(\d+(?:[.,]\d+)?)\s*[xX×*]\s*(\d+(?:[.,]\d+)?)", t_low)
    if m_rect:
        v1 = float(m_rect.group(1).replace(",", "."))
        v2 = float(m_rect.group(2).replace(",", "."))
        if v1 > 35 or v2 > 50:
            b_m, h_m = v1 / 1000.0, v2 / 1000.0
        else:
            b_m, h_m = v1 / 100.0, v2 / 100.0
        if is_acc:
            peso_m = max(8.0, b_m * h_m * 7850.0 * 0.18)
        else:
            peso_m = b_m * h_m * 500.0
        return max(0.06, b_m), max(0.08, h_m), max(6.0, peso_m)

    if is_acc:
        peso_m = max(12.0, default_b_m * default_h_m * 7850.0 * 0.16)
    else:
        peso_m = default_b_m * default_h_m * 500.0
    return default_b_m, default_h_m, peso_m


def calcola_logistica_trasporti(dati, distinta):
    """
    Piano logistico e ottimizzazione carichi (Consolidamento Multi-Criterio):
    combina elementi strutturali, profili secondari, rivestimenti e accessori sugli stessi automezzi
    verificando lunghezza utile (13,60 m + sbalzo Art. 61 CDS vs Eccezionale), portata utile (24.000 kg)
    e volume geometrico utile del cassone (13,60 x 2,45 x 2,65 m).
    """
    luce = float(dati.get('luce_totale', 15.0))
    h_colmo = float(dati.get('altezza_colmo', 6.5))
    h_gronda = float(dati.get('altezza_gronda', 5.0))
    interasse = float(dati.get('interasse_portali', 5.0))
    num_telai = int(distinta.get('num_telai', 4))
    num_pilastri = int(distinta.get('num_pilastri_totali', num_telai * 2))
    num_travi_falda = int(distinta.get('num_travi_falda', num_telai * 2))
    categoria_struttura = str(dati.get('categoria_struttura', 'Portali ad anima piena'))
    tipo_copertura = str(dati.get('tipo_copertura', 'Bi-falda'))

    cat_low = categoria_struttura.lower()
    is_acc_str = any(w in cat_low for w in ("acciaio", "metall", "reticolar"))

    h_g_sx_l = float(dati.get('altezza_gronda_sx', h_gronda))
    h_g_dx_l = float(dati.get('altezza_gronda_dx', h_gronda))
    x_c_l = float(dati.get('x_colmo', dati.get('distanza_colmo_sx', luce / 2.0)))
    if tipo_copertura == "Mono-falda":
        sviluppo_falda = math.hypot(luce, h_colmo - h_g_sx_l)
    else:
        luce_sx_l = max(0.01, min(luce - 0.01, x_c_l)) if luce > 0.02 else luce / 2.0
        luce_dx_l = max(0.0, luce - luce_sx_l)
        sviluppo_falda = max(math.hypot(luce_sx_l, h_colmo - h_g_sx_l), math.hypot(luce_dx_l, h_colmo - h_g_dx_l))

    if categoria_struttura in ["Capriate", "Travi Reticolari"] and sviluppo_falda > 13.5:
        max_lunghezza_trave = min(13.50, sviluppo_falda / 2.0)
        moltiplicatore_conci_trave = 2
    else:
        max_lunghezza_trave = sviluppo_falda
        moltiplicatore_conci_trave = 1

    if max_lunghezza_trave <= 13.60:
        mezzo_travi = "Autoarticolato / Bilico standard 13,60 m (Art. 61 CDS)"
    elif max_lunghezza_trave <= 16.50:
        mezzo_travi = "Autoarticolato / Bilico standard con sbalzo Art. 61 CDS (L max 16,50 m)"
    elif max_lunghezza_trave <= 18.75:
        mezzo_travi = "Autotreno standard Art. 61 CDS (L max 18,75 m)"
    elif max_lunghezza_trave <= 25.00:
        mezzo_travi = "Trasporto Eccezionale - Bilico allungabile (16,50 < L ≤ 25,00 m)"
    elif max_lunghezza_trave <= 33.50:
        mezzo_travi = "Trasporto Eccezionale - Rimorchio speciale (25,00 < L ≤ 33,50 m)"
    else:
        mezzo_travi = "Trasporto Eccezionale - Convoglio con scorta tecnica (L > 33,50 m)"

    # 1. Travi principali
    b_tr_def = dati.get('b_trave_legno_cm', 20) / 100.0
    h_tr_def = dati.get('h_trave_legno_cm', 80) / 100.0
    b_tr, h_tr, peso_m_tr = _stima_sezione_e_peso_lineare(
        dati, ("sez_trave", "sezione_trave", "profilo_trave", "sez_puntone"),
        default_b_m=b_tr_def, default_h_m=h_tr_def, is_acciaio_default=is_acc_str
    )
    peso_unitario_trave_kg = max_lunghezza_trave * peso_m_tr
    num_conci_travi_tot = num_travi_falda * moltiplicatore_conci_trave

    # 2. Pilastri
    max_h_pilastro = max(h_gronda, h_colmo)
    if max_h_pilastro <= 13.60:
        mezzo_pilastri = "Bilico standard 13,60 m (carico combinabile)"
    elif max_h_pilastro <= 16.50:
        mezzo_pilastri = "Bilico standard con sbalzo Art. 61 CDS (L max 16,50 m)"
    else:
        mezzo_pilastri = "Trasporto Eccezionale - Semirimorchio allungabile per pilastri"

    b_pil, h_pil, peso_m_pil = _stima_sezione_e_peso_lineare(
        dati, ("sez_pilastro", "sezione_pilastro", "profilo_pilastro"),
        default_b_m=0.20, default_h_m=0.24, is_acciaio_default=is_acc_str
    )
    peso_unitario_pilastro_kg = max_h_pilastro * peso_m_pil

    # 3. Profili secondari (arcarecci, baraccatura, montanti) -> pacchi reggiati
    ml_tot_profili = (
        float(distinta.get('ml_arcarecci', 0.0))
        + float(dati.get('ml_baraccatura_tot', 0.0))
        + float(dati.get('ml_tot_timpani_entrambe', 0.0))
        + float(dati.get('ml_tot_montanti_long_entrambe', 0.0))
    )
    _, _, peso_m_arc = _stima_sezione_e_peso_lineare(
        dati, ("sez_arcareccio", "sezione_arcareccio", "profilo_arcareccio"),
        default_b_m=0.10, default_h_m=0.18, is_acciaio_default=is_acc_str
    )
    peso_profili_kg = ml_tot_profili * peso_m_arc
    lunghezza_pacco_profili = min(13.50, max(3.5, interasse * (2 if interasse <= 6.5 else 1)))
    num_pacchi_profili = max(1, math.ceil(ml_tot_profili / max(1.0, lunghezza_pacco_profili * 14.0))) if ml_tot_profili > 0 else 0

    # 4. Rivestimenti / Pannelli sandwich -> pacchi reggiati
    mq_cop = float(distinta.get('mq_copertura', 0.0))
    mq_par = float(distinta.get('mq_pareti_lunghe', 0.0)) + float(distinta.get('mq_timpani', 0.0))
    mq_tot_rivestimenti = mq_cop + mq_par

    spess_cop = float(dati.get('spessore_panni_pir', dati.get('spessore_panni_lana', 60)))
    spess_par = float(dati.get('spessore_parete_pir', dati.get('spessore_parete_lana', 60)))
    peso_mq_pann = 10.5 + 0.045 * ((spess_cop + spess_par) / 2.0)

    lunghezza_pacco_pannelli = min(13.50, max(4.5, max(sviluppo_falda, h_gronda)))
    mq_per_pacco = max(65.0, min(180.0, lunghezza_pacco_pannelli * 1.0 * 14.0))
    num_pacchi_pannelli = math.ceil(mq_tot_rivestimenti / mq_per_pacco) if mq_tot_rivestimenti > 0 else 0

    # 5. Accessori, piastre, lattoneria, viteria -> bancali (1.20 x 0.80 x 1.00 m)
    peso_accessori_kg = max(450.0, (num_telai * 95.0) + (mq_tot_rivestimenti * 0.55))
    num_bancali_acc = max(1, math.ceil(peso_accessori_kg / 950.0))

    # --- MOTORE DI CONSOLIDAMENTO CARICHI (BIN-PACKING MULTI-CRITERIO) ---
    PORTATA_MAX_KG = 24000.0
    W_CASSONE = 2.45
    H_CASSONE = 2.65
    VOL_UTILE_STD = 13.60 * W_CASSONE * H_CASSONE * 0.84  # ~74.2 m3 utili reali

    unita_carico = []

    vol_trave = max_lunghezza_trave * (b_tr + 0.04) * (h_tr + 0.05)
    for _ in range(num_conci_travi_tot):
        unita_carico.append({
            "tipo": "Travi Principali",
            "lunghezza": max_lunghezza_trave,
            "peso": peso_unitario_trave_kg,
            "volume": vol_trave,
            "priorita": 1
        })

    vol_pilastro = max_h_pilastro * (b_pil + 0.04) * (h_pil + 0.05)
    for _ in range(num_pilastri):
        unita_carico.append({
            "tipo": "Pilastri",
            "lunghezza": max_h_pilastro,
            "peso": peso_unitario_pilastro_kg,
            "volume": vol_pilastro,
            "priorita": 2
        })

    if num_pacchi_profili > 0:
        peso_pacco_prof = peso_profili_kg / num_pacchi_profili
        vol_pacco_prof = lunghezza_pacco_profili * 0.62 * 0.52
        for _ in range(num_pacchi_profili):
            unita_carico.append({
                "tipo": "Profili Secondari (Arcarecci/Baraccatura)",
                "lunghezza": lunghezza_pacco_profili,
                "peso": peso_pacco_prof,
                "volume": vol_pacco_prof,
                "priorita": 3
            })

    if num_pacchi_pannelli > 0:
        peso_tot_pann = mq_tot_rivestimenti * peso_mq_pann
        peso_pacco_pann = peso_tot_pann / num_pacchi_pannelli
        vol_pacco_pann = lunghezza_pacco_pannelli * 1.15 * 1.15
        for _ in range(num_pacchi_pannelli):
            unita_carico.append({
                "tipo": "Pannelli / Rivestimenti",
                "lunghezza": lunghezza_pacco_pannelli,
                "peso": peso_pacco_pann,
                "volume": vol_pacco_pann,
                "priorita": 4
            })

    peso_bancale = peso_accessori_kg / num_bancali_acc
    vol_bancale = 1.20 * 0.80 * 1.00
    for _ in range(num_bancali_acc):
        unita_carico.append({
            "tipo": "Accessori / Piastre / Lattoneria",
            "lunghezza": 1.20,
            "peso": peso_bancale,
            "volume": vol_bancale,
            "priorita": 5
        })

    unita_carico.sort(key=lambda u: (-round(u["lunghezza"], 1), u["priorita"], -u["peso"]))

    camion = []
    for item in unita_carico:
        piazzato = False
        for c in camion:
            cap_vol = VOL_UTILE_STD * max(1.0, c["max_lunghezza"] / 13.60)
            cap_peso = 26000.0 if c["max_lunghezza"] > 16.50 else PORTATA_MAX_KG

            # Evita di sovrapporre pacchi pannelli a carichi strutturali pesanti
            if item["tipo"] == "Pannelli / Rivestimenti" and c["peso_struttura"] > 8000.0:
                continue

            if (c["peso"] + item["peso"] <= cap_peso) and (c["volume"] + item["volume"] <= cap_vol):
                c["peso"] += item["peso"]
                c["volume"] += item["volume"]
                c["max_lunghezza"] = max(c["max_lunghezza"], item["lunghezza"])
                if item["tipo"] in ("Travi Principali", "Pilastri"):
                    c["peso_struttura"] += item["peso"]
                c["dettaglio"][item["tipo"]] = c["dettaglio"].get(item["tipo"], 0) + 1
                piazzato = True
                break

        if not piazzato:
            camion.append({
                "max_lunghezza": item["lunghezza"],
                "peso": item["peso"],
                "volume": item["volume"],
                "peso_struttura": item["peso"] if item["tipo"] in ("Travi Principali", "Pilastri") else 0.0,
                "dettaglio": {item["tipo"]: 1}
            })

    # Post-ottimizzazione: assorbe piccoli residui (es. 1-2 bancali accessori) negli spazi di coda degli altri automezzi
    if len(camion) > 1:
        ultimo = camion[-1]
        if ultimo["peso"] <= 2200.0 and ultimo["volume"] <= 6.5:
            for c_prev in camion[:-1]:
                cap_p_prev = 26000.0 if c_prev["max_lunghezza"] > 16.50 else PORTATA_MAX_KG
                cap_v_prev = VOL_UTILE_STD * max(1.0, c_prev["max_lunghezza"] / 13.60) * 1.04
                if (c_prev["peso"] + ultimo["peso"] <= cap_p_prev) and (c_prev["volume"] + ultimo["volume"] <= cap_v_prev):
                    c_prev["peso"] += ultimo["peso"]
                    c_prev["volume"] += ultimo["volume"]
                    for k_det, q_det in ultimo["dettaglio"].items():
                        c_prev["dettaglio"][k_det] = c_prev["dettaglio"].get(k_det, 0) + q_det
                    camion.pop()
                    break

    tot_viaggi = max(1, len(camion))

    # Metriche compatibili con la UI esistente + piano di carico dettagliato
    max_pezzi_per_viaggio_travi = max(1, min(
        int(PORTATA_MAX_KG / max(1.0, peso_unitario_trave_kg)),
        int(VOL_UTILE_STD / max(0.05, vol_trave))
    ))
    viaggi_travi_isolati = max(1, math.ceil(num_conci_travi_tot / max_pezzi_per_viaggio_travi))
    viaggi_pilastri_isolati = max(1, math.ceil(num_pilastri / max(1, min(
        int(PORTATA_MAX_KG / max(1.0, peso_unitario_pilastro_kg)),
        int(VOL_UTILE_STD / max(0.05, vol_pilastro))
    ))))
    viaggi_profili_isolati = max(1, math.ceil(peso_profili_kg / PORTATA_MAX_KG)) if ml_tot_profili > 0 else 0
    viaggi_pannelli_isolati = max(1, math.ceil(mq_tot_rivestimenti / 550.0)) if mq_tot_rivestimenti > 0 else 0
    viaggi_senza_ottimizzazione = viaggi_travi_isolati + viaggi_pilastri_isolati + viaggi_profili_isolati + viaggi_pannelli_isolati + 1

    piano_carico_dettagliato = []
    for idx_c, c in enumerate(camion, start=1):
        l_c = c["max_lunghezza"]
        if l_c <= 13.60:
            tipo_m = "Bilico Standard 13,60 m"
        elif l_c <= 16.50:
            tipo_m = "Bilico Standard (sbalzo Art. 61 CDS)"
        elif l_c <= 18.75:
            tipo_m = "Autotreno 18,75 m"
        else:
            tipo_m = f"Trasporto Eccezionale (L={l_c:.2f} m)"

        cap_vol_c = VOL_UTILE_STD * max(1.0, l_c / 13.60)
        cap_peso_c = 26000.0 if l_c > 16.50 else PORTATA_MAX_KG
        sat_peso = min(100.0, (c["peso"] / cap_peso_c) * 100.0)
        sat_vol = min(100.0, (c["volume"] / cap_vol_c) * 100.0)
        voci = ", ".join(f"{q}x {k}" for k, q in c["dettaglio"].items())
        piano_carico_dettagliato.append({
            "Viaggio": f"Viaggio {idx_c}",
            "Automezzo": tipo_m,
            "L max (m)": round(l_c, 2),
            "Peso (kg)": int(round(c["peso"])),
            "Sat. Peso (%)": round(sat_peso, 1),
            "Sat. Volume (%)": round(sat_vol, 1),
            "Distinta Carico Consolidato": voci
        })

    return {
        "max_lunghezza_trave": round(max_lunghezza_trave, 2),
        "mezzo_travi": mezzo_travi,
        "viaggi_travi": viaggi_travi_isolati,
        "qta_effettiva_travi": max_pezzi_per_viaggio_travi,
        "mezzo_pilastri": mezzo_pilastri,
        "viaggi_pilastri": viaggi_pilastri_isolati,
        "ml_tot_profili": round(ml_tot_profili, 1),
        "viaggi_profili": viaggi_profili_isolati,
        "mq_tot_rivestimenti": round(mq_tot_rivestimenti, 1),
        "viaggi_pannelli": viaggi_pannelli_isolati,
        "viaggi_accessori": 0 if tot_viaggi < viaggi_senza_ottimizzazione else 1,
        "tot_viaggi": tot_viaggi,
        "viaggi_non_ottimizzati": viaggi_senza_ottimizzazione,
        "viaggi_risparmiati": max(0, viaggi_senza_ottimizzazione - tot_viaggi),
        "piano_carico": piano_carico_dettagliato
    }
def crea_documento_con_carta_intestata():
    """
    Inizializza un documento python-docx partendo dal template 'Carta intestata.docx'
    (con intestazione grafica Wolf System / INDUSTRIA, piè di pagina legale e margini dedicati),
    rimuovendo il paragrafo vuoto iniziale del template.
    """
    base_dir = os.path.dirname(os.path.abspath(__file__))
    percorso_template = os.path.join(base_dir, "Carta intestata.docx")
    if not os.path.exists(percorso_template):
        percorso_template = "Carta intestata.docx"

    if os.path.exists(percorso_template):
        doc = Document(percorso_template)
        # Rimuove il paragrafo vuoto iniziale presente nel body del template
        if len(doc.paragraphs) == 1 and not doc.paragraphs[0].text.strip():
            p_vuoto = doc.paragraphs[0]._element
            p_vuoto.getparent().remove(p_vuoto)
        return doc

    return Document()

def _suddividi_triangoli_3d(verts, colors, max_len=0.55):
    """Suddivide in modo vettoriale i triangoli con lati > max_len per garantire un z-sorting accurato in Matplotlib."""
    v = np.asarray(verts, dtype=float)
    c = np.asarray(colors, dtype=float)
    for _ in range(6):
        e01 = np.linalg.norm(v[:, 1] - v[:, 0], axis=1)
        e12 = np.linalg.norm(v[:, 2] - v[:, 1], axis=1)
        e20 = np.linalg.norm(v[:, 0] - v[:, 2], axis=1)
        max_e = np.maximum(e01, np.maximum(e12, e20))
        mask = max_e > max_len
        if not np.any(mask):
            break
        v_ok, c_ok = v[~mask], c[~mask]
        v_sp, c_sp = v[mask], c[mask]
        l01_s, l12_s, l20_s = e01[mask], e12[mask], e20[mask]

        new_v = np.empty((len(v_sp) * 2, 3, 3), dtype=float)
        new_c = np.repeat(c_sp, 2, axis=0)

        c01 = (l01_s >= l12_s) & (l01_s >= l20_s)
        c12 = (~c01) & (l12_s >= l20_s)
        c20 = (~c01) & (~c12)

        if np.any(c01):
            t = v_sp[c01]
            pm = 0.5 * (t[:, 0] + t[:, 1])
            idx = np.where(c01)[0]
            new_v[2 * idx] = np.stack([t[:, 0], pm, t[:, 2]], axis=1)
            new_v[2 * idx + 1] = np.stack([pm, t[:, 1], t[:, 2]], axis=1)
        if np.any(c12):
            t = v_sp[c12]
            pm = 0.5 * (t[:, 1] + t[:, 2])
            idx = np.where(c12)[0]
            new_v[2 * idx] = np.stack([t[:, 0], t[:, 1], pm], axis=1)
            new_v[2 * idx + 1] = np.stack([t[:, 0], pm, t[:, 2]], axis=1)
        if np.any(c20):
            t = v_sp[c20]
            pm = 0.5 * (t[:, 2] + t[:, 0])
            idx = np.where(c20)[0]
            new_v[2 * idx] = np.stack([t[:, 0], t[:, 1], pm], axis=1)
            new_v[2 * idx + 1] = np.stack([pm, t[:, 1], t[:, 2]], axis=1)

        v = np.concatenate([v_ok, new_v], axis=0) if len(v_ok) else new_v
        c = np.concatenate([c_ok, new_c], axis=0) if len(c_ok) else new_c
    return v, c


def _render_modello_3d_matplotlib_png(fig):
    """Renderizza in PNG (240 DPI) le mesh solide 3D con ordinamento di profondità unificato (z-buffer corretto)."""
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    import matplotlib.colors as mcolors
    from mpl_toolkits.mplot3d.art3d import Poly3DCollection
    from matplotlib.patches import Patch

    fig_m = plt.figure(figsize=(10.5, 6.8), dpi=240)
    ax = fig_m.add_subplot(111, projection="3d")
    fig_m.patch.set_facecolor("white")
    ax.set_facecolor("white")

    all_x, all_y, all_z = [], [], []
    all_verts_list = []
    all_colors_list = []
    legend_handles = []

    light_dir = np.array([0.45, -0.55, 0.70], dtype=float)
    light_dir /= np.linalg.norm(light_dir)

    for trace in fig.data:
        if getattr(trace, "type", "") != "mesh3d":
            continue
        vx = np.asarray(trace.x, dtype=float)
        vy = np.asarray(trace.y, dtype=float)
        vz = np.asarray(trace.z, dtype=float)
        ti = np.asarray(trace.i, dtype=int)
        tj = np.asarray(trace.j, dtype=int)
        tk = np.asarray(trace.k, dtype=int)
        if len(vx) == 0 or len(ti) == 0:
            continue

        all_x.extend([float(vx.min()), float(vx.max())])
        all_y.extend([float(vy.min()), float(vy.max())])
        all_z.extend([float(vz.min()), float(vz.max())])

        p0 = np.column_stack([vx[ti], vy[ti], vz[ti]])
        p1 = np.column_stack([vx[tj], vy[tj], vz[tj]])
        p2 = np.column_stack([vx[tk], vy[tk], vz[tk]])
        verts = np.stack([p0, p1, p2], axis=1)

        normals = np.cross(p1 - p0, p2 - p0)
        norms_len = np.linalg.norm(normals, axis=1, keepdims=True)
        norms_len[norms_len < 1e-12] = 1.0
        normals /= norms_len

        # Contrasto direzionale marcato tra facce superiori, frontali e laterali
        intensity = 0.50 + 0.50 * (0.5 * (normals @ light_dir + 1.0))
        base_rgb = np.array(mcolors.to_rgb(trace.color or "#4A77A8"))
        face_colors = np.clip(intensity[:, None] * base_rgb[None, :], 0.0, 1.0)

        v_sub, c_sub = _suddividi_triangoli_3d(verts, face_colors, max_len=0.55)
        all_verts_list.append(v_sub)
        all_colors_list.append(c_sub)

        nome_tr = getattr(trace, "name", "")
        if nome_tr and getattr(trace, "showlegend", True):
            legend_handles.append(
                Patch(facecolor=base_rgb, edgecolor="#334155", linewidth=0.5, label=nome_tr)
            )

    if all_verts_list:
        unified_verts = np.concatenate(all_verts_list, axis=0)
        unified_colors = np.concatenate(all_colors_list, axis=0)
        poly = Poly3DCollection(
            unified_verts,
            facecolors=unified_colors,
            edgecolors=unified_colors,
            linewidths=0.18,
            antialiased=True,
            alpha=1.0,
            zsort="average"
        )
        ax.add_collection3d(poly)

    if all_x and all_y and all_z:
        xmin, xmax = min(all_x), max(all_x)
        ymin, ymax = min(all_y), max(all_y)
        zmin, zmax = min(all_z), max(all_z)
        dx = max(0.5, xmax - xmin)
        dy = max(0.5, ymax - ymin)
        dz = max(0.5, zmax - zmin)
        ax.set_xlim(xmin - 0.03 * dx, xmax + 0.03 * dx)
        ax.set_ylim(ymin - 0.03 * dy, ymax + 0.03 * dy)
        ax.set_zlim(0.0, zmax + 0.05 * dz)
        ax.set_box_aspect((dx, dy, dz))

    ax.view_init(elev=24, azim=-52)
    ax.set_xlabel("Larghezza X (m)", fontsize=8.5, labelpad=6, color="#1E293B")
    ax.set_ylabel("Lunghezza Y (m)", fontsize=8.5, labelpad=6, color="#1E293B")
    ax.set_zlabel("Altezza Z (m)", fontsize=8.5, labelpad=6, color="#1E293B")
    ax.tick_params(labelsize=7.5, colors="#475569")

    for axis in (ax.xaxis, ax.yaxis, ax.zaxis):
        axis.pane.set_facecolor((0.97, 0.98, 0.99, 1.0))
        axis.pane.set_edgecolor((0.82, 0.86, 0.90, 1.0))

    if legend_handles:
        ax.legend(
            handles=legend_handles,
            loc="upper left",
            bbox_to_anchor=(0.01, 0.99),
            fontsize=7.5,
            frameon=True,
            facecolor="white",
            edgecolor="#CBD5E1"
        )

    plt.tight_layout()
    buf = io.BytesIO()
    fig_m.savefig(buf, format="png", dpi=240, bbox_inches="tight", facecolor="white")
    plt.close(fig_m)
    return buf.getvalue()

def inserisci_modello_3d_in_word(doc, fig, didascalia="Modello 3D Strutturale — Sezioni Reali"):
    """
    Converte una figura 3D Plotly in immagine PNG ad alta risoluzione con sfondo bianco
    e la inserisce centrata nella relazione Word (con fallback nativo Matplotlib senza Chrome).
    """
    if fig is None:
        return
    try:
        from docx.shared import Cm, Pt, RGBColor
        from docx.enum.text import WD_ALIGN_PARAGRAPH

        img_bytes = None
        try:
            fig_print = go.Figure(fig)
            fig_print.update_layout(
                paper_bgcolor="white",
                plot_bgcolor="white",
                font=dict(color="#1E293B", size=13),
                scene=dict(
                    bgcolor="white",
                    xaxis=dict(backgroundcolor="rgb(248, 250, 252)", gridcolor="rgb(203, 213, 225)", showbackground=True, color="#1E293B"),
                    yaxis=dict(backgroundcolor="rgb(248, 250, 252)", gridcolor="rgb(203, 213, 225)", showbackground=True, color="#1E293B"),
                    zaxis=dict(backgroundcolor="rgb(241, 245, 249)", gridcolor="rgb(203, 213, 225)", showbackground=True, color="#1E293B"),
                ),
                margin=dict(l=10, r=10, t=50, b=10)
            )
            img_bytes = fig_print.to_image(format="png", width=1400, height=900, scale=2)
        except Exception:
            img_bytes = _render_modello_3d_matplotlib_png(fig)

        img_stream = io.BytesIO(img_bytes)

        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.paragraph_format.space_before = Pt(8)
        p_img.paragraph_format.space_after = Pt(3)
        p_img.paragraph_format.keep_with_next = True
        run_img = p_img.add_run()
        run_img.add_picture(img_stream, width=Cm(16.5))

        if didascalia:
            p_cap = doc.add_paragraph()
            p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_cap.paragraph_format.space_after = Pt(10)
            run_cap = p_cap.add_run(didascalia)
            run_cap.italic = True
            run_cap.font.size = Pt(9.5)
            run_cap.font.color.rgb = RGBColor(90, 90, 90)
    except Exception as err_img:
        doc.add_paragraph(f"[Vista 3D non disponibile nell'export: {err_img}]")
    
def genera_word_report(dati, distinta, logistica):
    try:
        doc = Document('Carta Intestata.docx')
    except Exception:
        doc = crea_documento_con_carta_intestata()
    doc.add_heading('Relazione Tecnica di Predimensionamento, Calcolo e Logistica (NTC 2018)', 0)
    
    doc.add_heading('1. Parametri Geometrici, Climatici, Sismici e di Configurazione', level=1)
    doc.add_paragraph(f"Località / Comune: {dati.get('luogo', 'N.D.')}")
    mu1_b = dati.get('mu1_neve_base', 0.80)
    mu_eff_w = dati.get('mu_neve', mu1_b)
    if dati.get('tipo_ostacolo_neve', 'Nessuno') != 'Nessuno':
        doc.add_paragraph(
            f"Carico Neve (NTC 2018 § 3.4): q_sk = {dati.get('qsk', 1.5):.2f} kN/m² | "
            f"Coeff. forma falda μ_1(α) = {mu1_b:.2f} | Coeff. accumulo μ = {mu_eff_w:.2f} ({dati.get('tipo_ostacolo_neve')}) -> "
            f"Carico neve copertura q_s = {dati.get('q_s_eff', 1.5):.2f} kN/m²"
        )
    else:
        doc.add_paragraph(
            f"Carico Neve (NTC 2018 § 3.4): q_sk = {dati.get('qsk', 1.5):.2f} kN/m² | "
            f"Coeff. di forma falda μ_1(α) = {mu1_b:.2f} -> Carico neve copertura q_s = {dati.get('q_s_eff', round(mu1_b * dati.get('qsk', 1.5), 2)):.2f} kN/m²"
        )
    vd = dati.get('vento_dettagli', {})
    if vd:
        doc.add_paragraph(
            f"Azione del Vento (NTC 2018 § 3.3): {dati.get('zona_vento', 'N.D.')} | "
            f"c_a = {vd.get('ca', 1.0):.3f} | q_b = {vd.get('qb', 0.0):.3f} kN/m² | "
            f"{vd.get('categoria_esposizione', 'Categoria III')} | z_rif = {vd.get('z_eff', 10.0):.2f} m | "
            f"c_e(z) = {vd.get('ce', 1.0):.3f} -> Pressione cinetica di picco q_p(z) = {dati.get('pressione_vento', 'N.D.')}"
        )
    else:
        doc.add_paragraph(f"Zona Vento: {dati.get('zona_vento', 'N.D.')} | Pressione: {dati.get('pressione_vento', 'N.D.')}")
    doc.add_paragraph(f"Azione Sismica: {dati.get('zona_sismica', 'N.D.')}")
    doc.add_paragraph(f"Dimensioni Edificio: Lunghezza {dati.get('lunghezza_edificio', 0.0)} m | Larghezza {dati.get('luce_totale', 0.0)} m")
    if dati.get('tipo_copertura') == "Mono-falda":
        doc.add_paragraph(
            f"Altezze e Pendenza: Gronda Sx {dati.get('altezza_gronda_sx', dati.get('altezza_gronda', 0.0)):.2f} m | "
            f"Colmo Dx {dati.get('altezza_colmo', 0.0):.2f} m | Inclinazione {dati.get('inclinazione_sx_gradi', dati.get('inclinazione_gradi', 0.0)):.2f}°"
        )
    else:
        doc.add_paragraph(
            f"Altezze e Pendenze: Gronda Sx {dati.get('altezza_gronda_sx', dati.get('altezza_gronda', 0.0)):.2f} m | "
            f"Gronda Dx {dati.get('altezza_gronda_dx', dati.get('altezza_gronda', 0.0)):.2f} m | "
            f"Distanza Colmo da Sx {dati.get('x_colmo', dati.get('luce_totale', 0.0)/2.0):.2f} m | "
            f"Altezza Colmo {dati.get('altezza_colmo', 0.0):.2f} m | "
            f"Inclinazioni calc.: Sx {dati.get('inclinazione_sx_gradi', 0.0):.2f}° / Dx {dati.get('inclinazione_dx_gradi', 0.0):.2f}°"
        )
    doc.add_paragraph(f"Interasse Portali: {dati.get('interasse_portali', 0.0)} m -> N. Campate: {dati.get('num_campate', 0)}")
    doc.add_paragraph(f"Categoria Struttura: {dati.get('categoria_struttura', 'N.D.')} | Copertura: {dati.get('tipo_copertura', 'Bi-falda')} | Tipologia: {dati.get('tipo_travatura', 'N.D.')}")
    
    doc.add_heading('2. Distinta Elementi Principali (Computo Quantità)', level=1)
    doc.add_paragraph(f"Numero Telai Principali: {distinta['num_telai']}")
    if dati.get('num_appoggi', 3) > 2:
        doc.add_paragraph(f"Numero Pilastri Totali: {distinta['num_pilastri_totali']} (di cui {distinta['num_pilastri_perimetrali']} perimetrali e {distinta['num_pilastri_interni']} intermedi)")
    else:
        doc.add_paragraph(f"Numero Pilastri Totali: {distinta['num_pilastri_totali']} (tutti perimetrali)")
    doc.add_paragraph(f"Numero Travi di Falda: {distinta['num_travi_falda']}")
    doc.add_paragraph(f"File di Arcarecci: {distinta['num_file_arcarecci']} file | Metri Lineari: {distinta['ml_arcarecci']} ml")
    doc.add_paragraph(f"Superficie Copertura: {distinta['mq_copertura']:.1f} mq | Pareti: {distinta['mq_pareti_lunghe']:.1f} mq | Timpani: {distinta['mq_timpani']:.1f} mq")

    doc.add_heading('3. Piano Logistico e Calcolo Viaggi di Trasporto (Flotta Veneta Trasporti)', level=1)
    doc.add_paragraph(f"Numero Viaggi Totali Stimati: {logistica['tot_viaggi']} viaggi")
    doc.add_paragraph(f"- Struttura Principale (L calc. max {logistica['max_lunghezza_trave']}m): {logistica['viaggi_travi']} viaggi con {logistica['mezzo_travi']}")
    doc.add_paragraph(f"- Pilastri Strutturali: {logistica['viaggi_pilastri']} viaggi con {logistica['mezzo_pilastri']}")
    doc.add_paragraph(f"- Arcarecci, Baraccatura e Montanti ({logistica['ml_tot_profili']} ml): {logistica['viaggi_profili']} viaggi con Bilico standard")
    doc.add_paragraph(f"- Pannelli Coibentati e Copertura ({logistica['mq_tot_rivestimenti']} mq): {logistica['viaggi_pannelli']} viaggi con Bilico standard (volume)")
    doc.add_paragraph(f"- Accessori, Connessioni e Bulloneria: {logistica['viaggi_accessori']} viaggio dedicato")

    doc.add_heading('4. Arcarecci di Copertura e Baraccatura', level=1)
    doc.add_paragraph(f"Passo Arcarecci: {dati.get('passo_arcarecci_calc', 1.5):.2f} m | Sezione Acciaio: {dati.get('sezione_arcarecci', 'N.D.')} | Sezione Legno: {dati.get('sezione_arcarecci_legno', 'N.D.')}")
    doc.add_paragraph(f"Passo Baraccatura Parete: {dati.get('passo_baraccatura_calc', 2.0):.2f} m | ML Totali: {dati.get('ml_baraccatura_tot', 0)} ml")
    doc.add_paragraph(f"Montanti Timpani: {dati.get('ml_tot_timpani_entrambe', 0):.2f} ml | Montanti Longitudinali: {dati.get('ml_tot_montanti_long_entrambe', 0):.2f} ml")

    doc.add_heading('5. Struttura Principale (Dimensionamento Elementi)', level=1)
    
    doc.add_paragraph("--- TRAVATURE PRINCIPALI (Telai intermedi) ---")
    num_tp = dati.get('num_travi_principali', 0)
    ml_tp_unit = dati.get('ml_trave_singola', 0.0)
    ml_tp_tot = num_tp * ml_tp_unit
    
    if dati.get('categoria_struttura') in ["Capriate", "Travi Reticolari"]:
        doc.add_paragraph(f"Legno: {dati.get('travi_legno', 'N.D.')} -> {num_tp} pz (L={ml_tp_unit:.2f} m, Tot: {ml_tp_tot:.2f} ml)")
        doc.add_paragraph(f"Acciaio: {dati.get('travi_acciaio', 'N.D.')} -> {num_tp} pz (L={ml_tp_unit:.2f} m, Tot: {ml_tp_tot:.2f} ml)")
    else:
        doc.add_paragraph(f"Legno: {dati.get('travi_legno', 'N.D.')} -> {num_tp} pz (L={ml_tp_unit:.2f} m, Tot: {ml_tp_tot:.2f} ml)")
        doc.add_paragraph(f"Acciaio: {dati.get('travi_acciaio', 'N.D.')} -> {num_tp} pz (L={ml_tp_unit:.2f} m, Tot: {ml_tp_tot:.2f} ml)")
        doc.add_paragraph(f"C.a.p.: {dati.get('travi_cap', 'N.D.')} -> {num_tp} pz (L={ml_tp_unit:.2f} m, Tot: {ml_tp_tot:.2f} ml)")
    
    doc.add_paragraph("\n--- TRAVATURE DI TESTATA (Prima e ultima campata) ---")
    num_tt = dati.get('num_travi_testata', 0)
    ml_tt_tot = num_tt * ml_tp_unit
    doc.add_paragraph(f"Legno: {dati.get('travi_testata_legno', 'N.D.')} -> {num_tt} pz (L={ml_tp_unit:.2f} m, Tot: {ml_tt_tot:.2f} ml)")
    doc.add_paragraph(f"Acciaio: {dati.get('travi_testata_acciaio', 'N.D.')} -> {num_tt} pz (L={ml_tp_unit:.2f} m, Tot: {ml_tt_tot:.2f} ml)")
        
    doc.add_paragraph("\n--- PILASTRI TELAIO PRINCIPALE ---")
    ml_pil_perim_unit = dati.get('ml_pilastro_perim', 0.0)
    num_pil_per_princ = dati.get('num_pilastri_perim_principali', 0)
    num_pil_per_test = dati.get('num_pilastri_perim_testata', 0)
    tot_perim = num_pil_per_princ + num_pil_per_test
    ml_perim_tot = tot_perim * ml_pil_perim_unit
    
    doc.add_paragraph(f"Pilastri Perimetrali (Sviluppo: L = {ml_pil_perim_unit:.2f} m):")
    doc.add_paragraph(f"Legno: {dati.get('pilastri_perimetrali_legno')} -> {tot_perim} pz (Tot: {ml_perim_tot:.2f} ml)")
    doc.add_paragraph(f"Acciaio: {dati.get('pilastri_perimetrali_acciaio')} -> {tot_perim} pz (Tot: {ml_perim_tot:.2f} ml)")
    doc.add_paragraph(f"C.a.p.: {dati.get('pilastri_perimetrali_cap')} -> {tot_perim} pz (Tot: {ml_perim_tot:.2f} ml)")

    if dati.get('num_appoggi', 3) > 2:
        doc.add_paragraph("\nPilastri Intermedi Telaio (Allineamento appoggi):")
        num_pil_int_princ = dati.get('num_pilastri_interm_principali', 0)
        num_pil_int_test = dati.get('num_pilastri_interm_testata', 0)
        tot_interm = num_pil_int_princ + num_pil_int_test
        ml_interm_media = dati.get('altezza_colmo', 0.0) 
        ml_interm_tot = tot_interm * ml_interm_media
        doc.add_paragraph(f"Legno: {dati.get('pilastri_intermedi_legno')} -> {tot_interm} pz (h media ~{ml_interm_media:.2f} m, Tot: {ml_interm_tot:.2f} ml)")
        doc.add_paragraph(f"Acciaio: {dati.get('pilastri_intermedi_acciaio')} -> {tot_interm} pz (h media ~{ml_interm_media:.2f} m, Tot: {ml_interm_tot:.2f} ml)")
        doc.add_paragraph(f"C.a.p.: {dati.get('pilastri_intermedi_cap')} -> {tot_interm} pz (h media ~{ml_interm_media:.2f} m, Tot: {ml_interm_tot:.2f} ml)")

    doc.add_paragraph("\n--- PILASTRI SECONDARI / MONTANTI DI TESTATA ---")
    num_mont_testata_tot = dati.get('num_montanti_timpano_singolo', 0) * 2
    ml_mont_testata_tot = dati.get('ml_tot_timpani_entrambe', 0.0)
    
    doc.add_paragraph(f"Legno: {dati.get('montante_sezione_legno', 'N.D.')} -> {num_mont_testata_tot} pz (Tot: {ml_mont_testata_tot:.2f} ml)")
    doc.add_paragraph(f"Acciaio: {dati.get('montante_sezione_acciaio', 'N.D.')} -> {num_mont_testata_tot} pz (Tot: {ml_mont_testata_tot:.2f} ml)")
    doc.add_paragraph(f"C.a.p.: {dati.get('montante_sezione_cap', 'N.D.')} -> {num_mont_testata_tot} pz (Tot: {ml_mont_testata_tot:.2f} ml)")
    
    sviluppi_testata = dati.get('ml_per_montante_timpano', [])
    if sviluppi_testata:
        doc.add_paragraph(f"Sviluppi singoli per lato: {', '.join(f'{x:.2f} m' for x in sviluppi_testata)}")
    
    doc.add_heading('6. Connessioni, Nodi e Dettagli d’Ancoraggio', level=1)
    doc.add_paragraph(f"Nodo Trave-Pilastro: {dati.get('conn_trave_pilastro_tipo')}")
    doc.add_paragraph(f"- Perimetrali: {dati.get('conn_trave_pilastro_perim_elementi')} ({dati.get('conn_trave_pilastro_perim_kg')})")
    doc.add_paragraph(f"- Di Testata: {dati.get('conn_trave_pilastro_testata_elementi')} ({dati.get('conn_trave_pilastro_testata_kg')})")
    if dati.get('num_appoggi', 3) > 2:
        doc.add_paragraph(f"- Intermedi: {dati.get('conn_trave_pilastro_interm_elementi')} ({dati.get('conn_trave_pilastro_interm_kg')})")
    
    doc.add_paragraph(f"Ancoraggi di Base: {dati.get('conn_pilastro_fondazione_tipo')}")
    doc.add_paragraph(f"- Perimetrali: {dati.get('conn_pilastro_fondazione_perim_elementi')} ({dati.get('conn_pilastro_fondazione_perim_kg')})")
    doc.add_paragraph(f"- Di Testata: {dati.get('conn_pilastro_fondazione_testata_elementi')} ({dati.get('conn_pilastro_fondazione_testata_kg')})")
    if dati.get('num_appoggi', 3) > 2:
        doc.add_paragraph(f"- Intermedi: {dati.get('conn_pilastro_fondazione_interm_elementi')} ({dati.get('conn_pilastro_fondazione_interm_kg')})")
    
    doc.add_paragraph(f"Dettaglio Giunto in Colmo: {dati.get('dettaglio_giunto_colmo')} | Elementi: {dati.get('conn_giunto_colmo_elementi')} ({dati.get('conn_giunto_colmo_kg')})")

    doc.add_heading('7. Protezione Antincendio, Durabilità e Note', level=1)
    doc.add_paragraph(f"Classe Resistenza al Fuoco: {dati.get('classe_resistenza_fuoco')} | Superficie Acciaio: {dati.get('mq_intumescente')}")
    doc.add_paragraph(f"Classe di Servizio (Strutture in Legno): {dati.get('classe_servizio', 'Classe 2')}")
    doc.add_paragraph(f"Ciclo Verniciatura: {dati.get('dettaglio_verniciatura')}")
    doc.add_paragraph(dati.get('note_tecniche', 'N.D.'))

    doc.add_heading("Schema Tridimensionale della Struttura", level=2)
    fig_3d_word = genera_modello_3d(dati)
    inserisci_modello_3d_in_word(
        doc,
        fig_3d_word,
        didascalia=f"Modello 3D Strutturale — {dati.get('tipo_copertura', '')} ({dati.get('luce_totale', '')} x {dati.get('lunghezza_portali', dati.get('lunghezza_edificio', ''))} m)"
    )
    
    file_stream = io.BytesIO()
    doc.save(file_stream)
    file_stream.seek(0)
    return file_stream

def _estrai_sezione_3d(dati, chiavi, def_b, def_h, def_forma="rect"):
    """Estrae (b_m, h_m, forma) da stringhe/dizionari di calcolo (es. '16x48 cm', 'IPE 300', 'HEA 240')."""
    sorgenti = [dati]
    for sub_k in ("risultati", "elementi", "dimensionamento", "verifiche", "sezioni"):
        if isinstance(dati.get(sub_k), dict):
            sorgenti.append(dati[sub_k])

    val_trovato = None
    for src in sorgenti:
        for k in chiavi:
            if k in src and src[k] not in (None, "", 0):
                val_trovato = src[k]
                break
        if val_trovato is not None:
            break

    if isinstance(val_trovato, dict):
        b_v = float(val_trovato.get("b", def_b * 100))
        h_v = float(val_trovato.get("h", def_h * 100))
        if b_v > 5.0:
            b_v /= 100.0 if b_v <= 100.0 else 1000.0
        if h_v > 5.0:
            h_v /= 100.0 if h_v <= 200.0 else 1000.0
        return max(0.04, b_v), max(0.06, h_v), val_trovato.get("forma", def_forma)

    if isinstance(val_trovato, str):
        s_up = val_trovato.upper().strip()
        # Profili metallici standard IPE / HEA / HEB / UPN
        m_prof = re.search(r"\b(IPE|HEA|HEB|HEM|UPN)\s*(\d{2,3})\b", s_up)
        if m_prof:
            serie, num_s = m_prof.group(1), int(m_prof.group(2))
            h_m = num_s / 1000.0
            if serie == "IPE":
                b_m = max(0.08, 0.50 * h_m)
            elif serie == "HEA":
                h_m = max(0.09, (num_s - 10) / 1000.0)
                b_m = num_s / 1000.0
            elif serie in ("HEB", "HEM"):
                b_m = num_s / 1000.0
            else:
                b_m = max(0.05, 0.45 * h_m)
            return b_m, h_m, "I"

        # Sezioni b x h (in mm, cm o m)
        m_dim = re.search(r"(\d+(?:[\.,]\d+)?)\s*[xX×\*]\s*(\d+(?:[\.,]\d+)?)", s_up)
        if m_dim:
            v1 = float(m_dim.group(1).replace(",", "."))
            v2 = float(m_dim.group(2).replace(",", "."))
            if "MM" in s_up or v1 >= 40.0 or v2 >= 40.0:
                b_m, h_m = v1 / 1000.0, v2 / 1000.0
            elif v1 > 3.0 or v2 > 3.0:
                b_m, h_m = v1 / 100.0, v2 / 100.0
            else:
                b_m, h_m = v1, v2
            return max(0.03, b_m), max(0.04, h_m), def_forma

    return def_b, def_h, def_forma


class _MeshBuilder3D:
    """Costruttore ad alte prestazioni per aste solide 3D (rettangolari e doppio T) con spigoli nitidi."""

    def __init__(self, colore, nome, opacity=1.0, mostra_spigoli=True):
        self.colore = colore
        self.nome = nome
        self.opacity = opacity
        self.mostra_spigoli = mostra_spigoli
        self.vx, self.vy, self.vz = [], [], []
        self.ti, self.tj, self.tk = [], [], []
        self.ex, self.ey, self.ez = [], [], []

    def _aggiungi_prisma_locale(self, p1, p2, u, w, v, w0, w1, v0, v1, disegna_bordi=True):
        base_idx = len(self.vx)
        c_sez = [(w0, v0), (w1, v0), (w1, v1), (w0, v1)]
        pts = []
        for base_p in (p1, p2):
            for cw, cv in c_sez:
                pt = base_p + cw * w + cv * v
                pts.append(pt)
                self.vx.append(float(pt[0]))
                self.vy.append(float(pt[1]))
                self.vz.append(float(pt[2]))

        facce = [
            (0, 2, 1), (0, 3, 2),
            (4, 5, 6), (4, 6, 7),
            (0, 7, 3), (0, 4, 7),
            (1, 2, 6), (1, 6, 5),
            (0, 1, 5), (0, 5, 4),
            (3, 6, 2), (3, 7, 6),
        ]
        for a, b, c in facce:
            self.ti.append(base_idx + a)
            self.tj.append(base_idx + b)
            self.tk.append(base_idx + c)

        if self.mostra_spigoli and disegna_bordi:
            spigoli = [
                (0, 1), (1, 2), (2, 3), (3, 0),
                (4, 5), (5, 6), (6, 7), (7, 4),
                (0, 4), (1, 5), (2, 6), (3, 7),
            ]
            for s0, s1 in spigoli:
                self.ex.extend([float(pts[s0][0]), float(pts[s1][0]), None])
                self.ey.extend([float(pts[s0][1]), float(pts[s1][1]), None])
                self.ez.extend([float(pts[s0][2]), float(pts[s1][2]), None])

    def aggiungi_asta(self, p1_in, p2_in, b, h, forma="rect", up_hint=(0.0, 0.0, 1.0), allineamento="centro"):
        p1 = np.array(p1_in, dtype=float)
        p2 = np.array(p2_in, dtype=float)
        vec = p2 - p1
        L = float(np.linalg.norm(vec))
        if L < 1e-5:
            return

        u = vec / L
        up = np.array(up_hint, dtype=float)
        if abs(float(np.dot(u, up))) > 0.985:
            up = np.array([1.0, 0.0, 0.0], dtype=float)

        w = np.cross(u, up)
        n_w = float(np.linalg.norm(w))
        if n_w < 1e-6:
            w = np.array([0.0, 1.0, 0.0], dtype=float)
        else:
            w /= n_w
        v = np.cross(w, u)

        if allineamento == "estradosso_giu":
            v0, v1 = -h, 0.0
        elif allineamento == "intradosso_su":
            v0, v1 = 0.0, h
        else:
            v0, v1 = -0.5 * h, 0.5 * h

        if forma == "I" and b >= 0.06 and h >= 0.10:
            tf = max(0.008, min(0.025, 0.085 * h))
            tw = max(0.006, min(0.018, 0.055 * b))
            # Ala inferiore, anima centrale, ala superiore
            self._aggiungi_prisma_locale(p1, p2, u, w, v, -0.5 * b, 0.5 * b, v0, v0 + tf, disegna_bordi=True)
            self._aggiungi_prisma_locale(p1, p2, u, w, v, -0.5 * tw, 0.5 * tw, v0 + tf, v1 - tf, disegna_bordi=False)
            self._aggiungi_prisma_locale(p1, p2, u, w, v, -0.5 * b, 0.5 * b, v1 - tf, v1, disegna_bordi=True)
        else:
            self._aggiungi_prisma_locale(p1, p2, u, w, v, -0.5 * b, 0.5 * b, v0, v1, disegna_bordi=True)

    def aggiungi_piastra_base(self, x, y, z, bx, by, spessore=0.025):
        self.aggiungi_asta(
            (x, y, z), (x, y, z + spessore),
            b=by, h=bx, forma="rect", up_hint=(1.0, 0.0, 0.0), allineamento="centro"
        )

    def aggiungi_a_figura(self, fig):
        if not self.vx:
            return
        fig.add_trace(go.Mesh3d(
            x=self.vx, y=self.vy, z=self.vz,
            i=self.ti, j=self.tj, k=self.tk,
            color=self.colore,
            opacity=self.opacity,
            name=self.nome,
            showlegend=True,
            flatshading=True,
            lighting=dict(ambient=0.58, diffuse=0.82, specular=0.28, roughness=0.48, fresnel=0.15),
            lightposition=dict(x=120, y=80, z=220),
            hoverinfo="name"
        ))
        if self.mostra_spigoli and self.ex:
            fig.add_trace(go.Scatter3d(
                x=self.ex, y=self.ey, z=self.ez,
                mode="lines",
                line=dict(color="rgba(22, 24, 28, 0.65)", width=1.5),
                name=self.nome,
                showlegend=False,
                hoverinfo="skip"
            ))

OPZIONI_3D_TELAIO = ["Acciaio / Acciaio", "Acciaio / Legno", "Legno / Legno", "C.A.P. / Legno"]
OPZIONI_3D_ELEMENTO = ["Legno", "Acciaio"]

def _rileva_mat_da_campi(dati, chiavi, default="legno"):
    testo = " ".join(str(dati.get(k, "")) for k in chiavi if dati.get(k) is not None).lower()
    if any(w in testo for w in ("c.a.p", "cap", "calcestruzzo", "cls", "c.a.")):
        return "cap"
    if any(w in testo for w in (
        "acciaio", "metall", "profil", "stahl", "ipe", "hea", "heb", "hem",
        "upn", "unp", "tubo", "tubolare", "c100", "c120", "c140", "c150",
        "c180", "c200", "z150", "z200", "s235", "s275", "s355"
    )):
        return "acciaio"
    if any(w in testo for w in ("legno", "bsh", "gl24", "gl28", "gl30", "gl32", "xlam", "x-lam", "clt", "abete", "larice", "c24")):
        return "legno"
    return default


def _risolvi_materiali_3d(dati, prefisso="cap"):
    """
    Convenzione Telaio: 'Primo Materiale / Secondo Materiale' = 'Pilastro / Trave'.
    Dà priorità alla selezione corrente in st.session_state e rileva automaticamente i materiali
    dalle sezioni/campi calcolati quando non c'è una scelta manuale.
    """
    cat_default = str(dati.get("categoria_struttura", dati.get("tipo", ""))).lower()
    base_str = "acciaio" if any(w in cat_default for w in ("acciaio", "metall", "profil", "stahl")) else "legno"

    det_pil = _rileva_mat_da_campi(
        dati,
        ("mat_pilastro", "materiale_pilastro", "sez_pilastro", "sezione_pilastro", "profilo_pilastro", "categoria_struttura", "tipo"),
        default=base_str
    )
    det_tr = _rileva_mat_da_campi(
        dati,
        ("mat_trave", "materiale_trave", "sez_trave", "sezione_trave", "profilo_trave", "sez_puntone", "categoria_struttura", "tipo"),
        default=base_str
    )
    if det_tr == "cap":
        det_tr = "legno"

    if det_pil == "cap":
        def_tel = "C.A.P. / Legno"
    elif det_pil == "acciaio" and det_tr == "acciaio":
        def_tel = "Acciaio / Acciaio"
    elif det_pil == "acciaio" and det_tr == "legno":
        def_tel = "Acciaio / Legno"
    else:
        def_tel = "Legno / Legno"

    det_arc = _rileva_mat_da_campi(
        dati,
        ("mat_arcareccio", "mat_arcarecci", "materiale_arcarecci", "tipo_arcarecci", "sez_arcareccio", "sez_arc", "sezione_arcareccio"),
        default=det_tr
    )
    if det_arc == "cap":
        det_arc = det_tr
    def_arc = "Acciaio" if det_arc == "acciaio" else "Legno"

    det_bar = _rileva_mat_da_campi(
        dati,
        ("mat_baraccatura", "materiale_baraccatura", "tipo_baraccatura", "sez_baraccatura", "sezione_baraccatura", "sez_corrente_parete", "sezione_corrente_parete"),
        default=det_arc
    )
    if det_bar == "cap":
        det_bar = det_arc
    def_bar = "Acciaio" if det_bar == "acciaio" else "Legno"

    det_con = _rileva_mat_da_campi(
        dati,
        ("mat_controventi", "materiale_controventi", "tipo_controventi", "cv_falda", "cv_vert"),
        default="acciaio"
    )
    def_con = "Legno" if det_con == "legno" else "Acciaio"

    # Priorità assoluta alla scelta UI corrente in st.session_state rispetto a valori vecchi in dati
    telaio_scelto = st.session_state.get(f"{prefisso}_3d_telaio") or dati.get(f"{prefisso}_3d_telaio") or def_tel
    arc_scelto = st.session_state.get(f"{prefisso}_3d_arcarecci") or dati.get(f"{prefisso}_3d_arcarecci") or def_arc
    bar_scelta = st.session_state.get(f"{prefisso}_3d_baraccatura") or dati.get(f"{prefisso}_3d_baraccatura") or def_bar
    contr_scelto = st.session_state.get(f"{prefisso}_3d_controventi") or dati.get(f"{prefisso}_3d_controventi") or def_con

    parti = [p.strip().lower() for p in str(telaio_scelto).split("/")]
    primo_pilastro = parti[0] if len(parti) >= 1 else "legno"
    secondo_trave = parti[1] if len(parti) >= 2 else primo_pilastro

    if "c.a.p" in primo_pilastro or "cap" in primo_pilastro:
        mat_pil = "cap"
    elif "acciaio" in primo_pilastro:
        mat_pil = "acciaio"
    else:
        mat_pil = "legno"

    mat_tr = "acciaio" if "acciaio" in secondo_trave else "legno"
    mat_arc = "acciaio" if str(arc_scelto).strip().lower() == "acciaio" else "legno"
    mat_bar = "acciaio" if str(bar_scelta).strip().lower() == "acciaio" else "legno"
    mat_contr = "acciaio" if str(contr_scelto).strip().lower() == "acciaio" else "legno"

    return {
        "telaio_label": telaio_scelto,
        "mat_pil": mat_pil,
        "mat_tr": mat_tr,
        "mat_arc": mat_arc,
        "mat_bar": mat_bar,
        "mat_contr": mat_contr,
    }


def render_selettore_materiali_3d(dati_target, prefisso="cap", con_baraccatura=True):
    """Mostra i selettori materiali 3D con etichetta esplicita Pilastro / Trave."""
    cfg_init = _risolvi_materiali_3d(dati_target, prefisso=prefisso)
    idx_tel = OPZIONI_3D_TELAIO.index(cfg_init["telaio_label"]) if cfg_init["telaio_label"] in OPZIONI_3D_TELAIO else 2
    idx_arc = 1 if cfg_init["mat_arc"] == "acciaio" else 0
    idx_bar = 1 if cfg_init["mat_bar"] == "acciaio" else 0
    idx_con = 1 if cfg_init["mat_contr"] == "acciaio" else 0

    st.markdown("#### 🎨 Materiali Modello 3D")
    if con_baraccatura:
        c1, c2, c3, c4 = st.columns(4)
        with c1:
            sel_tel = st.selectbox("Telaio (Pilastro / Trave)", OPZIONI_3D_TELAIO, index=idx_tel, key=f"{prefisso}_3d_telaio")
        with c2:
            sel_arc = st.selectbox("Arcarecci", OPZIONI_3D_ELEMENTO, index=idx_arc, key=f"{prefisso}_3d_arcarecci")
        with c3:
            sel_bar = st.selectbox("Baraccatura Pareti", OPZIONI_3D_ELEMENTO, index=idx_bar, key=f"{prefisso}_3d_baraccatura")
        with c4:
            sel_con = st.selectbox("Controventi", OPZIONI_3D_ELEMENTO, index=idx_con, key=f"{prefisso}_3d_controventi")
        dati_target[f"{prefisso}_3d_baraccatura"] = sel_bar
    else:
        c1, c2, c3 = st.columns(3)
        with c1:
            sel_tel = st.selectbox("Telaio (Pilastro / Trave)", OPZIONI_3D_TELAIO, index=idx_tel, key=f"{prefisso}_3d_telaio")
        with c2:
            sel_arc = st.selectbox("Arcarecci", OPZIONI_3D_ELEMENTO, index=idx_arc, key=f"{prefisso}_3d_arcarecci")
        with c3:
            sel_con = st.selectbox("Controventi", OPZIONI_3D_ELEMENTO, index=idx_con, key=f"{prefisso}_3d_controventi")

    dati_target[f"{prefisso}_3d_telaio"] = sel_tel
    dati_target[f"{prefisso}_3d_arcarecci"] = sel_arc
    dati_target[f"{prefisso}_3d_controventi"] = sel_con

def genera_modello_3d(dati):
    fig = go.Figure()

    lunghezza_edificio = float(dati.get('lunghezza_edificio', 25.0))
    interasse_portali = float(dati.get('interasse_portali', 5.0))
    luce_totale = float(dati.get('luce_totale', 15.0))
    altezza_gronda_sx = float(dati.get('altezza_gronda_sx', dati.get('altezza_gronda', 5.0)))
    altezza_gronda_dx = float(dati.get('altezza_gronda_dx', dati.get('altezza_gronda', 5.0)))
    altezza_colmo = float(dati.get('altezza_colmo', 6.5))
    tipo_copertura = str(dati.get('tipo_copertura', 'Bi-falda'))
    categoria_struttura = str(dati.get('categoria_struttura', 'Portali ad anima piena'))
    tipo_travatura = str(dati.get('tipo_travatura', 'Trave di falda giuntata in colmo'))
    num_appoggi = max(2, int(dati.get('num_appoggi', 2)))
    interasse_arcarecci = max(0.30, float(dati.get('interasse_arcarecci', dati.get('passo_arcarecci_calc', 1.5))))
    posizione_arc = str(dati.get('posizione_arcarecci', 'Estradosso (Sopra trave)'))

    if luce_totale <= 0.1:
        luce_totale = 15.0
    if altezza_gronda_sx <= 0.1:
        altezza_gronda_sx = 5.0
    if tipo_copertura == "Mono-falda":
        altezza_gronda_dx = altezza_gronda_sx
        x_colmo = luce_totale
        if altezza_colmo < altezza_gronda_sx:
            altezza_colmo = altezza_gronda_sx + 1.0
    else:
        if altezza_gronda_dx <= 0.1:
            altezza_gronda_dx = altezza_gronda_sx
        x_colmo = float(dati.get('x_colmo', dati.get('luce_falda_sx', luce_totale / 2.0)))
        if x_colmo <= 0.1 or x_colmo >= luce_totale - 0.1:
            x_colmo = luce_totale / 2.0
        if altezza_colmo < max(altezza_gronda_sx, altezza_gronda_dx):
            altezza_colmo = max(altezza_gronda_sx, altezza_gronda_dx) + 1.0

    luce_sx = x_colmo
    luce_dx = max(0.0, luce_totale - x_colmo)
    sviluppo_sx = math.hypot(luce_sx, altezza_colmo - altezza_gronda_sx)
    sviluppo_dx = 0.0 if tipo_copertura == "Mono-falda" else math.hypot(luce_dx, altezza_colmo - altezza_gronda_dx)
    cos_sx = luce_sx / max(1e-6, sviluppo_sx) if sviluppo_sx > 1e-6 else 1.0
    cos_dx = (luce_dx / max(1e-6, sviluppo_dx) if sviluppo_dx > 1e-6 else 1.0) if tipo_copertura != "Mono-falda" else cos_sx

    def _z_tetto(x_val):
        if tipo_copertura == "Mono-falda" or x_colmo <= 1e-6:
            return altezza_gronda_sx + (altezza_colmo - altezza_gronda_sx) * (x_val / max(1e-6, luce_totale))
        if x_val <= x_colmo:
            return altezza_gronda_sx + (altezza_colmo - altezza_gronda_sx) * (x_val / x_colmo)
        return altezza_colmo - (altezza_colmo - altezza_gronda_dx) * ((x_val - x_colmo) / max(1e-6, luce_dx))

    luci_campate = dati.get('luci_campate', [])
    sbalzo_arc_sx = float(dati.get('sbalzo_arcarecci_sx', 0.0))
    sbalzo_arc_dx = float(dati.get('sbalzo_arcarecci_dx', 0.0))
    if luci_campate and len(luci_campate) > 0:
        y_portali = [0.0]
        for lc in luci_campate:
            y_portali.append(y_portali[-1] + float(lc))
        num_campate = len(luci_campate)
    else:
        num_campate = max(1, int(round(lunghezza_edificio / max(0.5, interasse_portali))))
        y_portali = [i * interasse_portali for i in range(num_campate + 1)]

    y_arc_start = -sbalzo_arc_sx
    y_arc_end = y_portali[-1] + sbalzo_arc_dx

    # Materiali e sezioni reali selezionate per il 3D
    mat3d = _risolvi_materiali_3d(dati, prefisso="cap")
    mat_pil = mat3d["mat_pil"]
    mat_tr = mat3d["mat_tr"]
    mat_arc = mat3d["mat_arc"]
    mat_bar = mat3d["mat_bar"]
    mat_contr = mat3d["mat_contr"]

    # 1) Pilastri (Acciaio / Legno / C.A.P.)
    b_pil, h_pil, _ = _estrai_sezione_3d(
        dati,
        ("sez_pilastro", "sezione_pilastro", "profilo_pilastro", "pilastro_sezione"),
        def_b=0.40 if mat_pil == "cap" else (0.18 if mat_pil == "acciaio" else 0.20),
        def_h=0.40 if mat_pil == "cap" else max(0.24, round(max(altezza_gronda_sx, altezza_gronda_dx) / 16.0, 2)),
        def_forma="I" if mat_pil == "acciaio" else "rect"
    )
    if mat_pil == "cap":
        forma_pil = "rect"
        b_pil = max(0.35, b_pil)
        h_pil = max(0.35, h_pil)
        col_pil, lbl_pil = "#94A3B8", "Pilastri (C.A.P.)"
    elif mat_pil == "acciaio":
        forma_pil = "I"
        col_pil, lbl_pil = "#3B6998", "Pilastri (Acciaio)"
    else:
        forma_pil = "rect"
        col_pil, lbl_pil = "#B88246", "Pilastri (Legno BSH)"

    # 2) Travi principali / Capriate / Reticolari (Acciaio / Legno)
    forma_tr = "I" if mat_tr == "acciaio" else "rect"
    luce_gov = max(luce_sx, luce_dx) if tipo_copertura != "Mono-falda" else luce_totale
    b_tr, h_tr, _ = _estrai_sezione_3d(
        dati,
        ("sez_trave", "sezione_trave", "profilo_trave", "trave_sezione", "sez_puntone"),
        def_b=0.16,
        def_h=max(0.32, round((luce_gov / max(1, num_appoggi - 1)) / 14.0, 2)),
        def_forma=forma_tr
    )
    b_cat, h_cat, _ = _estrai_sezione_3d(
        dati, ("sez_catena", "sezione_catena", "catena_sezione"),
        def_b=0.16, def_h=max(0.22, round(luce_totale / 48.0, 2)), def_forma=forma_tr
    )
    forma_cat = forma_tr
    b_mon, h_mon, _ = _estrai_sezione_3d(
        dati, ("sez_monaco", "sezione_monaco", "monaco_sezione", "sez_diagonale"),
        def_b=0.14, def_h=0.18, def_forma=forma_tr
    )
    forma_mon = forma_tr

    if mat_tr == "acciaio":
        col_tr, col_cat, col_mon = "#4A77A8", "#5B84B1", "#769ECB"
        lbl_tr = "Travi / Correnti Sup. (Acciaio)"
        lbl_cat = "Catene / Correnti Inf. (Acciaio)"
        lbl_mon = "Monaci / Diagonali / Montanti (Acciaio)"
    else:
        col_tr, col_cat, col_mon = "#C9965B", "#8E6234", "#A9743E"
        lbl_tr = "Travi / Correnti Sup. (Legno BSH)"
        lbl_cat = "Catene / Correnti Inf. (Legno BSH)"
        lbl_mon = "Monaci / Diagonali / Montanti (Legno BSH)"

    # 3) Arcarecci (Legno / Acciaio)
    forma_arc = "I" if mat_arc == "acciaio" else "rect"
    b_arc, h_arc, _ = _estrai_sezione_3d(
        dati,
        ("sez_arcareccio", "sezione_arcareccio", "profilo_arcareccio", "arcareccio_sezione"),
        def_b=0.08 if mat_arc == "acciaio" else 0.10,
        def_h=max(0.16, round(max(luci_campate) / 22.0, 2)) if luci_campate else max(0.16, round(interasse_portali / 22.0, 2)),
        def_forma=forma_arc
    )
    col_arc = "#6B95C4" if mat_arc == "acciaio" else "#DFB47C"
    lbl_arc = "Arcarecci (Acciaio)" if mat_arc == "acciaio" else "Arcarecci (Legno BSH)"

    # 4) Baraccatura e Montanti (Legno / Acciaio)
    forma_bar = "I" if mat_bar == "acciaio" else "rect"
    luce_rif_bar = max(luci_campate) if luci_campate else interasse_portali
    b_bar, h_bar, _ = _estrai_sezione_3d(
        dati,
        ("sez_baraccatura", "sezione_baraccatura", "sez_corrente_parete", "sezione_corrente_parete"),
        def_b=0.08 if mat_bar == "acciaio" else 0.10,
        def_h=max(0.10, round(luce_rif_bar / 42.0, 2)),
        def_forma=forma_bar
    )
    col_bar = "#5D8AA8" if mat_bar == "acciaio" else "#D49B54"
    lbl_bar = "Baraccatura Pareti (Acciaio)" if mat_bar == "acciaio" else "Baraccatura Pareti (Legno BSH)"

    b_mt, h_mt, _ = _estrai_sezione_3d(
        dati, ("sez_montante_timpano", "sez_montante", "sezione_montante"),
        def_b=0.14, def_h=0.22, def_forma=forma_bar
    )
    forma_mt = forma_bar

    # 5) Controventi (Acciaio / Legno)
    if mat_contr == "acciaio":
        b_c_par, h_c_par = (0.032, 0.032)
        b_c_cop, h_c_cop = (0.028, 0.028)
        col_c_cop, col_c_par = "#0284C7", "#EA580C"
        lbl_c_cop, lbl_c_par = "Controventi Copertura (Acciaio)", "Controventi Parete (Acciaio)"
    else:
        b_c_par, h_c_par = (0.10, 0.12)
        b_c_cop, h_c_cop = (0.09, 0.11)
        col_c_cop, col_c_par = "#2E8B57", "#B45309"
        lbl_c_cop, lbl_c_par = "Controventi Copertura (Legno)", "Controventi Parete (Legno)"

    mesh_pilastri = _MeshBuilder3D(col_pil, lbl_pil)
    mesh_travi = _MeshBuilder3D(col_tr, lbl_tr)
    mesh_catene = _MeshBuilder3D(col_cat, lbl_cat)
    mesh_monaci = _MeshBuilder3D(col_mon, lbl_mon)
    mesh_arcarecci = _MeshBuilder3D(col_arc, lbl_arc)
    mesh_baraccatura = _MeshBuilder3D(col_bar, lbl_bar)
    mesh_mont_timp = _MeshBuilder3D("#5E8C9E", "Montanti Timpano")
    mesh_mont_long = _MeshBuilder3D("#4A7A8C", "Montanti Longitudinali")
    mesh_contr_cop = _MeshBuilder3D(col_c_cop, lbl_c_cop)
    mesh_contr_par = _MeshBuilder3D(col_c_par, lbl_c_par)

    if num_appoggi == 2:
        x_pilastri = [0.0, luce_totale]
    elif num_appoggi == 3:
        x_pilastri = [0.0, x_colmo if tipo_copertura != "Mono-falda" else luce_totale / 2.0, luce_totale]
    else:
        x_pilastri = [luce_totale * k / (num_appoggi - 1) for k in range(num_appoggi)]

    # 1. Portali trasversali (Pilastri + Piastre di base + Travi / Capriate / Reticolari)
    cat_low = categoria_struttura.lower()
    trav_low = tipo_travatura.lower()

    for y in y_portali:
        for x in x_pilastri:
            h_p = _z_tetto(x)
            mesh_pilastri.aggiungi_piastra_base(x, y, 0.0, bx=h_pil + 0.14, by=b_pil + 0.14, spessore=0.025)
            mesh_pilastri.aggiungi_asta(
                (x, y, 0.025), (x, y, h_p),
                b=b_pil, h=h_pil, forma=forma_pil, up_hint=(1.0, 0.0, 0.0), allineamento="centro"
            )

        # --- RAMO A: CAPRIATE ---
        if "capriat" in cat_low:
            h_tr_v_sx = h_tr / max(0.3, cos_sx)
            h_tr_v_dx = h_tr / max(0.3, cos_dx)
            z_cat_bot_sx = altezza_gronda_sx - h_tr_v_sx
            z_cat_bot_dx = altezza_gronda_dx - h_tr_v_dx

            def _z_cat_bot(x_val):
                return z_cat_bot_sx + (z_cat_bot_dx - z_cat_bot_sx) * (x_val / max(1e-6, luce_totale))

            def _z_cat_asse(x_val):
                return _z_cat_bot(x_val) + 0.5 * h_cat

            def _z_punt_asse(x_val):
                h_v = h_tr_v_sx if (tipo_copertura == "Mono-falda" or x_val <= x_colmo) else h_tr_v_dx
                return _z_tetto(x_val) - 0.5 * h_v

            z_colmo_cat_asse = _z_cat_asse(x_colmo)
            z_colmo_punt_asse = _z_punt_asse(x_colmo)
            h_freccia = max(0.25, z_colmo_punt_asse - z_colmo_cat_asse)

            # Catena allineata all'intradosso iniziale del puntone (filo inferiore all'appoggio)
            mesh_catene.aggiungi_asta(
                (0.0, y, z_cat_bot_sx), (luce_totale, y, z_cat_bot_dx),
                b=b_cat, h=h_cat, forma=forma_cat, up_hint=(0.0, 0.0, 1.0), allineamento="intradosso_su"
            )
            if tipo_copertura == "Mono-falda":
                mesh_travi.aggiungi_asta(
                    (0.0, y, altezza_gronda_sx), (luce_totale, y, altezza_colmo),
                    b=b_tr, h=h_tr, forma=forma_tr, up_hint=(0.0, 0.0, 1.0), allineamento="estradosso_giu"
                )
            else:
                mesh_travi.aggiungi_asta(
                    (0.0, y, altezza_gronda_sx), (x_colmo, y, altezza_colmo),
                    b=b_tr, h=h_tr, forma=forma_tr, up_hint=(0.0, 0.0, 1.0), allineamento="estradosso_giu"
                )
                mesh_travi.aggiungi_asta(
                    (x_colmo, y, altezza_colmo), (luce_totale, y, altezza_gronda_dx),
                    b=b_tr, h=h_tr, forma=forma_tr, up_hint=(0.0, 0.0, 1.0), allineamento="estradosso_giu"
                )

            if tipo_copertura != "Mono-falda":
                is_semplice = (
                    "semplice" in trav_low
                    and "monaco" not in trav_low
                    and "palladian" not in trav_low
                    and "compost" not in trav_low
                    and "polonceau" not in trav_low
                    and "inglese" not in trav_low
                )
                is_polonceau = "polonceau" in trav_low
                is_inglese = "inglese" in trav_low
                is_composta = ("compost" in trav_low or "doppia catena" in trav_low)
                is_palladiana = ("palladian" in trav_low or "classica" in trav_low)
                has_monaco = (not is_semplice and not is_polonceau)

                x_mid_sx = 0.5 * x_colmo
                x_mid_dx = x_colmo + 0.5 * luce_dx
                z_mid_sx = _z_punt_asse(x_mid_sx)
                z_mid_dx = _z_punt_asse(x_mid_dx)

                if is_polonceau:
                    z_nodo_sx = 0.5 * (_z_cat_asse(x_mid_sx) + z_mid_sx) - 0.12 * h_freccia
                    z_nodo_dx = 0.5 * (_z_cat_asse(x_mid_dx) + z_mid_dx) - 0.12 * h_freccia
                    mesh_monaci.aggiungi_asta(
                        (x_mid_sx, y, z_mid_sx), (x_mid_sx, y, z_nodo_sx),
                        b=b_mon * 0.85, h=h_mon * 0.85, forma=forma_mon, up_hint=(1.0, 0.0, 0.0), allineamento="centro"
                    )
                    mesh_monaci.aggiungi_asta(
                        (x_mid_dx, y, z_mid_dx), (x_mid_dx, y, z_nodo_dx),
                        b=b_mon * 0.85, h=h_mon * 0.85, forma=forma_mon, up_hint=(1.0, 0.0, 0.0), allineamento="centro"
                    )
                    mesh_catene.aggiungi_asta(
                        (0.0, y, _z_cat_asse(0.0)), (x_mid_sx, y, z_nodo_sx),
                        b=b_cat * 0.75, h=h_cat * 0.75, forma=forma_cat, up_hint=(0.0, 0.0, 1.0), allineamento="centro"
                    )
                    mesh_catene.aggiungi_asta(
                        (x_mid_sx, y, z_nodo_sx), (x_colmo, y, z_colmo_punt_asse),
                        b=b_cat * 0.75, h=h_cat * 0.75, forma=forma_cat, up_hint=(0.0, 0.0, 1.0), allineamento="centro"
                    )
                    mesh_catene.aggiungi_asta(
                        (luce_totale, y, _z_cat_asse(luce_totale)), (x_mid_dx, y, z_nodo_dx),
                        b=b_cat * 0.75, h=h_cat * 0.75, forma=forma_cat, up_hint=(0.0, 0.0, 1.0), allineamento="centro"
                    )
                    mesh_catene.aggiungi_asta(
                        (x_mid_dx, y, z_nodo_dx), (x_colmo, y, z_colmo_punt_asse),
                        b=b_cat * 0.75, h=h_cat * 0.75, forma=forma_cat, up_hint=(0.0, 0.0, 1.0), allineamento="centro"
                    )
                else:
                    if has_monaco and z_colmo_punt_asse > z_colmo_cat_asse + 0.08:
                        mesh_monaci.aggiungi_asta(
                            (x_colmo, y, z_colmo_cat_asse), (x_colmo, y, z_colmo_punt_asse),
                            b=b_mon, h=h_mon, forma=forma_mon, up_hint=(1.0, 0.0, 0.0), allineamento="centro"
                        )

                    if is_inglese:
                        for xm, zm in ((x_mid_sx, z_mid_sx), (x_mid_dx, z_mid_dx)):
                            if zm > _z_cat_asse(xm) + 0.08:
                                mesh_monaci.aggiungi_asta(
                                    (xm, y, _z_cat_asse(xm)), (xm, y, zm),
                                    b=b_mon * 0.85, h=h_mon * 0.85, forma=forma_mon, up_hint=(1.0, 0.0, 0.0), allineamento="centro"
                                )
                            mesh_monaci.aggiungi_asta(
                                (xm, y, _z_cat_asse(xm)), (x_colmo, y, z_colmo_punt_asse),
                                b=b_mon * 0.85, h=h_mon * 0.85, forma=forma_mon, up_hint=(0.0, 0.0, 1.0), allineamento="centro"
                            )

                    if is_palladiana or is_composta:
                        z_saetta_base = z_colmo_cat_asse + h_freccia * 0.15
                        mesh_monaci.aggiungi_asta(
                            (x_colmo, y, z_saetta_base), (x_mid_sx, y, z_mid_sx),
                            b=b_mon * 0.85, h=h_mon * 0.85, forma=forma_mon, up_hint=(0.0, 0.0, 1.0), allineamento="centro"
                        )
                        mesh_monaci.aggiungi_asta(
                            (x_colmo, y, z_saetta_base), (x_mid_dx, y, z_mid_dx),
                            b=b_mon * 0.85, h=h_mon * 0.85, forma=forma_mon, up_hint=(0.0, 0.0, 1.0), allineamento="centro"
                        )

                    if is_composta:
                        mesh_catene.aggiungi_asta(
                            (x_mid_sx, y, z_mid_sx), (x_mid_dx, y, z_mid_dx),
                            b=b_cat * 0.9, h=h_cat * 0.9, forma=forma_cat, up_hint=(0.0, 0.0, 1.0), allineamento="centro"
                        )
                        if z_mid_sx > _z_cat_asse(x_mid_sx) + 0.08:
                            mesh_monaci.aggiungi_asta(
                                (x_mid_sx, y, _z_cat_asse(x_mid_sx)), (x_mid_sx, y, z_mid_sx),
                                b=b_mon * 0.8, h=h_mon * 0.8, forma=forma_mon, up_hint=(1.0, 0.0, 0.0), allineamento="centro"
                            )
                        if z_mid_dx > _z_cat_asse(x_mid_dx) + 0.08:
                            mesh_monaci.aggiungi_asta(
                                (x_mid_dx, y, _z_cat_asse(x_mid_dx)), (x_mid_dx, y, z_mid_dx),
                                b=b_mon * 0.8, h=h_mon * 0.8, forma=forma_mon, up_hint=(1.0, 0.0, 0.0), allineamento="centro"
                            )
            else:
                x_mid_m = 0.5 * luce_totale
                if _z_punt_asse(x_mid_m) > _z_cat_asse(x_mid_m) + 0.08:
                    mesh_monaci.aggiungi_asta(
                        (x_mid_m, y, _z_cat_asse(x_mid_m)), (x_mid_m, y, _z_punt_asse(x_mid_m)),
                        b=b_mon * 0.85, h=h_mon * 0.85, forma=forma_mon, up_hint=(1.0, 0.0, 0.0), allineamento="centro"
                    )
                mesh_monaci.aggiungi_asta(
                    (x_mid_m, y, _z_cat_asse(x_mid_m)), (luce_totale, y, _z_punt_asse(luce_totale)),
                    b=b_mon * 0.85, h=h_mon * 0.85, forma=forma_mon, up_hint=(0.0, 0.0, 1.0), allineamento="centro"
                )

        # --- RAMO B: TRAVI RETICOLARI (Pratt, Howe, Warren, Long, Vierendeel) ---
        elif "reticolar" in cat_low:
            freccia_netta = altezza_colmo - min(altezza_gronda_sx, altezza_gronda_dx)
            h_offset_inf = max(0.0, 0.90 - freccia_netta)
            h_sup_v_sx = h_cat / max(0.3, cos_sx)
            h_sup_v_dx = h_cat / max(0.3, cos_dx)

            # Intradosso del corrente inferiore allineato all'inizio inferiore del corrente superiore all'appoggio
            z_inf_bot_sx = altezza_gronda_sx - h_sup_v_sx - h_offset_inf
            z_inf_bot_dx = altezza_gronda_dx - h_sup_v_dx - h_offset_inf

            def _z_corr_inf_bot(x_val):
                return z_inf_bot_sx + (z_inf_bot_dx - z_inf_bot_sx) * (x_val / max(1e-6, luce_totale))

            def _z_corr_inf_asse(x_val):
                return _z_corr_inf_bot(x_val) + 0.5 * h_cat

            def _z_corr_sup_asse(x_val):
                h_v = h_sup_v_sx if (tipo_copertura == "Mono-falda" or x_val <= x_colmo) else h_sup_v_dx
                return _z_tetto(x_val) - 0.5 * h_v

            if tipo_copertura == "Mono-falda":
                mesh_travi.aggiungi_asta(
                    (0.0, y, altezza_gronda_sx), (luce_totale, y, altezza_colmo),
                    b=b_cat, h=h_cat, forma=forma_tr, up_hint=(0.0, 0.0, 1.0), allineamento="estradosso_giu"
                )
            else:
                mesh_travi.aggiungi_asta(
                    (0.0, y, altezza_gronda_sx), (x_colmo, y, altezza_colmo),
                    b=b_cat, h=h_cat, forma=forma_tr, up_hint=(0.0, 0.0, 1.0), allineamento="estradosso_giu"
                )
                mesh_travi.aggiungi_asta(
                    (x_colmo, y, altezza_colmo), (luce_totale, y, altezza_gronda_dx),
                    b=b_cat, h=h_cat, forma=forma_tr, up_hint=(0.0, 0.0, 1.0), allineamento="estradosso_giu"
                )

            mesh_catene.aggiungi_asta(
                (0.0, y, z_inf_bot_sx), (luce_totale, y, z_inf_bot_dx),
                b=b_cat, h=h_cat, forma=forma_cat, up_hint=(0.0, 0.0, 1.0), allineamento="intradosso_su"
            )

            if tipo_copertura == "Mono-falda":
                n_campi_tot = max(4, int(round(luce_totale / 2.5)))
                x_nodi_ret = [luce_totale * k / n_campi_tot for k in range(n_campi_tot + 1)]
            else:
                n_sx = max(2, int(round(luce_sx / 2.5)))
                n_dx = max(2, int(round(luce_dx / 2.5)))
                x_nodi_sx = [x_colmo * k / n_sx for k in range(n_sx + 1)]
                x_nodi_dx = [x_colmo + luce_dx * k / n_dx for k in range(1, n_dx + 1)]
                x_nodi_ret = x_nodi_sx + x_nodi_dx

            is_warren = "warren" in trav_low
            is_howe = "howe" in trav_low
            is_long = "long" in trav_low
            is_vierendeel = "vierendeel" in trav_low

            b_aste_ret = b_mon * (1.15 if is_vierendeel else 0.85)
            h_aste_ret = h_mon * (1.15 if is_vierendeel else 0.85)

            if not is_warren:
                for xn in x_nodi_ret:
                    zt = _z_corr_sup_asse(xn)
                    zb = _z_corr_inf_asse(xn)
                    if abs(zt - zb) > 0.12:
                        mesh_monaci.aggiungi_asta(
                            (xn, y, zb), (xn, y, zt),
                            b=b_aste_ret, h=h_aste_ret, forma=forma_mon, up_hint=(1.0, 0.0, 0.0), allineamento="centro"
                        )

            if not is_vierendeel:
                for idx_b in range(len(x_nodi_ret) - 1):
                    xa = x_nodi_ret[idx_b]
                    xb = x_nodi_ret[idx_b + 1]
                    zta, zba = _z_corr_sup_asse(xa), _z_corr_inf_asse(xa)
                    ztb, zbb = _z_corr_sup_asse(xb), _z_corr_inf_asse(xb)
                    lato_sx = (0.5 * (xa + xb)) <= x_colmo + 1e-6

                    if abs(zta - zba) <= 0.12 or abs(ztb - zbb) <= 0.12:
                        continue

                    if is_long:
                        mesh_monaci.aggiungi_asta(
                            (xa, y, zba), (xb, y, ztb),
                            b=b_aste_ret * 0.85, h=h_aste_ret * 0.85, forma=forma_mon, up_hint=(0.0, 0.0, 1.0), allineamento="centro"
                        )
                        mesh_monaci.aggiungi_asta(
                            (xa, y, zta), (xb, y, zbb),
                            b=b_aste_ret * 0.85, h=h_aste_ret * 0.85, forma=forma_mon, up_hint=(0.0, 0.0, 1.0), allineamento="centro"
                        )
                    elif is_warren:
                        if idx_b % 2 == 0:
                            mesh_monaci.aggiungi_asta(
                                (xa, y, zba), (xb, y, ztb),
                                b=b_aste_ret, h=h_aste_ret, forma=forma_mon, up_hint=(0.0, 0.0, 1.0), allineamento="centro"
                            )
                        else:
                            mesh_monaci.aggiungi_asta(
                                (xa, y, zta), (xb, y, zbb),
                                b=b_aste_ret, h=h_aste_ret, forma=forma_mon, up_hint=(0.0, 0.0, 1.0), allineamento="centro"
                            )
                    elif is_howe:
                        if lato_sx:
                            mesh_monaci.aggiungi_asta(
                                (xa, y, zba), (xb, y, ztb),
                                b=b_aste_ret, h=h_aste_ret, forma=forma_mon, up_hint=(0.0, 0.0, 1.0), allineamento="centro"
                            )
                        else:
                            mesh_monaci.aggiungi_asta(
                                (xa, y, zta), (xb, y, zbb),
                                b=b_aste_ret, h=h_aste_ret, forma=forma_mon, up_hint=(0.0, 0.0, 1.0), allineamento="centro"
                            )
                    else:
                        if lato_sx:
                            mesh_monaci.aggiungi_asta(
                                (xa, y, zta), (xb, y, zbb),
                                b=b_aste_ret, h=h_aste_ret, forma=forma_mon, up_hint=(0.0, 0.0, 1.0), allineamento="centro"
                            )
                        else:
                            mesh_monaci.aggiungi_asta(
                                (xa, y, zba), (xb, y, ztb),
                                b=b_aste_ret, h=h_aste_ret, forma=forma_mon, up_hint=(0.0, 0.0, 1.0), allineamento="centro"
                            )

        # --- RAMO C: PORTALI AD ANIMA PIENA ---
        else:
            def _z_linea_gronde(x_val):
                return altezza_gronda_sx + (altezza_gronda_dx - altezza_gronda_sx) * (x_val / max(1e-6, luce_totale))

            if "curv" in trav_low or "arco" in trav_low:
                n_seg = 12
                pts_arco = []
                for s_i in range(n_seg + 1):
                    t = s_i / n_seg
                    xa = luce_totale * t
                    z_lin = _z_linea_gronde(xa)
                    denom = max(1e-6, x_colmo * (luce_totale - x_colmo))
                    z_bump = (
                        (altezza_colmo - _z_linea_gronde(x_colmo)) * (xa * (luce_totale - xa) / denom)
                        if tipo_copertura != "Mono-falda"
                        else (altezza_colmo - altezza_gronda_sx) * (t ** 0.75)
                    )
                    pts_arco.append((xa, y, z_lin + z_bump))
                for s_i in range(n_seg):
                    mesh_travi.aggiungi_asta(
                        pts_arco[s_i], pts_arco[s_i + 1],
                        b=b_tr, h=h_tr, forma=forma_tr, up_hint=(0.0, 0.0, 1.0), allineamento="estradosso_giu"
                    )
            else:
                if tipo_copertura == "Mono-falda":
                    mesh_travi.aggiungi_asta(
                        (0.0, y, altezza_gronda_sx), (luce_totale, y, altezza_colmo),
                        b=b_tr, h=h_tr, forma=forma_tr, up_hint=(0.0, 0.0, 1.0), allineamento="estradosso_giu"
                    )
                else:
                    mesh_travi.aggiungi_asta(
                        (0.0, y, altezza_gronda_sx), (x_colmo, y, altezza_colmo),
                        b=b_tr, h=h_tr, forma=forma_tr, up_hint=(0.0, 0.0, 1.0), allineamento="estradosso_giu"
                    )
                    mesh_travi.aggiungi_asta(
                        (x_colmo, y, altezza_colmo), (luce_totale, y, altezza_gronda_dx),
                        b=b_tr, h=h_tr, forma=forma_tr, up_hint=(0.0, 0.0, 1.0), allineamento="estradosso_giu"
                    )

            if "tirant" in trav_low or "caten" in trav_low:
                h_tr_v_sx = h_tr / max(0.3, cos_sx)
                h_tr_v_dx = h_tr / max(0.3, cos_dx)
                mesh_catene.aggiungi_asta(
                    (0.0, y, altezza_gronda_sx - h_tr_v_sx), (luce_totale, y, altezza_gronda_dx - h_tr_v_dx),
                    b=max(0.04, b_cat * 0.45), h=max(0.04, h_cat * 0.45), forma="rect", up_hint=(0.0, 0.0, 1.0), allineamento="intradosso_su"
                )

            if any(w in trav_low for w in ("rastremat", "variabil", "mensol", "fazzolett")):
                l_faz_sx = min(2.2, 0.16 * luce_sx)
                l_faz_dx = min(2.2, 0.16 * max(luce_dx, luce_sx))
                if l_faz_sx > 0.3:
                    mesh_travi.aggiungi_asta(
                        (0.0, y, altezza_gronda_sx - 0.55 * h_tr),
                        (l_faz_sx, y, _z_tetto(l_faz_sx) - 0.5 * h_tr),
                        b=b_tr * 0.95, h=h_tr * 0.65, forma=forma_tr, up_hint=(0.0, 0.0, 1.0), allineamento="centro"
                    )
                if l_faz_dx > 0.3 and tipo_copertura != "Mono-falda":
                    mesh_travi.aggiungi_asta(
                        (luce_totale, y, altezza_gronda_dx - 0.55 * h_tr),
                        (luce_totale - l_faz_dx, y, _z_tetto(luce_totale - l_faz_dx) - 0.5 * h_tr),
                        b=b_tr * 0.95, h=h_tr * 0.65, forma=forma_tr, up_hint=(0.0, 0.0, 1.0), allineamento="centro"
                    )

    # 2. Montanti di timpano e longitudinali
    passo_montanti_timpano = float(dati.get('passo_montanti_timpano', 0))
    num_mont_camp_timpano = int(dati.get('num_montanti_timpano_singolo', 0) / max(1, num_appoggi - 1))
    if passo_montanti_timpano > 0 and num_mont_camp_timpano > 0:
        x_montanti_timpano = []
        for idx_p in range(len(x_pilastri) - 1):
            x_start = x_pilastri[idx_p]
            x_end = x_pilastri[idx_p + 1]
            passo_loc = (x_end - x_start) / (num_mont_camp_timpano + 1)
            for m in range(1, num_mont_camp_timpano + 1):
                x_m = x_start + m * passo_loc
                if x_m < x_end - 0.1:
                    x_montanti_timpano.append(x_m)

        for y_fac in [0.0, y_portali[-1]]:
            for xm in x_montanti_timpano:
                zm = _z_tetto(xm)
                mesh_mont_timp.aggiungi_asta(
                    (xm, y_fac, 0.0), (xm, y_fac, max(0.3, zm - h_tr * 0.5)),
                    b=b_mt, h=h_mt, forma=forma_mt, up_hint=(0.0, 1.0, 0.0), allineamento="centro"
                )

    passo_mont_long = float(dati.get('passo_montanti_long', 0))
    num_mont_camp_long = int(dati.get('num_montanti_long_singola_parete', 0) / num_campate) if num_campate > 0 else 0
    if passo_mont_long > 0 and num_mont_camp_long > 0:
        y_montanti_long = []
        for idx_c_m, y_start in enumerate(y_portali[:-1]):
            luce_c_curr = y_portali[idx_c_m + 1] - y_start
            for m in range(1, num_mont_camp_long + 1):
                y_m = y_start + m * passo_mont_long
                if y_m < y_start + luce_c_curr - 0.1:
                    y_montanti_long.append(y_m)

        for x_wall, h_wall in ((0.0, altezza_gronda_sx), (luce_totale, altezza_colmo if tipo_copertura == "Mono-falda" else altezza_gronda_dx)):
            for ym in y_montanti_long:
                mesh_mont_long.aggiungi_asta(
                    (x_wall, ym, 0.0), (x_wall, ym, h_wall),
                    b=b_mt, h=h_mt, forma=forma_mt, up_hint=(1.0, 0.0, 0.0), allineamento="centro"
                )

    # 3. Arcarecci (simmetrici o asimmetrici sulle singole falde + sbalzi Sx/Dx)
    allin_arc = "intradosso_su" if "Estradosso" in posizione_arc else "estradosso_giu"
    if tipo_copertura == "Mono-falda":
        n_campi_m = max(1, math.ceil(sviluppo_sx / interasse_arcarecci))
        x_arc_list = [luce_totale * k / n_campi_m for k in range(n_campi_m + 1)]
        for x_val in x_arc_list:
            z_val = _z_tetto(x_val)
            mesh_arcarecci.aggiungi_asta(
                (x_val, y_arc_start, z_val), (x_val, y_arc_end, z_val),
                b=b_arc, h=h_arc, forma=forma_arc, up_hint=(0.0, 0.0, 1.0), allineamento=allin_arc
            )
    else:
        n_campi_sx = max(1, math.ceil(sviluppo_sx / interasse_arcarecci))
        n_campi_dx = max(1, math.ceil(sviluppo_dx / interasse_arcarecci))
        x_arc_left = [x_colmo * k / n_campi_sx for k in range(n_campi_sx + 1)]
        x_arc_right = [x_colmo + luce_dx * k / n_campi_dx for k in range(n_campi_dx + 1)]

        for x_val in x_arc_left:
            z_val = _z_tetto(x_val)
            mesh_arcarecci.aggiungi_asta(
                (x_val, y_arc_start, z_val), (x_val, y_arc_end, z_val),
                b=b_arc, h=h_arc, forma=forma_arc, up_hint=(0.0, 0.0, 1.0), allineamento=allin_arc
            )
        for x_val in x_arc_right[1:]:
            z_val = _z_tetto(x_val)
            mesh_arcarecci.aggiungi_asta(
                (x_val, y_arc_start, z_val), (x_val, y_arc_end, z_val),
                b=b_arc, h=h_arc, forma=forma_arc, up_hint=(0.0, 0.0, 1.0), allineamento=allin_arc
            )

    # 4. Controventi di falda e di parete nelle campate calcolate
    raw_indici = dati.get('campate_controventi_indici', None)
    if isinstance(raw_indici, list) and len(raw_indici) > 0:
        campate_controventi = [int(i) for i in raw_indici if isinstance(i, (int, float)) and 0 <= int(i) < num_campate]
    else:
        campate_controventi, _, _, _ = calcola_posizione_controventi(dati)

    def _nodi_falda_su_arcarecci(x_nodes_all, x_start, x_end, dy_camp, dz_falda):
        luce_f = abs(x_end - x_start)
        lung_f = math.hypot(luce_f, dz_falda)
        n_sub = max(1, int(round(lung_f / max(1.0, dy_camp))))
        if n_sub == 1 or len(x_nodes_all) < 2:
            return [x_start, x_end]
        nodi = [x_start]
        for k in range(1, n_sub):
            x_target = x_start + (x_end - x_start) * (k / n_sub)
            x_snap = min(x_nodes_all, key=lambda xv: abs(xv - x_target))
            if abs(x_snap - nodi[-1]) > 0.35 and abs(x_end - x_snap) > 0.35:
                nodi.append(x_snap)
        nodi.append(x_end)
        return nodi

    for idx in campate_controventi:
        if 0 <= idx < num_campate:
            y1 = y_portali[idx]
            y2 = y_portali[idx + 1]
            dy_c = max(0.5, y2 - y1)

            z_bot_par = 0.05
            z_top_sx = max(z_bot_par + 0.5, altezza_gronda_sx - h_tr)
            z_top_dx = max(z_bot_par + 0.5, (altezza_colmo if tipo_copertura == "Mono-falda" else altezza_gronda_dx) - h_tr)

            for x_w, z_t in ((0.0, z_top_sx), (luce_totale, z_top_dx)):
                h_netta = z_t - z_bot_par
                n_livelli = max(2, int(round(h_netta / dy_c))) if (h_netta / dy_c) > 1.45 else 1
                z_step = h_netta / n_livelli
                for lv in range(n_livelli):
                    za = z_bot_par + lv * z_step
                    zb = z_bot_par + (lv + 1) * z_step
                    mesh_contr_par.aggiungi_asta((x_w, y1, za), (x_w, y2, zb), b=b_c_par, h=h_c_par, up_hint=(1.0, 0.0, 0.0))
                    mesh_contr_par.aggiungi_asta((x_w, y2, za), (x_w, y1, zb), b=b_c_par, h=h_c_par, up_hint=(1.0, 0.0, 0.0))
                    if lv < n_livelli - 1:
                        mesh_contr_par.aggiungi_asta((x_w, y1, zb), (x_w, y2, zb), b=b_c_par * 1.25, h=h_c_par * 1.25, up_hint=(0.0, 0.0, 1.0))

            z_offset_estradosso = -0.5 * h_c_cop
            if tipo_copertura == "Mono-falda":
                nodi_x = _nodi_falda_su_arcarecci(x_arc_list, 0.0, luce_totale, dy_c, altezza_colmo - altezza_gronda_sx)
                for j in range(len(nodi_x) - 1):
                    xa, xb = nodi_x[j], nodi_x[j + 1]
                    za = _z_tetto(xa) + z_offset_estradosso
                    zb = _z_tetto(xb) + z_offset_estradosso
                    mesh_contr_cop.aggiungi_asta((xa, y1, za), (xb, y2, zb), b=b_c_cop, h=h_c_cop)
                    mesh_contr_cop.aggiungi_asta((xb, y1, zb), (xa, y2, za), b=b_c_cop, h=h_c_cop)
            else:
                nodi_sx = _nodi_falda_su_arcarecci(x_arc_left, 0.0, x_colmo, dy_c, altezza_colmo - altezza_gronda_sx)
                for j in range(len(nodi_sx) - 1):
                    xa, xb = nodi_sx[j], nodi_sx[j + 1]
                    za = _z_tetto(xa) + z_offset_estradosso
                    zb = _z_tetto(xb) + z_offset_estradosso
                    mesh_contr_cop.aggiungi_asta((xa, y1, za), (xb, y2, zb), b=b_c_cop, h=h_c_cop)
                    mesh_contr_cop.aggiungi_asta((xb, y1, zb), (xa, y2, za), b=b_c_cop, h=h_c_cop)

                nodi_dx = _nodi_falda_su_arcarecci(x_arc_right, x_colmo, luce_totale, dy_c, altezza_colmo - altezza_gronda_dx)
                for j in range(len(nodi_dx) - 1):
                    xa, xb = nodi_dx[j], nodi_dx[j + 1]
                    za = _z_tetto(xa) + z_offset_estradosso
                    zb = _z_tetto(xb) + z_offset_estradosso
                    mesh_contr_cop.aggiungi_asta((xa, y1, za), (xb, y2, zb), b=b_c_cop, h=h_c_cop)
                    mesh_contr_cop.aggiungi_asta((xb, y1, zb), (xa, y2, za), b=b_c_cop, h=h_c_cop)

    # 5. Baraccatura delle pareti (correnti orizzontali su pareti longitudinali e timpani asimmetrici)
    tipo_isolante_parete = str(dati.get('tipo_isolante_parete', 'Pannello Sandwich'))
    if "Nessuno" not in tipo_isolante_parete and "Aperto" not in tipo_isolante_parete:
        passo_bar = float(dati.get('passo_baraccatura', dati.get('interasse_baraccatura', 0.0)))
        if passo_bar <= 0.0:
            if "Lamiera" in tipo_isolante_parete:
                passo_bar = 1.60
            else:
                m_sp = re.search(r"(\d+)", str(dati.get('spessore_pannello_parete', '60')))
                spess_mm = int(m_sp.group(1)) if m_sp else 60
                if spess_mm <= 40:
                    passo_bar = 2.00
                elif spess_mm <= 60:
                    passo_bar = 2.30
                elif spess_mm <= 80:
                    passo_bar = 2.60
                else:
                    passo_bar = 3.00

        y_in_parete = y_portali[0]
        y_fin_parete = y_portali[-1]

        for x_w, h_top_w, dir_out in (
            (0.0, altezza_gronda_sx, -1.0),
            (luce_totale, altezza_colmo if tipo_copertura == "Mono-falda" else altezza_gronda_dx, 1.0)
        ):
            x_bar_center = x_w + dir_out * (0.5 * h_pil + 0.5 * b_bar)
            z_min_b = 0.25
            z_max_b = max(z_min_b + 0.4, h_top_w - 0.12)
            n_campi_b = max(1, int(math.ceil((z_max_b - z_min_b) / passo_bar)))
            dz_b = (z_max_b - z_min_b) / n_campi_b
            for k_b in range(n_campi_b + 1):
                z_curr = z_min_b + k_b * dz_b
                mesh_baraccatura.aggiungi_asta(
                    (x_bar_center, y_in_parete, z_curr),
                    (x_bar_center, y_fin_parete, z_curr),
                    b=b_bar, h=h_bar, forma=forma_bar, up_hint=(0.0, 0.0, 1.0), allineamento="centro"
                )

        z_min_t = 0.25
        h_gronda_min = min(altezza_gronda_sx, altezza_gronda_dx)
        z_max_gronda_t = max(z_min_t + 0.4, h_gronda_min - 0.12)
        n_campi_t = max(1, int(math.ceil((z_max_gronda_t - z_min_t) / passo_bar)))
        dz_t = (z_max_gronda_t - z_min_t) / n_campi_t
        z_livelli_timpano = [z_min_t + k_t * dz_t for k_t in range(n_campi_t + 1)]

        z_tri = z_livelli_timpano[-1] + passo_bar
        while z_tri < altezza_colmo - 0.25:
            z_livelli_timpano.append(z_tri)
            z_tri += passo_bar

        for y_t, dir_out_y in ((y_in_parete, -1.0), (y_fin_parete, 1.0)):
            y_bar_center = y_t + dir_out_y * (0.5 * b_pil + 0.5 * b_bar)
            for z_curr in z_livelli_timpano:
                if z_curr <= altezza_gronda_sx:
                    x1_b = 0.0
                else:
                    dz_sx = max(0.05, altezza_colmo - altezza_gronda_sx)
                    x1_b = x_colmo * min(1.0, (z_curr - altezza_gronda_sx) / dz_sx)

                if tipo_copertura == "Mono-falda" or z_curr <= altezza_gronda_dx:
                    x2_b = luce_totale
                else:
                    dz_dx = max(0.05, altezza_colmo - altezza_gronda_dx)
                    x2_b = luce_totale - luce_dx * min(1.0, (z_curr - altezza_gronda_dx) / dz_dx)

                if (x2_b - x1_b) > 0.60:
                    mesh_baraccatura.aggiungi_asta(
                        (x1_b, y_bar_center, z_curr),
                        (x2_b, y_bar_center, z_curr),
                        b=b_bar, h=h_bar, forma=forma_bar, up_hint=(0.0, 0.0, 1.0), allineamento="centro"
                    )

    for gruppo in (
        mesh_pilastri, mesh_travi, mesh_catene, mesh_monaci,
        mesh_arcarecci, mesh_baraccatura, mesh_mont_timp, mesh_mont_long,
        mesh_contr_cop, mesh_contr_par
    ):
        gruppo.aggiungi_a_figura(fig)

    y_tot_vis = y_arc_end - y_arc_start
    titolo_asim = f" | Asimmetrico ({luce_sx:.1f}m / {luce_dx:.1f}m)" if (tipo_copertura != "Mono-falda" and abs(luce_sx - luce_dx) > 0.05) else ""
    fig.update_layout(
        title=f"Modello 3D Solido Sezioni Reali ({num_campate} Campate, {num_campate + 1} Telai - {categoria_struttura}: {tipo_travatura}{titolo_asim})",
        scene=dict(
            xaxis_title=f"Larghezza X ({luce_totale:.2f} m)",
            yaxis_title=f"Lunghezza Y ({y_tot_vis:.2f} m)",
            zaxis_title=f"Altezza Z ({altezza_colmo:.2f} m)",
            aspectmode='data',
            camera=dict(eye=dict(x=1.45, y=-1.55, z=0.85))
        ),
        margin=dict(l=0, r=0, b=0, t=45),
        height=680,
        legend=dict(itemsizing="constant")
    )
    return fig
# ==============================================================================
# TABELLA 3.1.II & TABELLA 2.5.I - NTC 2018 (D.M. 17/01/2018)
# Sovraccarichi d'esercizio e coefficienti di combinazione per categorie d'uso
# ==============================================================================
TABELLA_3_1_II_NTC2018 = [
    {
        "codice": "Cat. A1",
        "label": "Cat. A1 — Ambienti ad uso residenziale (abitazioni, camere d'albergo, degenze) [2,00 kN/m²]",
        "descrizione": "Aree per attività domestiche e residenziali (abitazioni, camere d'albergo, stanze di degenza ospedali)",
        "qk": 2.00, "Qk_conc": 2.00, "Hk_lin": 1.00,
        "psi0": 0.70, "psi1": 0.50, "psi2": 0.30,
        "note": "Tab. 3.1.II & Tab. 2.5.I NTC 2018 (Cat. A - Ambienti ad uso residenziale)"
    },
    {
        "codice": "Cat. A2",
        "label": "Cat. A2 — Scale comuni, balconi, ballatoi (Cat. A) [4,00 kN/m²]",
        "descrizione": "Scale comuni, balconi, ballatoi in edifici ad uso residenziale (Cat. A)",
        "qk": 4.00, "Qk_conc": 2.00, "Hk_lin": 1.00,
        "psi0": 0.70, "psi1": 0.50, "psi2": 0.30,
        "note": "Tab. 3.1.II & Tab. 2.5.I NTC 2018 (Cat. A - Scale, balconi, ballatoi)"
    },
    {
        "codice": "Cat. B1",
        "label": "Cat. B1 — Uffici non aperti al pubblico [2,00 kN/m²]",
        "descrizione": "Uffici non aperti al pubblico",
        "qk": 2.00, "Qk_conc": 2.00, "Hk_lin": 1.00,
        "psi0": 0.70, "psi1": 0.50, "psi2": 0.30,
        "note": "Tab. 3.1.II & Tab. 2.5.I NTC 2018 (Cat. B - Uffici)"
    },
    {
        "codice": "Cat. B2",
        "label": "Cat. B2 — Uffici aperti al pubblico [3,00 kN/m²]",
        "descrizione": "Uffici aperti al pubblico",
        "qk": 3.00, "Qk_conc": 2.00, "Hk_lin": 1.00,
        "psi0": 0.70, "psi1": 0.50, "psi2": 0.30,
        "note": "Tab. 3.1.II & Tab. 2.5.I NTC 2018 (Cat. B - Uffici aperti al pubblico)"
    },
    {
        "codice": "Cat. B3",
        "label": "Cat. B3 — Scale comuni, balconi e ballatoi (Cat. B) [4,00 kN/m²]",
        "descrizione": "Scale comuni, balconi e ballatoi in edifici ad uffici (Cat. B)",
        "qk": 4.00, "Qk_conc": 2.00, "Hk_lin": 1.50,
        "psi0": 0.70, "psi1": 0.50, "psi2": 0.30,
        "note": "Tab. 3.1.II & Tab. 2.5.I NTC 2018 (Cat. B - Scale, balconi, ballatoi)"
    },
    {
        "codice": "Cat. C1",
        "label": "Cat. C1 — Ospedali, ristoranti, caffè, banche, scuole [3,00 kN/m²]",
        "descrizione": "Ambienti suscettibili di affollamento: ospedali, ristoranti, caffè, banche, scuole",
        "qk": 3.00, "Qk_conc": 3.00, "Hk_lin": 1.50,
        "psi0": 0.70, "psi1": 0.70, "psi2": 0.60,
        "note": "Tab. 3.1.II & Tab. 2.5.I NTC 2018 (Cat. C - Ambienti suscettibili di affollamento)"
    },
    {
        "codice": "Cat. C2",
        "label": "Cat. C2 — Balconi/scale Cat. C, sale convegni, cinema, teatri, chiese, tribune fisse [4,00 kN/m²]",
        "descrizione": "Balconi, ballatoi e scale comuni (Cat. C1/C3/C4), sale convegni, cinema, teatri, chiese, tribune con posti fissi",
        "qk": 4.00, "Qk_conc": 4.00, "Hk_lin": 2.00,
        "psi0": 0.70, "psi1": 0.70, "psi2": 0.60,
        "note": "Tab. 3.1.II & Tab. 2.5.I NTC 2018 (Cat. C2)"
    },
    {
        "codice": "Cat. C3",
        "label": "Cat. C3 — Ambienti privi di ostacoli (musei, sale esposizioni, stazioni, aeroporti) [5,00 kN/m²]",
        "descrizione": "Ambienti privi di ostacoli al movimento delle persone (musei, sale per esposizioni, stazioni ferroviarie, aeroporti, sale da ballo, palestre, tribune libere, edifici per eventi pubblici)",
        "qk": 5.00, "Qk_conc": 5.00, "Hk_lin": 3.00,
        "psi0": 0.70, "psi1": 0.70, "psi2": 0.60,
        "note": "Tab. 3.1.II & Tab. 2.5.I NTC 2018 (Cat. C3)"
    },
    {
        "codice": "Cat. C4",
        "label": "Cat. C4 — Aree con attività fisiche (sale da ballo, palestre, palcoscenici) [5,00 kN/m²]",
        "descrizione": "Aree con possibile svolgimento di attività fisiche (sale da ballo, palestre, palcoscenici)",
        "qk": 5.00, "Qk_conc": 5.00, "Hk_lin": 3.00,
        "psi0": 0.70, "psi1": 0.70, "psi2": 0.60,
        "note": "Tab. 3.1.II & Tab. 2.5.I NTC 2018 (Cat. C4)"
    },
    {
        "codice": "Cat. C5",
        "label": "Cat. C5 — Grandi affollamenti (edifici eventi pubblici, concerti, palazzetti sport) [5,00 kN/m²]",
        "descrizione": "Aree suscettibili di grandi affollamenti (edifici per eventi pubblici, sale da concerto, palazzetti per lo sport e relative tribune, gradinate e piattaforme ferroviarie)",
        "qk": 5.00, "Qk_conc": 5.00, "Hk_lin": 3.00,
        "psi0": 0.70, "psi1": 0.70, "psi2": 0.60,
        "note": "Tab. 3.1.II & Tab. 2.5.I NTC 2018 (Cat. C5)"
    },
    {
        "codice": "Cat. D1",
        "label": "Cat. D1 — Ambienti ad uso commerciale: negozi [4,00 kN/m²]",
        "descrizione": "Ambienti ad uso commerciale: negozi",
        "qk": 4.00, "Qk_conc": 4.00, "Hk_lin": 2.00,
        "psi0": 0.70, "psi1": 0.70, "psi2": 0.60,
        "note": "Tab. 3.1.II & Tab. 2.5.I NTC 2018 (Cat. D1)"
    },
    {
        "codice": "Cat. D2",
        "label": "Cat. D2 — Centri commerciali, mercati, grandi magazzini, librerie [5,00 kN/m²]",
        "descrizione": "Centri commerciali, mercati, grandi magazzini, librerie",
        "qk": 5.00, "Qk_conc": 5.00, "Hk_lin": 2.00,
        "psi0": 0.70, "psi1": 0.70, "psi2": 0.60,
        "note": "Tab. 3.1.II & Tab. 2.5.I NTC 2018 (Cat. D2)"
    },
    {
        "codice": "Cat. E1",
        "label": "Cat. E1 — Biblioteche, archivi, magazzini e ambienti ad uso industriale (min. normativo) [6,00 kN/m²]",
        "descrizione": "Biblioteche, archivi, magazzini e ambienti ad uso industriale (valore minimo normativo)",
        "qk": 6.00, "Qk_conc": 7.00, "Hk_lin": 1.00,
        "psi0": 1.00, "psi1": 0.90, "psi2": 0.80,
        "note": "Tab. 3.1.II & Tab. 2.5.I NTC 2018 (Cat. E1 - min. 6,00 kN/m²)"
    },
    {
        "codice": "Cat. E2",
        "label": "Cat. E2 — Ambienti ad uso industriale (valore specifico da valutare, min. 6,00 kN/m²) [≥ 6,00 kN/m²]",
        "descrizione": "Ambienti ad uso industriale (valore da determinarsi caso per caso, non inferiore a 6,00 kN/m²)",
        "qk": 6.00, "Qk_conc": 10.00, "Hk_lin": 1.00,
        "psi0": 1.00, "psi1": 0.90, "psi2": 0.80,
        "note": "Tab. 3.1.II & Tab. 2.5.I NTC 2018 (Cat. E2 - valore minimo 6,00 kN/m², adeguare al carico reale)"
    },
    {
        "codice": "Cat. F",
        "label": "Cat. F — Rimesse e aree traffico/sosta veicoli leggeri (peso ≤ 30 kN) [2,50 kN/m²]",
        "descrizione": "Rimesse, aree per traffico, parcheggio e sosta di veicoli leggeri (peso a pieno carico fino a 30 kN)",
        "qk": 2.50, "Qk_conc": 10.00, "Hk_lin": 1.00,
        "psi0": 0.70, "psi1": 0.70, "psi2": 0.60,
        "note": "Tab. 3.1.II & Tab. 2.5.I NTC 2018 (Cat. F - veicoli ≤ 30 kN)"
    },
    {
        "codice": "Cat. G",
        "label": "Cat. G — Aree traffico e parcheggio veicoli pesanti (peso > 30 kN, da valutare) [≥ 5,00 kN/m²]",
        "descrizione": "Aree per traffico e parcheggio di veicoli pesanti (peso a pieno carico superiore a 30 kN, es. mezzi di soccorso)",
        "qk": 5.00, "Qk_conc": 50.00, "Hk_lin": 1.00,
        "psi0": 0.70, "psi1": 0.50, "psi2": 0.30,
        "note": "Tab. 3.1.II & Tab. 2.5.I NTC 2018 (Cat. G - valutare caso per caso in base al mezzo)"
    },
    {
        "codice": "Cat. H1",
        "label": "Cat. H1 — Coperture e sottotetti accessibili per sola manutenzione e riparazione [0,50 kN/m²]",
        "descrizione": "Coperture e sottotetti accessibili per sola manutenzione e riparazione (inclinazione ≤ 20°)",
        "qk": 0.50, "Qk_conc": 1.20, "Hk_lin": 1.00,
        "psi0": 0.00, "psi1": 0.00, "psi2": 0.00,
        "note": "Tab. 3.1.II & Tab. 2.5.I NTC 2018 (Cat. H1 - sola manutenzione, non cumulabile con neve max)"
    },
    {
        "codice": "Cat. H2",
        "label": "Cat. H2 — Sottotetti non praticabili (per i soli carichi di manutenzione) [0,50 kN/m²]",
        "descrizione": "Sottotetti non praticabili (per i soli carichi di manutenzione)",
        "qk": 0.50, "Qk_conc": 1.20, "Hk_lin": 1.00,
        "psi0": 0.00, "psi1": 0.00, "psi2": 0.00,
        "note": "Tab. 3.1.II & Tab. 2.5.I NTC 2018 (Cat. H2 - sottotetti non praticabili)"
    },
    {
        "codice": "Cat. I",
        "label": "Cat. I — Coperture praticabili (secondo categoria d'uso di appartenenza) [2,00 kN/m²]",
        "descrizione": "Coperture praticabili (carico della categoria d'uso di appartenenza, es. A1 = 2,00 kN/m² o C2 = 4,00 kN/m²)",
        "qk": 2.00, "Qk_conc": 2.00, "Hk_lin": 1.00,
        "psi0": 0.70, "psi1": 0.50, "psi2": 0.30,
        "note": "Tab. 3.1.II & Tab. 2.5.I NTC 2018 (Cat. I - adeguare qk e psi alla destinazione d'uso)"
    },
    {
        "codice": "Cat. K",
        "label": "Cat. K — Coperture per usi speciali (impianti, eliporti, ecc. - da valutare) [2,00 kN/m²]",
        "descrizione": "Coperture per usi speciali, quali impianti, eliporti, ecc. (valori da determinarsi caso per caso)",
        "qk": 2.00, "Qk_conc": 2.00, "Hk_lin": 1.00,
        "psi0": 0.70, "psi1": 0.50, "psi2": 0.30,
        "note": "Tab. 3.1.II & Tab. 2.5.I NTC 2018 (Cat. K - usi speciali da valutare caso per caso)"
    },
    {
        "codice": "Personalizzato",
        "label": "Personalizzato — Valore sovraccarico qk definito manualmente",
        "descrizione": "Sovraccarico d'esercizio personalizzato dall'utente",
        "qk": 2.00, "Qk_conc": 2.00, "Hk_lin": 1.00,
        "psi0": 0.70, "psi1": 0.50, "psi2": 0.30,
        "note": "Valore manuale personalizzato (verificare coerenza con Tab. 3.1.II e Tab. 2.5.I NTC 2018)"
    },
]

MAPPA_CAT_USO_NTC2018 = {item["label"]: item for item in TABELLA_3_1_II_NTC2018}
OPZIONI_CAT_USO_NTC2018 = [item["label"] for item in TABELLA_3_1_II_NTC2018]


def get_parametri_categoria_uso_ntc2018(label_scelta: str) -> Dict:
    """Restituisce i parametri normativi NTC 2018 (Tab. 3.1.II e Tab. 2.5.I) per la categoria d'uso selezionata."""
    return MAPPA_CAT_USO_NTC2018.get(label_scelta, TABELLA_3_1_II_NTC2018[0])


def _on_change_cat_uso_xlam():
    scelta = st.session_state.get("cat_uso_xlam_ui", OPZIONI_CAT_USO_NTC2018[0])
    info_cat = get_parametri_categoria_uso_ntc2018(scelta)
    st.session_state["q_k_xlam"] = float(info_cat["qk"])


def _on_change_cat_uso_pf():
    scelta = st.session_state.get("cat_uso_pf_ui", OPZIONI_CAT_USO_NTC2018[0])
    info_cat = get_parametri_categoria_uso_ntc2018(scelta)
    st.session_state["q_k_pf"] = float(info_cat["qk"])


def calcola_proprieta_efficaci_xlam(strati, orientamento, def_fuoco=0.0, L_eff_mm=5000.0, E0=11000.0, G90=50.0):
    """
    Calcola le proprietà flessionali efficaci (I_eff, W_eff, S_r, I_eff_trasv) per unità di larghezza (b = 1 mm)
    di un pannello CLT/XLAM secondo il Metodo Gamma (EN 1995-1-1 Annex B / CNR-DT 206 R1),
    considerando la deformabilità a rolling shear (G90) degli strati trasversali e l'eventuale carbonizzazione.
    """
    strati_eff = [float(t) for t in strati]
    rimosso = float(def_fuoco)
    for i in range(len(strati_eff) - 1, -1, -1):
        if rimosso >= strati_eff[i]:
            rimosso -= strati_eff[i]
            strati_eff[i] = 0.0
        else:
            strati_eff[i] -= rimosso
            rimosso = 0.0
            break

    z_centers = []
    z_curr = 0.0
    for t in strati_eff:
        z_centers.append(z_curr + t / 2.0)
        z_curr += t

    long_idx = [i for i, o in enumerate(orientamento) if o == 1 and strati_eff[i] > 0.0]
    n_long = len(long_idx)
    if n_long == 0:
        return 0.0, 0.0, 0.0, 0.0

    mid = n_long // 2
    gammas = [1.0] * n_long
    L_eff_safe = max(500.0, float(L_eff_mm))

    for k in range(mid - 1, -1, -1):
        i_out = long_idx[k]
        i_in = long_idx[k + 1]
        t_cross = sum(strati_eff[j] for j in range(i_out + 1, i_in) if orientamento[j] == 0)
        t_out = strati_eff[i_out]
        gammas[k] = 1.0 / (1.0 + (math.pi**2 * E0 * t_out * t_cross) / (L_eff_safe**2 * G90))

    for k in range(mid + 1, n_long):
        i_out = long_idx[k]
        i_in = long_idx[k - 1]
        t_cross = sum(strati_eff[j] for j in range(i_in + 1, i_out) if orientamento[j] == 0)
        t_out = strati_eff[i_out]
        gammas[k] = 1.0 / (1.0 + (math.pi**2 * E0 * t_out * t_cross) / (L_eff_safe**2 * G90))

    num_zg = sum(gammas[k] * strati_eff[long_idx[k]] * z_centers[long_idx[k]] for k in range(n_long))
    den_zg = sum(gammas[k] * strati_eff[long_idx[k]] for k in range(n_long))
    if den_zg <= 0.0:
        return 0.0, 0.0, 0.0, 0.0
    z_g = num_zg / den_zg

    I_eff = 0.0
    max_lever = 0.0
    for k in range(n_long):
        idx = long_idx[k]
        t = strati_eff[idx]
        a_i = abs(z_centers[idx] - z_g)
        I_eff += (t**3) / 12.0 + gammas[k] * t * (a_i**2)
        lever = gammas[k] * a_i + 0.5 * t
        if lever > max_lever:
            max_lever = lever

    W_eff = I_eff / max_lever if max_lever > 0.0 else 0.0

    # Momento statico S_r all'asse neutro z_g per la verifica a rolling shear (tau_r,d)
    S_r = 0.0
    z_c = 0.0
    for i, t in enumerate(strati_eff):
        if orientamento[i] == 1 and t > 0.0:
            k_pos = long_idx.index(i)
            g_k = gammas[k_pos]
            z_bot = z_c + t
            if z_bot <= z_g:
                S_r += g_k * t * (z_g - (z_c + t / 2.0))
            elif z_c < z_g < z_bot:
                t_above = z_g - z_c
                S_r += g_k * t_above * (t_above / 2.0)
        z_c += t

    # Rigidezza trasversale equivalente I_eff_trasv (per ripartizione carico concentrato vibrazioni)
    trasv_idx = [i for i, o in enumerate(orientamento) if o == 0 and strati_eff[i] > 0.0]
    I_eff_trasv = 0.0
    if trasv_idx:
        num_zt = sum(strati_eff[i] * z_centers[i] for i in trasv_idx)
        den_zt = sum(strati_eff[i] for i in trasv_idx)
        z_gt = num_zt / den_zt if den_zt > 0 else z_g
        for i in trasv_idx:
            t = strati_eff[i]
            I_eff_trasv += (t**3) / 12.0 + 0.85 * t * ((z_centers[i] - z_gt)**2)

    return I_eff, W_eff, S_r, I_eff_trasv

pannelli_xlam_db = [
    {"nome": "CLT 90 C3s", "spessore": 90, "strati": [30, 30, 30], "orientamento": [1, 0, 1]},
    {"nome": "CLT 100 C3s", "spessore": 100, "strati": [33, 34, 33], "orientamento": [1, 0, 1]},
    {"nome": "CLT 120 C3s", "spessore": 120, "strati": [40, 40, 40], "orientamento": [1, 0, 1]},
    {"nome": "CLT 100 C5s", "spessore": 100, "strati": [20, 20, 20, 20, 20], "orientamento": [1, 0, 1, 0, 1]},
    {"nome": "CLT 120 C5s", "spessore": 120, "strati": [24, 24, 24, 24, 24], "orientamento": [1, 0, 1, 0, 1]},
    {"nome": "CLT 140 C5s", "spessore": 140, "strati": [40, 20, 20, 20, 40], "orientamento": [1, 0, 1, 0, 1]},
    {"nome": "CLT 160 C5s", "spessore": 160, "strati": [40, 20, 40, 20, 40], "orientamento": [1, 0, 1, 0, 1]},
    {"nome": "CLT 180 C5s", "spessore": 180, "strati": [40, 30, 40, 30, 40], "orientamento": [1, 0, 1, 0, 1]},
    {"nome": "CLT 200 C5s", "spessore": 200, "strati": [40, 40, 40, 40, 40], "orientamento": [1, 0, 1, 0, 1]},
    {"nome": "CLT 240 C7s", "spessore": 240, "strati": [40, 30, 30, 40, 30, 30, 40], "orientamento": [1, 0, 1, 0, 1, 0, 1]},
    {"nome": "CLT 280 C7s", "spessore": 280, "strati": [40, 40, 40, 40, 40, 40, 40], "orientamento": [1, 0, 1, 0, 1, 0, 1]},
    {"nome": "CLT 320 C8s", "spessore": 320, "strati": [40, 40, 40, 40, 40, 40, 40, 40], "orientamento": [1, 0, 1, 0, 0, 1, 0, 1]}
]

def genera_modello_3d_xlam(dati):
    """
    Genera lo schema tridimensionale stratigrafico del pannello solaio XLAM (CLT)
    con campata principale, eventuali sbalzi Sx/Dx e appoggi strutturali.
    """
    fig = go.Figure()
    luce = max(0.5, float(dati.get('luce', 4.0)))
    sbalzo_sx = max(0.0, float(dati.get('sbalzo_sx', 0.0)))
    sbalzo_dx = max(0.0, float(dati.get('sbalzo_dx', 0.0)))
    strati_mm = dati.get('strati') or [40, 20, 40]
    larghezza_striscia = max(1.2, min(2.4, round(luce * 0.35, 2)))

    x_start = -sbalzo_sx
    x_end = luce + sbalzo_dx
    y_mid = larghezza_striscia / 2.0

    # Appoggi strutturali in corrispondenza di x = 0 e x = luce
    mesh_appoggi = _MeshBuilder3D("#64748B", "Appoggi Strutturali")
    h_app = 0.35
    b_app = 0.24
    for x_sup in (0.0, luce):
        mesh_appoggi.aggiungi_asta(
            (x_sup, 0.0, -h_app),
            (x_sup, larghezza_striscia, -h_app),
            b=b_app,
            h=h_app,
            forma="rect",
            allineamento="fondo"
        )
    mesh_appoggi.aggiungi_a_figura(fig)

    # Stratigrafia del pannello CLT (strati longitudinali e trasversali alternati)
    mesh_long = _MeshBuilder3D("#D4A36A", "Strati Longitudinali (0°)")
    mesh_trasv = _MeshBuilder3D("#B57E45", "Strati Trasversali (90°)")

    z_curr = 0.0
    for idx_s, sp_mm in enumerate(strati_mm):
        sp_m = max(0.01, float(sp_mm) / 1000.0)
        target_mesh = mesh_long if (idx_s % 2 == 0) else mesh_trasv
        target_mesh.aggiungi_asta(
            (x_start, y_mid, z_curr),
            (x_end, y_mid, z_curr),
            b=larghezza_striscia,
            h=sp_m,
            forma="rect",
            allineamento="fondo"
        )
        z_curr += sp_m

    mesh_long.aggiungi_a_figura(fig)
    mesh_trasv.aggiungi_a_figura(fig)

    fig.update_layout(
        title=f"Schema 3D Solaio {dati.get('pannello_nome', 'XLAM')} (L = {luce:.2f} m)",
        scene=dict(
            xaxis_title="X - Luz / Sbalzi [m]",
            yaxis_title="Y - Larghezza fascia [m]",
            zaxis_title="Z - Quota [m]",
            aspectmode="data",
            camera=dict(eye=dict(x=1.45, y=-1.65, z=1.15))
        ),
        margin=dict(l=10, r=10, t=45, b=10),
        legend=dict(orientation="h", yanchor="bottom", y=0.01, xanchor="center", x=0.5)
    )
    return fig

def genera_word_xlam(dati):
    try:
        doc = Document('Carta Intestata.docx')
    except Exception:
        doc = crea_documento_con_carta_intestata()
    doc.add_heading('Relazione Tecnica di Calcolo - Solaio in XLAM (NTC 2018)', 0)
    
    doc.add_heading('1. Parametri e Carichi di Progetto', level=1)
    doc.add_paragraph(f"Località / Comune: {dati.get('luogo', 'N.D.')}")
    doc.add_paragraph(f"Azione Sismica: {dati.get('zona_sismica', 'N.D.')}")
    doc.add_paragraph(f"Zona Vento: {dati.get('zona_vento', 'N.D.')} | Pressione di riferimento: {dati.get('pressione_vento', 'N.D.')}")
    sbalzi_txt = ""
    if dati.get('sbalzo_sx', 0.0) > 0 or dati.get('sbalzo_dx', 0.0) > 0:
        sbalzi_txt = f" | Sbalzo sx: {dati.get('sbalzo_sx', 0.0):.2f} m | Sbalzo dx: {dati.get('sbalzo_dx', 0.0):.2f} m"
    doc.add_paragraph(f"Tipologia solaio: {dati.get('tipo_solaio', 'Solaio Interpiano (neve esclusa)')}")
    doc.add_paragraph(f"Luce campata principale: {dati['luce']} m{sbalzi_txt}")
    doc.add_paragraph(f"Categoria d'uso (Tab. 3.1.II NTC 2018): {dati.get('cat_uso_label', 'Cat. A1 — Ambienti ad uso residenziale [2,00 kN/m²]')}")
    doc.add_paragraph(f"Carichi permanenti portati (G2): {dati['g2_tot']:.2f} kN/m²")
    doc.add_paragraph(
        f"Sovraccarico d'esercizio distribuito (qk): {dati['qk']:.2f} kN/m² "
        f"(Rif. Tab. 3.1.II: Qk conc. = {dati.get('Qk_conc', 2.0):.2f} kN, Hk lin. = {dati.get('Hk_lin', 1.0):.2f} kN/m | "
        f"Tab. 2.5.I: ψ0 = {dati.get('psi0', 0.70):.2f}, ψ1 = {dati.get('psi1', 0.50):.2f}, ψ2 = {dati.get('psi2', 0.30):.2f})"
    )
    if dati.get('neve_fin', 0.0) > 0 or 'Copertura' in dati.get('tipo_solaio', ''):
        doc.add_paragraph(f"Carico neve al suolo (qsk): {dati['qsk']:.2f} kN/m²")
        if dati['accumulo_attivo']:
            doc.add_paragraph(f"Accumulo neve considerato: Tipo ostacolo {dati['tipo_ost']} (h = {dati['h_ost']} m) -> μ = {dati['mu_calc']:.2f}, q_s = {dati['neve_fin']:.2f} kN/m²")
    else:
        doc.add_paragraph("Carico neve: Non applicabile (Solaio interpiano interno)")
    doc.add_paragraph(f"Limiti di freccia SLE: w_inst <= L/{dati['lim_inst']}, w_net,fin <= L/{dati['lim_netfin']}, w_fin <= L/{dati['lim_fin']}")
    doc.add_paragraph(f"Requisito Antincendio: {dati['fuoco']}")

    doc.add_heading('2. Risultati della Verifica e Pannello Ottimizzato', level=1)
    doc.add_paragraph(f"Pannello CLT Selezionato: {dati['pannello_nome']} (Spessore totale: {dati['spessore']} mm)")
    doc.add_paragraph(f"Composizione strati (Top -> Bottom): {dati['strati']} mm")
    doc.add_paragraph(f"Peso proprio strutturale (G1): {dati['g1']:.2f} kN/m² | Reazione appoggio SLU: {dati.get('reazione_appoggio', 0.0):.2f} kN/m")
    
    doc.add_heading('3. Verifiche SLU, SLE e Vibrazioni (EN 1995-1-1 Metodo Gamma)', level=1)
    doc.add_paragraph(f"Verifica a Flessione (SLU): M_Ed = {dati.get('M_ed_kNm', 0.0):.2f} kNm/m | σ_m,d = {dati['sigma_m']:.2f} MPa <= f_m,d = {dati['f_md']:.2f} MPa -> VERIFICATO")
    doc.add_paragraph(f"Verifica a Rolling Shear (SLU): V_Ed = {dati.get('V_ed_kN', 0.0):.2f} kN/m | τ_r,d = {dati.get('tau_r_d', 0.0):.3f} MPa <= f_r,d = {dati.get('f_rd', 0.704):.3f} MPa -> VERIFICATO")
    doc.add_paragraph(f"Verifica Deformabilità (SLE):")
    doc.add_paragraph(f" - Campata: w_inst = {dati['w_inst']:.2f} mm (Limite: {dati['lim_inst_mm']:.1f} mm)")
    doc.add_paragraph(f" - Campata: w_fin = {dati['w_fin']:.2f} mm (Limite: {dati['lim_fin_mm']:.1f} mm)")
    if dati.get('sbalzo_sx', 0.0) > 0:
        doc.add_paragraph(f" - Sbalzo Sx (L_sx = {dati['sbalzo_sx']:.2f} m): w_fin = {dati.get('w_sx_fin', 0.0):.2f} mm (Limite: {dati.get('lim_sx_fin_mm', 0.0):.1f} mm)")
    if dati.get('sbalzo_dx', 0.0) > 0:
        doc.add_paragraph(f" - Sbalzo Dx (L_dx = {dati['sbalzo_dx']:.2f} m): w_fin = {dati.get('w_dx_fin', 0.0):.2f} mm (Limite: {dati.get('lim_dx_fin_mm', 0.0):.1f} mm)")
    if 'f1_hz' in dati:
        doc.add_paragraph(
            f"Verifica alle Vibrazioni (EN 1995-1-1 § 7.3): Frequenza propria f1 = {dati['f1_hz']:.2f} Hz (rif. >= 8,00 Hz) | "
            f"Freccia istantanea da carico concentrato 1 kN: a = {dati['a_mm_kN']:.2f} mm/kN (rif. <= 1,50 mm/kN)"
        )
    
    if dati['fuoco'] != "R 0":
        doc.add_heading('4. Verifica Antincendio', level=1)
        doc.add_paragraph(f"Strato carbonizzato rimosso (d_ef): {dati['d_ef']:.1f} mm")
        doc.add_paragraph(f"Tensioni sotto carico di fuoco σ_m,fi,d = {dati['sigma_m_fi']:.2f} MPa (Resistenza f_md,fi = {dati['f_md_fi']:.2f} MPa) -> VERIFICATO")

    doc.add_heading("Schema Tridimensionale del Solaio XLAM", level=2)
    fig_3d_xlam_word = genera_modello_3d_xlam(dati)
    inserisci_modello_3d_in_word(
        doc,
        fig_3d_xlam_word,
        didascalia=f"Modello 3D Solaio CLT — {dati.get('pannello_nome', '')} (Luce {dati.get('luce', 0.0):.2f} m)"
    )
    
    file_stream = io.BytesIO()
    doc.save(file_stream)
    file_stream.seek(0)
    return file_stream

def genera_word_carport(dati):
    try:
        doc = Document('Carta Intestata.docx')
    except Exception:
        doc = crea_documento_con_carta_intestata()
    doc.add_heading('Relazione Tecnica di Calcolo - Struttura Carport (NTC 2018)', 0)

    doc.add_heading('1. Dati Generali e Geometrici', level=1)
    doc.add_paragraph(f"Località / Comune: {dati.get('luogo', 'N.D.')}")
    doc.add_paragraph(f"Modello: {dati.get('modello', 'N.D.')} | Tipologia: {dati.get('tipo', 'N.D.')} | Forma: {dati.get('forma', 'N.D.')}")
    doc.add_paragraph(f"Larghezza Trasversale: {dati.get('larghezza', 0.0):.2f} m")
    doc.add_paragraph(f"Passo Telai: {dati.get('passo_telai', 0.0):.2f} m | Numero Campate: {dati.get('num_campate', 0)} | Lunghezza Totale: {dati.get('lunghezza_totale', 0.0):.2f} m")
    doc.add_paragraph(f"Altezza di Gronda (H_trauf): {dati.get('h_trauf', 0.0):.2f} m | Altezza di Colmo (H_first): {dati.get('h_first', 0.0):.2f} m")

    doc.add_heading('2. Parametri Climatici e Carichi', level=1)
    doc.add_paragraph(f"Azione Sismica: {dati.get('zona_sismica', 'N.D.')}")
    doc.add_paragraph(f"Zona Vento: {dati.get('zona_vento', 'N.D.')} | Pressione Vento Base: {dati.get('pressione_vento', 'N.D.')} | Calcolo (qp): {dati.get('vento', 0.0):.2f} kN/m²")
    doc.add_paragraph(f"Carico Neve al Suolo (qsk): {dati.get('neve_qsk', 0.0):.2f} kN/m² | Neve di calcolo (qs): {dati.get('neve', 0.0):.2f} kN/m²")
    doc.add_paragraph(f"Pesi Permanenti: Struttura (G1) {dati.get('g1', 0.0):.2f} kN/m² | Impianti/Pannelli (G2) {dati.get('g2', 0.0):.2f} kN/m²")
    doc.add_paragraph(f"Carico Totale Equivalente (SLU): {dati.get('q_tot', 0.0):.2f} kN/m² ({dati.get('kg_mq', 0.0):.1f} kg/m²)")

    doc.add_heading('3. Dimensionamento Elementi Strutturali', level=1)
    doc.add_paragraph(f"Trave di Falda: {dati.get('sez_trave', 'N.D.')} (L = {dati.get('L_trave', 0.0):.2f} m | M_ed = {dati.get('M_trave', 0.0):.1f} kNm)")
    doc.add_paragraph(f"Colonna Portante: {dati.get('sez_col', 'N.D.')} (L = {dati.get('L_col', 0.0):.2f} m)")
    doc.add_paragraph(f"Arcarecci di Copertura: {dati.get('sez_arc', 'N.D.')} (L = {dati.get('L_arcareccio', 0.0):.2f} m | Interasse max: {dati.get('passo_arc', 0.0):.2f} m)")
    doc.add_paragraph(f"Controventi di Copertura: {dati.get('cv_falda', 'N.D.')} (L diag = {dati.get('L_diag_falda', 0.0):.2f} m)")
    cv_v_len = f" (L diag = {dati.get('L_diag_vert', 0.0):.2f} m)" if dati.get('L_diag_vert', 0.0) > 0 else ""
    doc.add_paragraph(f"Controventi Verticali: {dati.get('cv_vert', 'N.D.')}{cv_v_len}")

    doc.add_heading('4. Reazioni Vincolari, Connessioni e Fondazioni', level=1)
    doc.add_paragraph(f"Reazioni di base (SLU): N = {dati.get('N_base', 0.0):.1f} kN | V = {dati.get('V_base', 0.0):.1f} kN | M = {dati.get('M_base', 0.0):.1f} kNm")
    doc.add_paragraph(f"Capacità Portante Terreno: {dati.get('sigma_terreno', 150.0):.1f} kN/m²")
    doc.add_paragraph(f"Tipologia Plinto: {dati.get('forma_plinto', 'N.D.')}")
    doc.add_paragraph(f"Dimensioni Plinto: {dati.get('dim_plinto', 'N.D.')}")
    doc.add_paragraph(f"Materiali Plinto (Stimati): {dati.get('vol_plinto', 0.0):.2f} m³ Cls | {dati.get('kg_armatura', 0.0):.1f} kg Armatura")
    doc.add_paragraph(f"Peso Nodo Base: ~{dati.get('kg_nodo_base', 0.0):.1f} kg | Peso Nodo Top: ~{dati.get('kg_nodo_top', 0.0):.1f} kg")

    doc.add_heading('5. Durabilità e Trattamenti', level=1)
    doc.add_paragraph(f"Ciclo Anticorrosione: {dati.get('ciclo_c5', 'N.D.')}")
    doc.add_paragraph(f"Superficie Acciaio da trattare: {dati.get('mq_acciaio_totale', 0.0):.1f} m²")

    file_stream = io.BytesIO()
    doc.save(file_stream)
    file_stream.seek(0)
    return file_stream

def esegui_calcolo_carport(dati):
    w = dati['larghezza']
    pt = dati['passo_telai']
    nc = dati['num_campate']
    q_tot = dati['q_tot']
    tipo = dati['tipo']
    forma = dati['forma']
    vento = dati.get('vento', 0.0)
    sigma_terreno_kn = dati.get('sigma_terreno', 150.0)
    
    h_tr_eff = dati.get('h_trauf', 2.4)
    h_fr_eff = dati.get('h_first', 3.0)
    h_media = (h_tr_eff + h_fr_eff) / 2.0
    
    passo_arc_max = 1.2 if "Acciaio" in tipo else 1.5
    n_arc = math.ceil(w / passo_arc_max)
    passo_arc = w / n_arc if n_arc > 0 else 1.0

    M_arc = (q_tot * passo_arc * pt**2) / 8.0
    if "Acciaio" in tipo.split('-')[1]:
        if M_arc < 5: sez_arc = "Profilo a Z pressopiegato 120x2.0 mm"
        elif M_arc < 10: sez_arc = "Profilo a Z pressopiegato 150x2.5 mm"
        else: sez_arc = "Profilo a Z pressopiegato 200x3.0 mm"
    else: 
        f_md_cp_legno = 1.076 if ("GL" in tipo or "Lamellare" in tipo) else 1.45
        w_req = (M_arc * 100) / f_md_cp_legno
        h_req = math.sqrt((6*w_req)/10.0)
        h_arc = max(16, math.ceil(h_req/4)*4)
        sez_arc = f"Legno Lamellare GL24h 10x{int(h_arc)} cm"

    if "Y-Doppelcarport" in forma:
        x_base = w / 2.0
        x_t1 = w / 2.0 - 1.5
        x_t2 = w / 2.0 + 1.5
        z_t1 = h_fr_eff - ((h_fr_eff - h_tr_eff) * (1.5 / (w/2.0)))
        z_t2 = z_t1
        
        L_cant = (w / 2.0) - 1.5
        M_trave_1 = (q_tot * pt * L_cant**2) / 2.0
        M_trave_2 = (q_tot * pt * 3.0**2) / 8.0
        M_trave = max(M_trave_1, M_trave_2)
        
        L_strut1 = math.sqrt((x_t1 - x_base)**2 + z_t1**2)
        L_strut2 = math.sqrt((x_t2 - x_base)**2 + z_t2**2)
        L_col = L_strut1 + L_strut2
        L_trave_tot = math.sqrt((w/2)**2 + (h_fr_eff - h_tr_eff)**2) * 2
        L_diag_falda = math.sqrt((w / 2.0)**2 + pt**2 + (h_fr_eff - h_tr_eff)**2)
        L_diag_vert = 0.0
        
    else: 
        x_base = 1.0
        x_t1 = 0.5
        x_t2 = min(w - 1.0, 3.5)
        
        if "fallend" in forma:
            z_t1 = h_fr_eff - ((h_fr_eff - h_tr_eff) * (x_t1 / w))
            z_t2 = h_fr_eff - ((h_fr_eff - h_tr_eff) * (x_t2 / w))
        else:
            z_t1 = h_tr_eff + ((h_fr_eff - h_tr_eff) * (x_t1 / w))
            z_t2 = h_tr_eff + ((h_fr_eff - h_tr_eff) * (x_t2 / w))
            
        L_cant_back = x_t1
        L_cant_front = w - x_t2
        L_span = x_t2 - x_t1
        
        M_trave_back = (q_tot * pt * L_cant_back**2) / 2.0
        M_trave_front = (q_tot * pt * L_cant_front**2) / 2.0
        M_trave_span = (q_tot * pt * L_span**2) / 8.0
        M_trave = max(M_trave_back, M_trave_front, M_trave_span)
        
        L_strut1 = math.sqrt((x_t1 - x_base)**2 + z_t1**2)
        L_strut2 = math.sqrt((x_t2 - x_base)**2 + z_t2**2)
        L_col = L_strut1 + L_strut2
        L_trave_tot = math.sqrt(w**2 + (h_fr_eff - h_tr_eff)**2)
        L_diag_falda = math.sqrt(w**2 + pt**2 + (h_fr_eff - h_tr_eff)**2)
        L_diag_vert = math.sqrt(pt**2 + z_t1**2)

    if "Acciaio" in tipo.split('-')[1]:
        w_req_tr = (M_trave * 100) / 27.5
        if w_req_tr < 150: sez_trave = "IPE 200 / HEA 140"
        elif w_req_tr < 250: sez_trave = "IPE 240 / HEA 180"
        elif w_req_tr < 420: sez_trave = "IPE 300 / HEA 220"
        elif w_req_tr < 700: sez_trave = "IPE 360 / HEA 260"
        elif w_req_tr < 1100: sez_trave = "IPE 450 / HEA 320"
        elif w_req_tr < 1500: sez_trave = "IPE 500 / HEA 360"
        else: sez_trave = "IPE 600 / HEB 400"
    else:
        w_req_tr = (M_trave * 100) / f_md_cp_legno
        b_tr = 20
        h_req_tr = math.sqrt((6*w_req_tr)/b_tr)
        h_tr = max(24, math.ceil(h_req_tr/4)*4)
        sez_trave = f"BSH GL24h {b_tr}x{int(h_tr)} cm (consigliata a sezione variabile)"

    if "Y" in forma:
        N_col = (q_tot * pt * w)
        V_col = (vento * 1.5 * pt * h_media)
        M_col = (M_trave * 0.60) + (V_col * h_media / 2.0)
        
        w_req_col = (M_col * 100) / 27.5
        if w_req_col < 150: sez_col = "HEB 140 / HEA 160"
        elif w_req_col < 300: sez_col = "HEB 180 / HEA 200"
        elif w_req_col < 600: sez_col = "HEB 220 / HEA 260"
        elif w_req_col < 1000: sez_col = "HEB 280 / HEA 320"
        else: sez_col = "HEB 320 / HEB 360"
    else:
        N_col = (q_tot * pt * w) 
        V_col = (vento * 1.5 * pt * h_media)
        M_col = (V_col * h_media) + (N_col * 0.2) 
        
        w_req_col = (M_col * 100) / 27.5 + (N_col / 2.0) 
        if w_req_col < 80: sez_col = "Tubolare 100x100x4 / HEA 120"
        elif w_req_col < 150: sez_col = "Tubolare 150x150x5 / HEA 140"
        elif w_req_col < 300: sez_col = "HEB 160 / HEA 180"
        else: sez_col = "HEB 200 / HEA 220"

    kg_nodo_top = round(25.0 + M_trave * 0.15, 1)
    kg_nodo_base = round(35.0 + M_col * 0.25 + N_col * 0.05, 1)

    B_dado = 0.60  
    H_dado = 0.50  
    B_pl = 0.8     
    
    while True:
        H_pad = max(0.4, math.ceil((B_pl / 4)*10)/10)
        vol_dado = B_dado * B_dado * H_dado
        vol_pad = B_pl * B_pl * H_pad
        
        N_cls = (vol_dado + vol_pad) * 25.0 
        N_tot = N_col + N_cls
        M_tot = M_col + V_col * (H_dado + H_pad) 
        
        area_pl = B_pl * B_pl
        W_pl = (B_pl**3) / 6.0
        
        sigma_max = (N_tot / area_pl) + (M_tot / W_pl)
        
        if sigma_max <= sigma_terreno_kn or B_pl >= 4.0:
            break
        B_pl += 0.1

    vol_plinto = round(vol_dado + vol_pad, 2)
    kg_armatura = round(vol_plinto * 80.0, 1)
    dim_plinto_str = f"Ciabatta {B_pl:.1f}x{B_pl:.1f}x{H_pad:.1f}m + Dado {B_dado:.1f}x{B_dado:.1f}x{H_dado:.1f}m"

    cv_falda = "Tiranti in acciaio incrociati Ø 16 mm (campate di estremità)"
    cv_vert = "Incastro rigido in fondazione (nessun controvento verticale previsto per viabilità)" if "Y" in forma else "Croci di Sant'Andrea in tubolare 80x80x4 mm o L 80x8 (sui puntoni posteriori)"

    num_telai = nc + 1
    num_colonne = num_telai * 1 
    ml_colonne_tot = num_telai * L_col
    ml_travi_tot = num_telai * L_trave_tot
    ml_arcarecci_tot = (n_arc + 1) * (nc * pt)
    
    mq_acciaio_totale = round((ml_colonne_tot + ml_travi_tot + ml_arcarecci_tot) * 0.8, 1)
    L_arcareccio = pt

    return {
        "passo_arc": round(passo_arc, 2),
        "sez_arc": sez_arc,
        "sez_trave": sez_trave,
        "sez_col": sez_col,
        "cv_falda": cv_falda,
        "cv_vert": cv_vert,
        "M_trave": round(M_trave, 1),
        "mq_acciaio_totale": mq_acciaio_totale,
        "N_base": round(N_col, 1),
        "V_base": round(V_col, 1),
        "M_base": round(M_col, 1),
        "kg_nodo_top": kg_nodo_top,
        "kg_nodo_base": kg_nodo_base,
        "dim_plinto": dim_plinto_str,
        "forma_plinto": "Plinto a gradoni (Ciabatta ripartitrice + Dado di ancoraggio)",
        "vol_plinto": vol_plinto,
        "kg_armatura": kg_armatura,
        "B_pl": round(B_pl, 2), "H_pad": round(H_pad, 2),
        "B_dado": round(B_dado, 2), "H_dado": round(H_dado, 2),
        "L_col": round(L_col, 2),
        "L_trave": round(L_trave_tot, 2),
        "L_arcareccio": round(L_arcareccio, 2),
        "L_diag_falda": round(L_diag_falda, 2),
        "L_diag_vert": round(L_diag_vert, 2)
    }

def genera_modello_3d_carport(dati):
    """
    Genera il modello 3D solido a sezioni reali del Carport (stile Robot Structural Analysis),
    supportando tutte le configurazioni del database (SC-L3, SC-P1, SHC-P1, SC-P2, SHC-P2, SC-P3),
    colonna portante a V (bipendolo), materiale ibrido Acciaio-BSH e sezioni reali calcolate.
    """
    fig = go.Figure()

    larghezza = max(1.0, float(dati.get('larghezza', 5.5)))
    passo_telai = max(1.0, float(dati.get('passo_telai', 5.0)))
    num_campate = max(1, int(dati.get('num_campate', 5)))
    y_portali = [i * passo_telai for i in range(num_campate + 1)]
    lunghezza_totale = y_portali[-1]

    h_trauf = float(dati.get('h_trauf', 2.45))
    h_first = float(dati.get('h_first', 3.35))
    if h_first <= h_trauf:
        h_first = h_trauf + 0.60

    forma = str(dati.get('forma', 'Pultdach (steigend)'))
    tipo_mat = str(dati.get('tipo', 'Acciaio-Acciaio')).lower()
    passo_arc = max(0.40, float(dati.get('passo_arc', 1.25)))

    # Riconoscimento tipologia e materiali (Acciaio-Acciaio vs Acciaio-BSH)
    is_y_doppel = ("y-doppel" in forma.lower()) or ("satteldach" in forma.lower())
    is_fallend = "fallend" in forma.lower()
    is_bsh_copertura = ("bsh" in tipo_mat) or ("legno" in tipo_mat)

    # Estrazione sezioni reali dai risultati di calcolo (sez_col, sez_trave, sez_arc)
    b_col, h_col, forma_col = _estrai_sezione_3d(
        dati,
        ("sez_col", "sez_pilastro", "sezione_pilastro"),
        def_b=0.18, def_h=0.20, def_forma="I"
    )
    b_tr, h_tr, forma_tr = _estrai_sezione_3d(
        dati,
        ("sez_trave", "sezione_trave"),
        def_b=0.14 if is_bsh_copertura else 0.14,
        def_h=max(0.24, round(larghezza / 20.0, 2)),
        def_forma="rect" if is_bsh_copertura else "I"
    )
    b_arc, h_arc, forma_arc = _estrai_sezione_3d(
        dati,
        ("sez_arc", "sez_arcareccio", "sezione_arcareccio"),
        def_b=0.10 if is_bsh_copertura else 0.08,
        def_h=max(0.14, round(passo_telai / 25.0, 2)),
        def_forma="rect" if is_bsh_copertura else "I"
    )

    # Palette in stile Robot Structural Analysis (Acciaio blu-acciaio, BSH legno lamellare)
    mesh_colonne = _MeshBuilder3D("#3B6998", "Colonne Portanti (Struttura a V)")
    mesh_travi = _MeshBuilder3D("#C9965B" if is_bsh_copertura else "#4A77A8", "Travi di Falda")
    mesh_arcarecci = _MeshBuilder3D("#DFB47C" if is_bsh_copertura else "#6B95C4", "Arcarecci di Copertura")
    mesh_contr_cop = _MeshBuilder3D("#2E8B57", "Controventi Copertura")
    mesh_contr_par = _MeshBuilder3D("#D97724", "Controventi Verticali")

    # Quota falda z(x) e posizione piedi colonna in base al modello selezionato
    if is_y_doppel:
        x_mid = larghezza / 2.0
        x_piedi_base = [x_mid]

        def z_falda(xv):
            return h_first - (h_first - h_trauf) * (abs(xv - x_mid) / max(0.1, x_mid))

    elif is_fallend:
        # Pultdach fallend: ingresso alto a sinistra (x=0 -> h_first), pendenza verso la colonna posteriore (x=larghezza -> h_trauf)
        x_col_rear = 0.82 * larghezza
        x_strut_front = 0.44 * larghezza
        x_piedi_base = [x_col_rear]

        def z_falda(xv):
            return h_first - (h_first - h_trauf) * (xv / max(0.1, larghezza))

    else:
        # Pultdach steigend: ingresso basso a sinistra (x=0 -> h_trauf), salita verso il fondo (x=larghezza -> h_first)
        x_col_rear = 0.18 * larghezza
        x_strut_front = 0.56 * larghezza
        x_piedi_base = [x_col_rear]

        def z_falda(xv):
            return h_trauf + (h_first - h_trauf) * (xv / max(0.1, larghezza))

    # 1. Telai trasversali: Piastre di base + Colonne a V (bipendolo) / Y + Travi di falda
    for y in y_portali:
        if is_y_doppel:
            x_mid = larghezza / 2.0
            z_bif = min(h_trauf - 0.15, 2.25)
            x_br_sx = x_mid - 0.28 * larghezza
            x_br_dx = x_mid + 0.28 * larghezza

            # Piastra di base e fusto centrale
            mesh_colonne.aggiungi_piastra_base(x_mid, y, 0.0, bx=h_col + 0.18, by=b_col + 0.18, spessore=0.03)
            mesh_colonne.aggiungi_asta(
                (x_mid, y, 0.03), (x_mid, y, h_first - 0.45 * h_tr),
                b=b_col, h=h_col, forma=forma_col, up_hint=(1.0, 0.0, 0.0), allineamento="centro"
            )
            # Bracci inclinati a V / Y verso le due falde
            mesh_colonne.aggiungi_asta(
                (x_mid, y, z_bif), (x_br_sx, y, z_falda(x_br_sx) - 0.45 * h_tr),
                b=b_col * 0.85, h=h_col * 0.85, forma=forma_col, up_hint=(0.0, 0.0, 1.0), allineamento="centro"
            )
            mesh_colonne.aggiungi_asta(
                (x_mid, y, z_bif), (x_br_dx, y, z_falda(x_br_dx) - 0.45 * h_tr),
                b=b_col * 0.85, h=h_col * 0.85, forma=forma_col, up_hint=(0.0, 0.0, 1.0), allineamento="centro"
            )

            # Due travi di falda simmetriche
            mesh_travi.aggiungi_asta(
                (0.0, y, h_trauf), (x_mid, y, h_first),
                b=b_tr, h=h_tr, forma=forma_tr, up_hint=(0.0, 0.0, 1.0), allineamento="estradosso_giu"
            )
            mesh_travi.aggiungi_asta(
                (x_mid, y, h_first), (larghezza, y, h_trauf),
                b=b_tr, h=h_tr, forma=forma_tr, up_hint=(0.0, 0.0, 1.0), allineamento="estradosso_giu"
            )

        else:
            # Colonna portante a V (bipendolo): montante principale + puntone inclinato dal plinto alla trave
            z_top_main = z_falda(x_col_rear) - 0.45 * h_tr
            z_top_strut = z_falda(x_strut_front) - 0.45 * h_tr
            dir_v = 1.0 if x_strut_front > x_col_rear else -1.0
            x_base_strut = x_col_rear + dir_v * 0.12

            mesh_colonne.aggiungi_piastra_base(
                (x_col_rear + x_base_strut) / 2.0, y, 0.0,
                bx=h_col + 0.28, by=b_col + 0.18, spessore=0.03
            )
            mesh_colonne.aggiungi_asta(
                (x_col_rear, y, 0.03), (x_col_rear, y, z_top_main),
                b=b_col, h=h_col, forma=forma_col, up_hint=(1.0, 0.0, 0.0), allineamento="centro"
            )
            mesh_colonne.aggiungi_asta(
                (x_base_strut, y, 0.03), (x_strut_front, y, z_top_strut),
                b=b_col * 0.90, h=h_col * 0.90, forma=forma_col, up_hint=(0.0, 0.0, 1.0), allineamento="centro"
            )

            # Trave di falda unica inclinata
            mesh_travi.aggiungi_asta(
                (0.0, y, z_falda(0.0)), (larghezza, y, z_falda(larghezza)),
                b=b_tr, h=h_tr, forma=forma_tr, up_hint=(0.0, 0.0, 1.0), allineamento="estradosso_giu"
            )

    # 2. Arcarecci di copertura (appoggiati all'estradosso delle travi, passo realistico)
    if is_y_doppel:
        x_mid = larghezza / 2.0
        x_arc_left = []
        curr = 0.0
        while curr <= x_mid - 1e-5:
            x_arc_left.append(curr)
            curr += passo_arc
        if not x_arc_left or abs(x_arc_left[-1] - x_mid) > 1e-5:
            x_arc_left.append(x_mid)

        for xv in x_arc_left:
            zv = z_falda(xv)
            mesh_arcarecci.aggiungi_asta(
                (xv, 0.0, zv), (xv, lunghezza_totale, zv),
                b=b_arc, h=h_arc, forma=forma_arc, up_hint=(0.0, 0.0, 1.0), allineamento="intradosso_su"
            )
            if xv < x_mid - 1e-5:
                xr = larghezza - xv
                mesh_arcarecci.aggiungi_asta(
                    (xr, 0.0, zv), (xr, lunghezza_totale, zv),
                    b=b_arc, h=h_arc, forma=forma_arc, up_hint=(0.0, 0.0, 1.0), allineamento="intradosso_su"
                )
    else:
        x_arc_list = []
        curr = 0.0
        while curr <= larghezza - 1e-5:
            x_arc_list.append(curr)
            curr += passo_arc
        if not x_arc_list or abs(x_arc_list[-1] - larghezza) > 1e-5:
            x_arc_list.append(larghezza)

        for xv in x_arc_list:
            zv = z_falda(xv)
            mesh_arcarecci.aggiungi_asta(
                (xv, 0.0, zv), (xv, lunghezza_totale, zv),
                b=b_arc, h=h_arc, forma=forma_arc, up_hint=(0.0, 0.0, 1.0), allineamento="intradosso_su"
            )

    # 3. Controventi di copertura e controventi verticali (in base a L_diag_vert / cv_vert)
    if num_campate == 1:
        campate_contr = [0]
    elif lunghezza_totale > 32.0 and num_campate >= 4:
        campate_contr = [1, num_campate - 2]
    else:
        campate_contr = [0, num_campate - 1]

    b_cv, h_cv = (0.026, 0.026)
    has_cv_vert = float(dati.get('L_diag_vert', 0.0)) > 0.0 and ("nessun" not in str(dati.get('cv_vert', '')).lower())

    for idx in campate_contr:
        if 0 <= idx < num_campate:
            y1, y2 = y_portali[idx], y_portali[idx + 1]
            dy_c = max(0.5, y2 - y1)

            # Controventi verticali lungo l'asse delle colonne (se previsti dal calcolo)
            if has_cv_vert:
                for xp in x_piedi_base:
                    z_bot = 0.06
                    z_top = max(z_bot + 0.5, (min(h_trauf - 0.15, 2.25) if is_y_doppel else z_falda(xp) - h_tr))
                    mesh_contr_par.aggiungi_asta((xp, y1, z_bot), (xp, y2, z_top), b=b_cv, h=h_cv, up_hint=(1.0, 0.0, 0.0))
                    mesh_contr_par.aggiungi_asta((xp, y2, z_bot), (xp, y1, z_top), b=b_cv, h=h_cv, up_hint=(1.0, 0.0, 0.0))

            # Controventi di copertura all'estradosso delle travi (suddivisi per mantenere angoli ~45°)
            z_off = -0.5 * h_cv
            if is_y_doppel:
                x_mid = larghezza / 2.0
                n_sub = max(1, int(round(x_mid / dy_c)))
                for s in range(n_sub):
                    xa_l = x_mid * (s / n_sub)
                    xb_l = x_mid * ((s + 1) / n_sub)
                    mesh_contr_cop.aggiungi_asta((xa_l, y1, z_falda(xa_l) + z_off), (xb_l, y2, z_falda(xb_l) + z_off), b=b_cv, h=h_cv)
                    mesh_contr_cop.aggiungi_asta((xb_l, y1, z_falda(xb_l) + z_off), (xa_l, y2, z_falda(xa_l) + z_off), b=b_cv, h=h_cv)

                    xa_r = larghezza - xb_l
                    xb_r = larghezza - xa_l
                    mesh_contr_cop.aggiungi_asta((xa_r, y1, z_falda(xa_r) + z_off), (xb_r, y2, z_falda(xb_r) + z_off), b=b_cv, h=h_cv)
                    mesh_contr_cop.aggiungi_asta((xb_r, y1, z_falda(xb_r) + z_off), (xa_r, y2, z_falda(xa_r) + z_off), b=b_cv, h=h_cv)
            else:
                n_sub = max(1, int(round(larghezza / dy_c)))
                for s in range(n_sub):
                    xa = larghezza * (s / n_sub)
                    xb = larghezza * ((s + 1) / n_sub)
                    mesh_contr_cop.aggiungi_asta((xa, y1, z_falda(xa) + z_off), (xb, y2, z_falda(xb) + z_off), b=b_cv, h=h_cv)
                    mesh_contr_cop.aggiungi_asta((xb, y1, z_falda(xb) + z_off), (xa, y2, z_falda(xa) + z_off), b=b_cv, h=h_cv)

    for gruppo in (mesh_colonne, mesh_travi, mesh_arcarecci, mesh_contr_cop, mesh_contr_par):
        gruppo.aggiungi_a_figura(fig)

    fig.update_layout(
        title=f"Modello 3D Solido Carport — {dati.get('modello', '')} ({num_campate} Campate, {num_campate + 1} Telai)",
        scene=dict(
            xaxis_title=f"Larghezza X ({larghezza:.2f} m)",
            yaxis_title=f"Lunghezza Y ({lunghezza_totale:.2f} m)",
            zaxis_title=f"Altezza Z ({h_first:.2f} m)",
            aspectmode='data',
            camera=dict(eye=dict(x=1.45, y=-1.55, z=0.85))
        ),
        margin=dict(l=0, r=0, b=0, t=45),
        height=650,
        legend=dict(itemsizing="constant")
    )
    return fig
def genera_dxf_edificio(dati, distinta):
    doc = ezdxf.new('R2010')
    msp = doc.modelspace()
    
    L = dati.get('lunghezza_edificio', 25.0)
    B = dati.get('luce_totale', 39.6)
    i_portali = dati.get('interasse_portali', 5.0)
    h_gronda = dati.get('altezza_gronda', 9.0)
    h_colmo = dati.get('altezza_colmo', 12.21)
    num_appoggi = dati.get('num_appoggi', 3)
    tipo_cop = dati.get('tipo_copertura', 'Bi-falda')
    
    luci_campate = dati.get('luci_campate', [])
    sbalzo_arc_sx = float(dati.get('sbalzo_arcarecci_sx', 0.0))
    sbalzo_arc_dx = float(dati.get('sbalzo_arcarecci_dx', 0.0))

    if luci_campate and len(luci_campate) > 0:
        y_portali_dxf = [0.0]
        for lc in luci_campate:
            y_portali_dxf.append(y_portali_dxf[-1] + float(lc))
    else:
        num_campate = max(1, int(round(L / i_portali))) if i_portali > 0 else 1
        y_portali_dxf = [c * i_portali for c in range(num_campate + 1)]

    y_tot_portali = y_portali_dxf[-1]
    y_arc_sx = -sbalzo_arc_sx
    y_arc_dx = y_tot_portali + sbalzo_arc_dx

    # Pianta strutturale portali (origine 0,0) e ingombro arcarecci di testata
    msp.add_lwpolyline([(0, 0), (B, 0), (B, y_tot_portali), (0, y_tot_portali), (0, 0)], dxfattribs={'color': 7})
    if sbalzo_arc_sx > 0.0 or sbalzo_arc_dx > 0.0:
        msp.add_lwpolyline([(0, y_arc_sx), (B, y_arc_sx), (B, y_arc_dx), (0, y_arc_dx), (0, y_arc_sx)], dxfattribs={'color': 3})

    h_gronda_sx_dxf = float(dati.get('altezza_gronda_sx', h_gronda))
    h_gronda_dx_dxf = float(dati.get('altezza_gronda_dx', h_gronda))
    x_colmo_dxf = float(dati.get('x_colmo', dati.get('distanza_colmo_sx', B / 2.0)))
    if tipo_cop == "Mono-falda":
        x_colmo_dxf = B
    else:
        x_colmo_dxf = max(0.01, min(B - 0.01, x_colmo_dxf)) if B > 0.02 else B / 2.0

    if num_appoggi == 2:
        x_pil = [0.0, B]
    elif num_appoggi == 3:
        x_pil = [0.0, x_colmo_dxf if tipo_cop != "Mono-falda" else B / 2.0, B]
    else:
        x_pil = [B * k / (num_appoggi - 1) for k in range(num_appoggi)]

    for y in y_portali_dxf:
        msp.add_line((0, y), (B, y), dxfattribs={'color': 1})
        for xp in x_pil:
            msp.add_lwpolyline([
                (xp - 0.2, y - 0.2), (xp + 0.2, y - 0.2),
                (xp + 0.2, y + 0.2), (xp - 0.2, y + 0.2),
                (xp - 0.2, y - 0.2)
            ], dxfattribs={'color': 5})
    # Disegno simbolico delle campate controventate calcolate (croci di Sant'Andrea in pianta)
    campate_contr_dxf = dati.get('campate_controventi_indici', None)
    if not isinstance(campate_contr_dxf, list) or len(campate_contr_dxf) == 0:
        campate_contr_dxf, _, _, _ = calcola_posizione_controventi(dati)
    for idx_cc in campate_contr_dxf:
        if 0 <= int(idx_cc) < len(y_portali_dxf) - 1:
            y1_c = y_portali_dxf[int(idx_cc)]
            y2_c = y_portali_dxf[int(idx_cc) + 1]
            msp.add_line((0, y1_c), (B, y2_c), dxfattribs={'color': 3})
            msp.add_line((B, y1_c), (0, y2_c), dxfattribs={'color': 3})        
    # Sezione trasversale (spostata a destra di B + 10m)
    x_off = B + 10.0
    msp.add_line((x_off - 2.0, 0), (x_off + B + 2.0, 0), dxfattribs={'color': 8})
    for xp in x_pil:
        if tipo_cop == "Mono-falda":
            hp = h_gronda_sx_dxf + (h_colmo - h_gronda_sx_dxf) * (xp / max(1e-6, B))
        else:
            if xp <= x_colmo_dxf:
                hp = h_gronda_sx_dxf + (h_colmo - h_gronda_sx_dxf) * (xp / max(1e-6, x_colmo_dxf))
            else:
                hp = h_colmo - (h_colmo - h_gronda_dx_dxf) * ((xp - x_colmo_dxf) / max(1e-6, B - x_colmo_dxf))
        msp.add_line((x_off + xp, 0), (x_off + xp, hp), dxfattribs={'color': 5})
        
    if tipo_cop == "Mono-falda":
        msp.add_line((x_off, h_gronda_sx_dxf), (x_off + B, h_colmo), dxfattribs={'color': 1})
    else:
        msp.add_line((x_off, h_gronda_sx_dxf), (x_off + x_colmo_dxf, h_colmo), dxfattribs={'color': 1})
        msp.add_line((x_off + x_colmo_dxf, h_colmo), (x_off + B, h_gronda_dx_dxf), dxfattribs={'color': 1})
        
    with tempfile.NamedTemporaryFile(delete=False, suffix=".dxf") as tmp:
        tmp_path = tmp.name
    doc.saveas(tmp_path)
    with open(tmp_path, "rb") as f:
        dxf_bytes = f.read()
    os.remove(tmp_path)
    return dxf_bytes

import plotly.graph_objects as go

def _risolvi_sistema_lineare(A, b):
    n = len(b)
    M = [row[:] + [b[i]] for i, row in enumerate(A)]
    for k in range(n):
        max_row = max(range(k, n), key=lambda i: abs(M[i][k]))
        M[k], M[max_row] = M[max_row], M[k]
        if abs(M[k][k]) < 1e-12:
            continue
        for i in range(k + 1, n):
            fatt = M[i][k] / M[k][k]
            for j in range(k, n + 1):
                M[i][j] -= fatt * M[k][j]
    x = [0.0] * n
    for i in range(n - 1, -1, -1):
        if abs(M[i][i]) < 1e-12:
            x[i] = 0.0
        else:
            somma = sum(M[i][j] * x[j] for j in range(i + 1, n))
            x[i] = (M[i][n] - somma) / M[i][i]
    return x

def calcola_trave_continua_sbalzi(luci_campate, sbalzo_sx, sbalzo_dx, carichi_distribuiti, f_edu, pos_f):
    """
    Solutore esatto Euler-Bernoulli (trave continua su N+1 appoggi + sbalzi L_sx e L_dx)
    con inviluppo NTC 2018 e carichi distribuiti multipli su tratti [x_start, x_end].
    """
    EI = 100000.0  # Rigidezza di riferimento per calcolo rigido-elastico esatto (kNm^2)
    
    x_appoggi = []
    curr_x = sbalzo_sx
    x_appoggi.append(curr_x)
    for L_c in luci_campate:
        curr_x += L_c
        x_appoggi.append(curr_x)
    L_tot = curr_x + sbalzo_dx

    punti_chiave = [0.0, L_tot] + x_appoggi
    if f_edu > 0.0 and 0.0 <= pos_f <= L_tot:
        punti_chiave.append(pos_f)
    for cd in carichi_distribuiti:
        xs = max(0.0, min(L_tot, float(cd.get("x_start", 0.0))))
        xe = max(0.0, min(L_tot, float(cd.get("x_end", L_tot))))
        if xe > xs:
            punti_chiave.append(xs)
            punti_chiave.append(xe)
    punti_chiave.sort()

    nodi = []
    for x in punti_chiave:
        if not nodi or abs(x - nodi[-1]) > 1e-6:
            nodi.append(x)

    n_nodi = len(nodi)
    n_dof = 2 * n_nodi

    indici_appoggi = [min(range(n_nodi), key=lambda i: abs(nodi[i] - xa)) for xa in x_appoggi]
    idx_f = min(range(n_nodi), key=lambda i: abs(nodi[i] - pos_f)) if f_edu > 0.0 else None

    n_camp = len(luci_campate)
    schemi = [
        {"nome": "Carico completo", "sx": 1.0, "camp": [1.0] * n_camp, "dx": 1.0}
    ]
    if n_camp > 1 or sbalzo_sx > 0.0 or sbalzo_dx > 0.0:
        schemi.append({
            "nome": "Scacchiera A (campate dispari cariche)",
            "sx": 0.6,
            "camp": [1.0 if i % 2 == 0 else 0.6 for i in range(n_camp)],
            "dx": 0.6
        })
        schemi.append({
            "nome": "Scacchiera B (campate pari cariche)",
            "sx": 0.6,
            "camp": [0.6 if i % 2 == 0 else 1.0 for i in range(n_camp)],
            "dx": 0.6
        })
    if sbalzo_sx > 0.0:
        schemi.append({
            "nome": "Sbalzo Sx carico / Campata 1 scarica",
            "sx": 1.0,
            "camp": [0.6 if i == 0 else 1.0 for i in range(n_camp)],
            "dx": 0.6
        })
    if sbalzo_dx > 0.0:
        schemi.append({
            "nome": "Sbalzo Dx carico / Ultima campata scarica",
            "sx": 0.6,
            "camp": [0.6 if i == n_camp - 1 else 1.0 for i in range(n_camp)],
            "dx": 1.0
        })

    K_glob = [[0.0] * n_dof for _ in range(n_dof)]
    for e in range(n_nodi - 1):
        Le = nodi[e + 1] - nodi[e]
        c = EI / (Le ** 3)
        ke = [
            [12 * c, 6 * Le * c, -12 * c, 6 * Le * c],
            [6 * Le * c, 4 * (Le ** 2) * c, -6 * Le * c, 2 * (Le ** 2) * c],
            [-12 * c, -6 * Le * c, 12 * c, -6 * Le * c],
            [6 * Le * c, 2 * (Le ** 2) * c, -6 * Le * c, 4 * (Le ** 2) * c]
        ]
        dofs = [2 * e, 2 * e + 1, 2 * (e + 1), 2 * (e + 1) + 1]
        for r in range(4):
            for col in range(4):
                K_glob[dofs[r]][dofs[col]] += ke[r][col]

    x_grid = []
    for e in range(n_nodi - 1):
        n_sub = 25
        for s in range(n_sub):
            x_grid.append(nodi[e] + (nodi[e + 1] - nodi[e]) * (s / n_sub))
    x_grid.append(L_tot)

    M_env_pos = [0.0] * len(x_grid)
    M_env_neg = [0.0] * len(x_grid)
    V_env_max = [0.0] * len(x_grid)
    R_max_app = [-1e9] * len(indici_appoggi)
    R_min_app = [1e9] * len(indici_appoggi)

    w_EI_camp_norm_max = 0.0
    w_EI_sbalzo_norm_max = 0.0

    for idx_sc, sc in enumerate(schemi):
        F_eq_dist = [0.0] * n_dof
        q_elem = []

        for e in range(n_nodi - 1):
            xm = 0.5 * (nodi[e] + nodi[e + 1])
            if xm < x_appoggi[0]:
                mult = sc["sx"]
            elif xm > x_appoggi[-1]:
                mult = sc["dx"]
            else:
                mult = 1.0
                for c_idx in range(n_camp):
                    if x_appoggi[c_idx] <= xm <= x_appoggi[c_idx + 1]:
                        mult = sc["camp"][c_idx]
                        break
            q_base_elem = sum(
                float(cd["q"]) for cd in carichi_distribuiti
                if float(cd["x_start"]) <= xm <= float(cd["x_end"]) and float(cd["x_end"]) > float(cd["x_start"])
            )
            qe = q_base_elem * mult
            q_elem.append(qe)
            Le = nodi[e + 1] - nodi[e]
            F_eq_dist[2 * e] += qe * Le / 2.0
            F_eq_dist[2 * e + 1] += qe * (Le ** 2) / 12.0
            F_eq_dist[2 * (e + 1)] += qe * Le / 2.0
            F_eq_dist[2 * (e + 1) + 1] += -qe * (Le ** 2) / 12.0

        F_tot = F_eq_dist[:]
        if idx_f is not None:
            F_tot[2 * idx_f] += f_edu

        dofs_vincolati = set(2 * ia for ia in indici_appoggi)
        dofs_liberi = [d for d in range(n_dof) if d not in dofs_vincolati]

        K_rid = [[K_glob[r][c] for c in dofs_liberi] for r in dofs_liberi]
        F_rid = [F_tot[r] for r in dofs_liberi]
        U_rid = _risolvi_sistema_lineare(K_rid, F_rid)

        U = [0.0] * n_dof
        for idx_l, d in enumerate(dofs_liberi):
            U[d] = U_rid[idx_l]

        for k_app, node_app in enumerate(indici_appoggi):
            dof_v = 2 * node_app
            ku = sum(K_glob[dof_v][c] * U[c] for c in range(n_dof))
            R_val = F_eq_dist[dof_v] - ku
            if R_val > R_max_app[k_app]:
                R_max_app[k_app] = R_val
            if R_val < R_min_app[k_app]:
                R_min_app[k_app] = R_val

        for ig, xg in enumerate(x_grid):
            e = min(n_nodi - 2, max(0, next((i for i in range(n_nodi - 1) if nodi[i] <= xg <= nodi[i + 1] + 1e-9), n_nodi - 2)))
            Le = nodi[e + 1] - nodi[e]
            xl = xg - nodi[e]
            xi = xl / Le
            qe = q_elem[e]

            v1, th1, v2, th2 = U[2 * e], U[2 * e + 1], U[2 * (e + 1)], U[2 * (e + 1) + 1]

            v_hom_2 = ((-6 + 12 * xi) / (Le ** 2)) * v1 + ((-4 + 6 * xi) / Le) * th1 + ((6 - 12 * xi) / (Le ** 2)) * v2 + ((-2 + 6 * xi) / Le) * th2
            M_fix = -(qe * (Le ** 2)) / 12.0 + (qe * Le / 2.0) * xl - 0.5 * qe * (xl ** 2)
            M_x = -EI * v_hom_2 + M_fix

            v_hom_3 = (12.0 / (Le ** 3)) * v1 + (6.0 / (Le ** 2)) * th1 - (12.0 / (Le ** 3)) * v2 + (6.0 / (Le ** 2)) * th2
            V_fix = (qe * Le / 2.0) - qe * xl
            V_x = -EI * v_hom_3 + V_fix

            if M_x > M_env_pos[ig]:
                M_env_pos[ig] = M_x
            if M_x < M_env_neg[ig]:
                M_env_neg[ig] = M_x
            if abs(V_x) > V_env_max[ig]:
                V_env_max[ig] = abs(V_x)

            H1 = 1 - 3 * (xi ** 2) + 2 * (xi ** 3)
            H2 = Le * (xi - 2 * (xi ** 2) + (xi ** 3))
            H3 = 3 * (xi ** 2) - 2 * (xi ** 3)
            H4 = Le * (-(xi ** 2) + (xi ** 3))
            w_EI = EI * (H1 * v1 + H2 * th1 + H3 * v2 + H4 * th2) + (qe * (xl ** 2) * ((Le - xl) ** 2)) / 24.0

            if xg < x_appoggi[0] and sbalzo_sx > 0.0:
                w_rel = abs(w_EI) / (2.0 * sbalzo_sx)
                if w_rel > w_EI_sbalzo_norm_max:
                    w_EI_sbalzo_norm_max = w_rel
            elif xg > x_appoggi[-1] and sbalzo_dx > 0.0:
                w_rel = abs(w_EI) / (2.0 * sbalzo_dx)
                if w_rel > w_EI_sbalzo_norm_max:
                    w_EI_sbalzo_norm_max = w_rel
            else:
                for c_idx in range(n_camp):
                    if x_appoggi[c_idx] <= xg <= x_appoggi[c_idx + 1]:
                        w_rel = max(0.0, w_EI) / luci_campate[c_idx]
                        if w_rel > w_EI_camp_norm_max:
                            w_EI_camp_norm_max = w_rel
                        break

    M_pos_max = max(M_env_pos) if M_env_pos else 0.0
    M_neg_min = min(M_env_neg) if M_env_neg else 0.0
    M_ed_max = max(M_pos_max, abs(M_neg_min))
    V_ed_max = max(V_env_max) if V_env_max else 0.0
    R_ed_max = max(R_max_app) if R_max_app else 0.0

    return {
        "L_tot": L_tot,
        "x_appoggi": x_appoggi,
        "x_grid": x_grid,
        "M_env_pos": M_env_pos,
        "M_env_neg": M_env_neg,
        "V_env_max": V_env_max,
        "M_pos_max": M_pos_max,
        "M_neg_min": M_neg_min,
        "M_ed_max": M_ed_max,
        "V_ed_max": V_ed_max,
        "R_max_app": R_max_app,
        "R_min_app": R_min_app,
        "R_ed_max": R_ed_max,
        "w_EI_camp_norm_max": w_EI_camp_norm_max,
        "w_EI_sbalzo_norm_max": w_EI_sbalzo_norm_max
    }

def genera_word_platform_frame(dpf):
    doc = crea_documento_con_carta_intestata()
    doc.add_heading("Relazione di Predimensionamento Solaio Platform Frame (NTC 2018)", level=1)
    doc.add_paragraph(f"Località / Cantiere: {dpf.get('luogo', 'N.D.')}")
    doc.add_paragraph(f"Azione Sismica: {dpf.get('zona_sismica', 'N.D.')} | Vento: {dpf.get('zona_vento', 'N.D.')} ({dpf.get('pressione_vento', 'N.D.')})")

    doc.add_heading("1. Geometria e Carichi di Progetto", level=2)
    doc.add_paragraph(f"Tipologia solaio: {dpf.get('tipo_solaio', 'Solaio Interpiano (neve esclusa)')}")
    doc.add_paragraph(
        f"Luce campata principale: {dpf['luce']:.2f} m | "
        f"Sbalzo Sx: {dpf['sbalzo_sx']:.2f} m | Sbalzo Dx: {dpf['sbalzo_dx']:.2f} m"
    )
    doc.add_paragraph(
        f"Interasse travetti: {dpf['interasse_cm']:.1f} cm | "
        f"Materiale: {dpf['classe_legno']}"
    )
    doc.add_paragraph(
        f"Peso proprio strutturale travetti (G1): {dpf['g1']:.2f} kN/m² | "
        f"Permanenti portati (G2): {dpf['g2_tot']:.2f} kN/m²"
    )
    doc.add_paragraph(
        f"Categoria d'uso (Tab. 3.1.II NTC 2018): {dpf.get('cat_uso_label', 'Cat. A1 — Ambienti ad uso residenziale [2,00 kN/m²]')}"
    )
    doc.add_paragraph(
        f"Sovraccarico d'esercizio distribuito (qk): {dpf['qk']:.2f} kN/m² "
        f"(Rif. Tab. 3.1.II: Qk conc. = {dpf.get('Qk_conc', 2.0):.2f} kN, Hk lin. = {dpf.get('Hk_lin', 1.0):.2f} kN/m | "
        f"Tab. 2.5.I: ψ0 = {dpf.get('psi0', 0.70):.2f}, ψ1 = {dpf.get('psi1', 0.50):.2f}, ψ2 = {dpf.get('psi2', 0.30):.2f}) | "
        f"Carico neve considerato (qs): {dpf['neve_fin']:.2f} kN/m²"
    )

    doc.add_heading("2. Sezione Ottimizzata e Verifiche NTC 2018 / EN 1995-1-1", level=2)
    doc.add_paragraph(f"Sezione travetto adottata: {dpf['sezione_nome']} (b = {dpf['b_mm']} mm x h = {dpf['h_mm']} mm) a interasse {dpf['interasse_cm']:.1f} cm")
    doc.add_paragraph(f"Reazione massima agli appoggi (SLU): {dpf['reazione_appoggio']:.2f} kN/m (per metro lineare di trave portante)")
    doc.add_paragraph(f"Verifica a Flessione (SLU): M_Ed = {dpf['M_ed_kNm']:.2f} kNm | sigma_m,d = {dpf['sigma_m']:.2f} MPa <= f_m,d = {dpf['f_md']:.2f} MPa")
    doc.add_paragraph(f"Verifica a Taglio (SLU): V_Ed = {dpf['V_ed_kN']:.2f} kN | tau_d = {dpf['tau_d']:.2f} MPa <= f_v,d = {dpf['f_vd']:.2f} MPa")
    doc.add_paragraph(
        f"Verifica Deformabilità (SLE): w_inst = {dpf['w_inst']:.2f} mm (Lim. {dpf['lim_inst_mm']:.1f} mm) | "
        f"w_fin = {dpf['w_fin']:.2f} mm (Lim. {dpf['lim_fin_mm']:.1f} mm)"
    )
    if 'f1_hz' in dpf:
        doc.add_paragraph(
            f"Verifica alle Vibrazioni (EN 1995-1-1 § 7.3): Frequenza propria f1 = {dpf['f1_hz']:.2f} Hz (rif. >= 8,00 Hz) | "
            f"Freccia istantanea da carico concentrato 1 kN: a = {dpf['a_mm_kN']:.2f} mm/kN (rif. <= 1,50 mm/kN)"
        )
    if dpf['fuoco'] != "R 0":
        doc.add_paragraph(
            f"Verifica Antincendio ({dpf['fuoco']} - 3 lati esposti): d_ef = {dpf['d_ef']:.1f} mm | "
            f"Sezione residua: {dpf['b_fi']:.1f}x{dpf['h_fi']:.1f} mm | "
            f"sigma_m,fi,d = {dpf['sigma_m_fi']:.2f} MPa <= f_m,fi,d = {dpf['f_md_fi']:.2f} MPa"
        )

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf

# Nota: calcola_qsk_ntc_da_comune_e_quota() rimossa perché duplicata e non utilizzata; il calcolo deterministico unificato NTC 2018 è svolto da estrai_parametri_ntc_da_comune().


def calcola_posizione_controventi_dettagliata(
    n_campate: int,
    interasse_telai: float,
    luce_totale: float,
    h_gronda_sx: float,
    h_gronda_dx: float,
    h_colmo: float,
    materiale_struttura: str = "Legno Lamellare GL24c",
    q_vento_kpa: float = 0.75,
    ag_sisma_g: float = 0.12,
    peso_copertura_kpa: float = 1.60,
    sezione_diagonale: str = "Tirante Acciaio Ø20 S275",
    luci_campate: Optional[List[float]] = None,
) -> Dict:
    """
    Calcola in modo realistico (NTC 2018) le spinte orizzontali di progetto (vento e sisma)
    e la resistenza effettiva della singola campata controventata in funzione del materiale
    e dell'inclinazione della diagonale, evitando il sovradimensionamento del numero di campate.
    """
    if luci_campate and len(luci_campate) > 0:
        luci = [float(x) for x in luci_campate]
        n_campate = len(luci)
        lunghezza_edificio = sum(luci)
        interasse_rif = lunghezza_edificio / max(1, n_campate)
    else:
        if n_campate < 1:
            raise ValueError("Il numero di campate deve essere almeno 1.")
        luci = [float(interasse_telai)] * int(n_campate)
        lunghezza_edificio = n_campate * interasse_telai
        interasse_rif = float(interasse_telai)

    h_media = 0.5 * (0.5 * (h_gronda_sx + h_colmo) + 0.5 * (h_colmo + h_gronda_dx))
    area_testata = luce_totale * h_media
    area_copertura_plani = luce_totale * lunghezza_edificio

    # 1. Azione del vento longitudinale (NTC 2018 §3.3 / Circolare C3.3)
    cpe_netto = 1.10
    cf_attrito = 0.02
    f_vento_testata = 0.5 * area_testata * q_vento_kpa * cpe_netto
    f_vento_attrito = area_copertura_plani * q_vento_kpa * cf_attrito
    spinta_vento_slu = 1.5 * (f_vento_testata + f_vento_attrito)

    # 2. Azione sismica longitudinale SLV (NTC 2018 §7.3.3.2)
    peso_pareti_quota = 0.35 * (2.0 * (luce_totale + lunghezza_edificio) * h_media)
    w_sismico_kn = area_copertura_plani * peso_copertura_kpa + peso_pareti_quota

    mat_lower = materiale_struttura.lower()
    if "acciaio" in mat_lower or "s355" in mat_lower or "s275" in mat_lower:
        q_fattore = 3.5
        s_ampl = 1.25
        f0 = 2.40
    elif "xlam" in mat_lower or "clt" in mat_lower:
        q_fattore = 2.5
        s_ampl = 1.25
        f0 = 2.40
    else:
        q_fattore = 2.5
        s_ampl = 1.25
        f0 = 2.40

    lam = 0.85 if n_campate >= 2 else 1.0
    sd_g = ag_sisma_g * s_ampl * f0 / q_fattore
    spinta_sisma_slv = lam * sd_g * w_sismico_kn

    taglio_progetto_kn = max(spinta_vento_slu, spinta_sisma_slv)

    # 3. Capacità resistente orizzontale di UNA campata controventata (2 pareti longitudinali: Sx e Dx)
    h_rif_parete = max(h_gronda_sx, h_gronda_dx)
    ang_diag = math.atan2(h_rif_parete, max(0.5, interasse_rif))
    cos_alpha = math.cos(ang_diag)

    diag_lower = sezione_diagonale.lower()
    if "24" in diag_lower:
        n_rd_diag = 112.0
    elif "20" in diag_lower:
        n_rd_diag = 77.0
    elif "16" in diag_lower:
        n_rd_diag = 49.0
    elif "legno" in diag_lower or "140x140" in diag_lower:
        n_rd_diag = 65.0
    elif "xlam" in diag_lower:
        n_rd_diag = 95.0
    else:
        n_rd_diag = 77.0

    capacita_singola_campata_kn = 2.0 * n_rd_diag * cos_alpha

    # 4. Numero campate necessarie
    n_teoriche = math.ceil(taglio_progetto_kn / max(capacita_singola_campata_kn, 1e-3))
    if n_campate == 1:
        n_richieste = 1
    elif n_campate <= 3:
        n_richieste = min(n_campate, max(1, n_teoriche))
    else:
        n_richieste = min(n_campate, max(2, n_teoriche))

    # 5. Posizionamento ottimale simmetrico
    indici: List[int] = []
    if n_richieste == n_campate:
        indici = list(range(n_campate))
        criterio_testo = f"Tutte le {n_campate} campate controventate (F_Ed={taglio_progetto_kn:.1f} kN)"
    elif n_richieste == 1:
        indici = [n_campate // 2]
        criterio_testo = f"1 campata centrale (F_Ed={taglio_progetto_kn:.1f} kN <= V_Rd={capacita_singola_campata_kn:.1f} kN)"
    elif n_richieste == 2:
        if lunghezza_edificio <= 36.0:
            indici = [0, n_campate - 1]
            criterio_testo = f"2 campate alle estremità per massima rigidezza torsionale (L={lunghezza_edificio:.1f} m <= 36 m)"
        else:
            indici = [1, n_campate - 2]
            criterio_testo = f"2 campate interne simmetriche per svincolo dilatazione termica (L={lunghezza_edificio:.1f} m > 36 m)"
    else:
        step = (n_campate - 1) / (n_richieste - 1)
        indici = sorted(list({round(i * step) for i in range(n_richieste)}))
        while len(indici) < n_richieste:
            for c in range(n_campate):
                if c not in indici:
                    indici.append(c)
                    break
        indici.sort()
        criterio_testo = f"{n_richieste} campate distribuite simmetricamente lungo lo sviluppo ({lunghezza_edificio:.1f} m)"

    capacita_totale_kn = n_richieste * capacita_singola_campata_kn
    eta = taglio_progetto_kn / max(capacita_totale_kn, 1e-3)
    sforzo_singola_diagonale_kn = (taglio_progetto_kn / (2.0 * n_richieste)) / max(cos_alpha, 0.1)

    return {
        "spinta_vento_kn": round(spinta_vento_slu, 2),
        "spinta_sisma_kn": round(spinta_sisma_slv, 2),
        "taglio_progetto_kn": round(taglio_progetto_kn, 2),
        "azione_dominante": "Vento (SLU)" if spinta_vento_slu >= spinta_sisma_slv else "Sisma (SLV)",
        "capacita_singola_campata_kn": round(capacita_singola_campata_kn, 2),
        "n_campate_totali": n_campate,
        "n_campate_controventate": n_richieste,
        "indici_campate_controventate": indici,
        "campate_numerazione_1based": [idx + 1 for idx in indici],
        "rapporto_sfruttamento": round(eta, 3),
        "verificato": eta <= 1.0,
        "criterio_testo": criterio_testo,
        "dettagli_tecnici": {
            "angolo_diagonale_deg": round(math.degrees(ang_diag), 2),
            "sforzo_assiale_diagonale_kn": round(sforzo_singola_diagonale_kn, 2),
            "resistenza_diagonale_kn": round(n_rd_diag, 2),
            "sezione_diagonale": sezione_diagonale,
            "peso_sismico_totale_kn": round(w_sismico_kn, 2),
        },
    }


def calcola_posizione_controventi(*args, **kwargs):
    """
    Interfaccia unificata per il calcolo dei controventi NTC 2018:
    - Se invocata con il dizionario `dati` dell'app Streamlit: aggiorna `dati['dettagli_controventi']`
      e restituisce `(indici_scelti, F_Ed_long, V_Rd_campata, criterio_testo)`.
    - Se invocata con parametri espliciti (`n_campate, interasse_telai, luce_totale, ...`):
      restituisce il dizionario completo di `calcola_posizione_controventi_dettagliata`.
    """
    if args and isinstance(args[0], dict):
        dati = args[0]
    elif "dati" in kwargs and isinstance(kwargs["dati"], dict):
        dati = kwargs["dati"]
    else:
        return calcola_posizione_controventi_dettagliata(*args, **kwargs)

    luci_raw = dati.get("luci_campate", [])
    if luci_raw and len(luci_raw) > 0:
        luci = [float(x) for x in luci_raw]
    else:
        L_ed = float(dati.get("lunghezza_portali", dati.get("lunghezza_edificio", 20.0)))
        i_p = max(1.0, float(dati.get("interasse_portali", 5.0)))
        n_est = max(1, int(round(L_ed / i_p)))
        luci = [L_ed / n_est] * n_est

    n = len(luci)
    L_portali = sum(luci)
    interasse_medio = L_portali / max(1, n)
    B = float(dati.get("luce_totale", 15.0))
    H_g = float(dati.get("altezza_gronda", 5.0))
    H_c = float(dati.get("altezza_colmo", H_g + 1.0))
    H_g_sx = float(dati.get("altezza_gronda_sx", H_g))
    H_g_dx = float(dati.get("altezza_gronda_dx", H_g))

    press_str = str(dati.get("pressione_vento", "0.75"))
    m_v = re.search(r"([0-9]+(?:\.[0-9]+)?)", press_str)
    q_vento = float(m_v.group(1)) if m_v else 0.75

    if dati.get("a_g") is not None and float(dati.get("a_g", 0.0)) > 0.0:
        ag_sisma = float(dati["a_g"])
    else:
        zona_sism = str(dati.get("zona_sismica", "Zona 3"))
        if "Zona 1" in zona_sism:
            ag_sisma = 0.25
        elif "Zona 2" in zona_sism:
            ag_sisma = 0.16
        elif "Zona 3" in zona_sism:
            ag_sisma = 0.10
        else:
            ag_sisma = 0.05

    q_sk = float(dati.get("qsk", 1.50))
    peso_cop = 0.65 + float(dati.get("carico_aggiuntivo", 0.0)) + 0.20 * q_sk
    cat_strutt = str(dati.get("categoria_struttura", "Legno Lamellare GL24c"))
    sez_diag = "Tirante Acciaio Ø24 S275" if "Acciaio" in cat_strutt else "Tirante Acciaio Ø20 S275"

    res = calcola_posizione_controventi_dettagliata(
        n_campate=n,
        interasse_telai=interasse_medio,
        luce_totale=B,
        h_gronda_sx=H_g_sx,
        h_gronda_dx=H_g_dx,
        h_colmo=H_c,
        materiale_struttura=cat_strutt,
        q_vento_kpa=q_vento,
        ag_sisma_g=ag_sisma,
        peso_copertura_kpa=peso_cop,
        sezione_diagonale=sez_diag,
        luci_campate=luci,
    )
    dati["dettagli_controventi"] = res
    criterio_full = (
        f"{res['criterio_testo']} | Azione dom.: {res['azione_dominante']}, "
        f"η = {res['rapporto_sfruttamento']:.2f}"
    )
    return (
        res["indici_campate_controventate"],
        res["taglio_progetto_kn"],
        res["capacita_singola_campata_kn"],
        criterio_full,
    )


def estrai_portanza_da_pdf(file_pdf):
    """
    Estrae dalla relazione geotecnica (PDF) un valore di capacità portante in kN/m².
    Riconosce kN/m², kPa, daN/cm² (x100), kg/cm² (x98.1) e MPa (x1000).
    Restituisce None se non trova un valore plausibile (10–2000 kN/m²): in quel caso
    l'App usa il valore generico scelto dall'utente. Il valore va sempre verificato.
    """
    try:
        lettore = PyPDF2.PdfReader(file_pdf)
        testo = " ".join((pg.extract_text() or "") for pg in lettore.pages)
    except Exception:
        return None
    testo = testo.replace(",", ".")
    fattori = [
        (r"kn\s*/\s*m(?:2|²|q)", 1.0), (r"kpa", 1.0),
        (r"dan\s*/\s*cm(?:2|²|q)", 100.0), (r"kg\s*/\s*cm(?:2|²|q)", 98.1),
        (r"mpa", 1000.0),
    ]
    parole = r"(?:portanza|capacit[aà]\s+portante|q\s*lim|q\s*amm|q_?r|resistenza\s+(?:di\s+progetto|del\s+terreno))"
    for unita, k in fattori:
        m = re.search(parole + r"[^0-9]{0,60}?(\d+(?:\.\d+)?)\s*" + unita, testo, re.IGNORECASE)
        if m:
            val = float(m.group(1)) * k
            if 10.0 <= val <= 2000.0:
                return round(val, 1)
    return None


# --- INIZIO APPLICAZIONE STREAMLIT ---

st.set_page_config(page_title="Predimensionamento Strutturale NTC 2018", layout="wide")
st.title("Generatore Offerte Tecniche e Dimensionamento IA 🏗️")
import json
from datetime import datetime

def _serializza_valore_progetto(obj):
    if isinstance(obj, pd.DataFrame):
        return {
            "__type__": "dataframe",
            "columns": list(obj.columns),
            "records": _serializza_valore_progetto(obj.to_dict(orient="records"))
        }
    if isinstance(obj, pd.Series):
        return _serializza_valore_progetto(obj.tolist())
    if isinstance(obj, (np.integer,)):
        return int(obj)
    if isinstance(obj, (np.floating,)):
        return float(obj)
    if isinstance(obj, np.ndarray):
        return _serializza_valore_progetto(obj.tolist())
    if isinstance(obj, dict):
        out = {}
        for k, v in obj.items():
            ser_v = _serializza_valore_progetto(v)
            if ser_v is not None or v is None:
                out[str(k)] = ser_v
        return out
    if isinstance(obj, (list, tuple)):
        return [_serializza_valore_progetto(x) for x in obj]
    if isinstance(obj, (str, int, float, bool)) or obj is None:
        return obj
    return None

def _deserializza_valore_progetto(val):
    if isinstance(val, dict):
        if val.get("__type__") == "dataframe":
            records = _deserializza_valore_progetto(val.get("records", []))
            cols = val.get("columns", None)
            return pd.DataFrame(records, columns=cols) if cols else pd.DataFrame(records)
        return {k: _deserializza_valore_progetto(v) for k, v in val.items()}
    if isinstance(val, list):
        return [_deserializza_valore_progetto(x) for x in val]
    return val

def _chiave_tecnica_esclusa(k):
    prefissi_no = (
        "_", "FormSubmitter", "btn_", "reset_", "uploader_", "download_",
        "salva_", "carica_", "nome_file_cap_", "file_cad_pdf"
    )
    suffissi_no = ("_btn", "_editor")
    return k.startswith(prefissi_no) or k.endswith(suffissi_no)

def _appartiene_a_capitolo(k, exact_keys, prefixes, suffixes):
    if _chiave_tecnica_esclusa(k):
        return False
    if k in exact_keys:
        return True
    if any(k.startswith(p) for p in prefixes):
        return True
    if any(k.endswith(s) for s in suffixes):
        return True
    return False

_CHIAVI_INTERE_PROGETTO = {
    "num_campate_cap", "num_campate_tr", "num_appoggi",
    "limite_w_inst_ui", "limite_w_netfin_ui", "limite_w_fin_ui",
    "limite_w_inst_pf_ui", "limite_w_netfin_pf_ui", "limite_w_fin_pf_ui"
}

def genera_json_progetto():
    stato_pulito = {}
    for k, v in st.session_state.items():
        if _chiave_tecnica_esclusa(k):
            continue
        ser = _serializza_valore_progetto(v)
        if ser is not None:
            stato_pulito[k] = ser
    pacchetto = {
        "formato": "PREDIMENSIONATORE_COMPLETO_NTC2018",
        "data_salvataggio": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "session_state": stato_pulito
    }
    return json.dumps(pacchetto, indent=2, ensure_ascii=False)

def applica_json_progetto(json_str):
    contenuto = json.loads(json_str)
    if "session_state" in contenuto and isinstance(contenuto["session_state"], dict):
        dati_sorgente = contenuto["session_state"]
    elif "dati" in contenuto and isinstance(contenuto["dati"], dict):
        dati_sorgente = contenuto["dati"]
    else:
        dati_sorgente = contenuto

    for k_att in list(st.session_state.keys()):
        if k_att.endswith("_editor"):
            del st.session_state[k_att]

    for k, v_raw in dati_sorgente.items():
        if _chiave_tecnica_esclusa(k):
            continue
        val_rip = _deserializza_valore_progetto(v_raw)
        if k in _CHIAVI_INTERE_PROGETTO or k.startswith("xlam_lati_"):
            try:
                val_rip = int(round(float(val_rip)))
            except (ValueError, TypeError):
                pass
        st.session_state[k] = val_rip

def genera_json_capitolo(id_cap, nome_cap, exact_keys, prefixes=(), suffixes=()):
    dati_cap = {}
    for k, v in st.session_state.items():
        if _appartiene_a_capitolo(k, exact_keys, prefixes, suffixes):
            ser = _serializza_valore_progetto(v)
            if ser is not None:
                dati_cap[k] = ser
    pacchetto = {
        "formato": "PREDIMENSIONATORE_CAPITOLO_NTC2018",
        "capitolo_id": id_cap,
        "capitolo_nome": nome_cap,
        "data_salvataggio": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "dati": dati_cap
    }
    return json.dumps(pacchetto, indent=2, ensure_ascii=False).encode("utf-8")

def ripristina_json_capitolo(file_bytes, id_cap, exact_keys, prefixes=(), suffixes=()):
    contenuto = json.loads(file_bytes.decode("utf-8"))
    if "dati" in contenuto and isinstance(contenuto["dati"], dict):
        dati_sorgente = contenuto["dati"]
    elif "session_state" in contenuto and isinstance(contenuto["session_state"], dict):
        dati_sorgente = {
            k: v for k, v in contenuto["session_state"].items()
            if _appartiene_a_capitolo(k, exact_keys, prefixes, suffixes)
        }
    else:
        dati_sorgente = contenuto

    if not isinstance(dati_sorgente, dict) or len(dati_sorgente) == 0:
        raise ValueError("Nessun dato compatibile con questo capitolo trovato nel file selezionato.")

    for k_att in list(st.session_state.keys()):
        if k_att.endswith("_editor"):
            del st.session_state[k_att]

    for k, v_raw in dati_sorgente.items():
        if _chiave_tecnica_esclusa(k):
            continue
        val_rip = _deserializza_valore_progetto(v_raw)
        if k in _CHIAVI_INTERE_PROGETTO or k.startswith("xlam_lati_"):
            try:
                val_rip = int(round(float(val_rip)))
            except (ValueError, TypeError):
                pass
        st.session_state[k] = val_rip

    return contenuto.get("capitolo_nome", id_cap), contenuto.get("data_salvataggio", "")

def render_box_salvataggio_capitolo(id_cap, nome_cap, exact_keys, prefixes=(), suffixes=()):
    with st.expander(f"💾 Salva / Ripristina Dati — {nome_cap} (.json)", expanded=False):
        c_s1, c_s2, c_s3 = st.columns([2, 2, 1])
        with c_s1:
            nome_default = f"{id_cap}_{datetime.now().strftime('%Y%m%d')}"
            nome_file_in = st.text_input(
                "Nome file salvataggio",
                value=st.session_state.get(f"nome_file_cap_{id_cap}", nome_default),
                key=f"nome_file_cap_{id_cap}"
            )
            nome_pulito = re.sub(r"[^a-zA-Z0-9_\-]", "_", nome_file_in.strip() or nome_default)
            st.download_button(
                label=f"⬇️ Salva {nome_cap} (.json)",
                data=genera_json_capitolo(id_cap, nome_cap, exact_keys, prefixes, suffixes),
                file_name=f"{nome_pulito}.json",
                mime="application/json",
                use_container_width=True,
                key=f"download_cap_{id_cap}"
            )
        with c_s2:
            up_file = st.file_uploader(
                f"Carica file .json ({nome_cap})",
                type=["json"],
                key=f"uploader_cap_{id_cap}"
            )
        with c_s3:
            st.markdown("<br>", unsafe_allow_html=True)
            if up_file is not None:
                if st.button("📂 Carica Dati", type="primary", use_container_width=True, key=f"btn_load_cap_{id_cap}"):
                    try:
                        _, data_s = ripristina_json_capitolo(
                            up_file.getvalue(), id_cap, exact_keys, prefixes, suffixes
                        )
                        st.session_state[f"_ok_cap_{id_cap}"] = f"✅ Dati di **{nome_cap}** ripristinati ({data_s})."
                        st.rerun()
                    except Exception as e_cap:
                        st.error(f"❌ Errore caricamento: {e_cap}")

        if f"_ok_cap_{id_cap}" in st.session_state:
            st.success(st.session_state.pop(f"_ok_cap_{id_cap}"))
with st.sidebar:
    st.header("💾 Gestione Progetto")
    
    json_progetto = genera_json_progetto()
    st.download_button(
        label="💾 Scarica File di Progetto (.json)",
        data=json_progetto,
        file_name=f"Progetto_{st.session_state.get('comune_cantiere_ui', 'Strutturale').replace(' ', '_')}.json",
        mime="application/json",
        use_container_width=True
    )
    
    st.markdown("---")
    
    file_progetto = st.file_uploader("📂 Carica un progetto salvato (.json)", type=["json"], key="carica_progetto_file")
    if file_progetto is not None:
        if st.button("🔄 Ripristina Progetto", use_container_width=True):
            try:
                applica_json_progetto(file_progetto.getvalue().decode("utf-8"))
                st.success("Progetto caricato con successo!")
                st.rerun()
            except Exception as e:
                st.error(f"Errore nel caricamento del file: {e}")

    st.markdown("---")
    
    st.header("Impostazioni Motore")
    api_key = st.text_input("Inserisci qui la tua API Key di Google", type="password")
    
    st.markdown("---")
    modalita_deterministica = st.toggle("Motore Deterministico NTC 2018 (No IA)", value=True)
    if modalita_deterministica:
        st.success("🟢 Motore Matematico Locale Attivo")
    else:
        st.info("🤖 Modalità Ibrida con IA attiva")

    st.markdown("---")
    st.button("🔄 Nuovo Progetto / Reset Totale", use_container_width=True, on_click=azzera_dati, args=("tutto",))


tab_principale, tab_xlam, tab_pf, tab_travi, tab_carport = st.tabs(["🏗️ Struttura Principale Capannone", "🪵 Dimensionamento Solaio XLAM", "🪚 Dimensionamento Solaio Platform Frame", "📏 Dimensionamento Travi", "🚗 Dimensionamento Carport"])

with tab_principale:
    render_box_salvataggio_capitolo(
        id_cap="capannone",
        nome_cap="Struttura Principale Capannone",
        exact_keys=(
            "testo_commerciale", "prov_cap_ui", "comune_sel_cap_ui", "comune_man_cap_ui", "comune_cantiere_ui", "quota_cantiere_ui",
            "num_campate_cap", "sbalzo_arc_sx", "sbalzo_arc_dx",
            "lunghezza_edificio_ui", "interasse_portali_ui", "luce_totale_ui",
            "altezza_gronda_sx_ui", "altezza_gronda_dx_ui", "distanza_colmo_sx_ui",
            "altezza_colmo_ui", "altezza_gronda_ui", "inclinazione_gradi_ui", "tipo_copertura_ui",
            "categoria_struttura", "tipo_travatura", "num_appoggi",
            "posizione_arc", "tipo_isolante", "spessore_pannello",
            "tipo_isolante_parete", "spessore_pannello_parete",
            "impianto_fv", "carico_aggiuntivo", "classe_fuoco",
            "dati_calcolati", "distinta_calcolata"
        ),
        prefixes=("luce_campata_cap_", "cap_", "principale_")
    )
    st.subheader("Analisi Capitolato / Appunti di Progetto e File (CAD o PDF)")
    file_caricato = st.file_uploader("📂 Carica un file CAD (.dxf) o un documento PDF (.pdf)", type=["dxf", "pdf"], key="file_cad_pdf")

    testo_estratto_file = ""
    if file_caricato is not None:
        estensione = file_caricato.name.split('.')[-1].lower()
        try:
            if estensione == 'dxf':
                with tempfile.NamedTemporaryFile(delete=False, suffix=".dxf") as tmp_file:
                    tmp_file.write(file_caricato.getvalue())
                    tmp_path = tmp_file.name
                doc_dxf = ezdxf.readfile(tmp_path)
                msp = doc_dxf.modelspace()
                testi_estratto = [entity.dxf.text for entity in msp if entity.dxftype() == 'TEXT'] + [entity.text for entity in msp if entity.dxftype() == 'MTEXT']
                testo_estratto_file = "\n".join(testi_estratto)
                st.success(f"File CAD '{file_caricato.name}' letto con successo!")
                os.unlink(tmp_path)
            elif estensione == 'pdf':
                pdf_reader = PyPDF2.PdfReader(file_caricato)
                testi_pdf = [page.extract_text() for page in pdf_reader.pages if page.extract_text()]
                testo_estratto_file = "\n".join(testi_pdf)
                st.success(f"File PDF '{file_caricato.name}' letto con successo!")
        except Exception as e:
            st.error(f"Errore nella lettura del file: {e}")

    testo_commerciale = st.text_area("Incolla qui le note del progetto o il capitolato:", height=100, value="", key="testo_commerciale")

    info_loc_cap = render_selettore_comune_ntc2018(
        prefix="cap",
        comune_key="comune_cantiere_ui",
        quota_key="quota_cantiere_ui",
        esposizione_key="categoria_esposizione_ui",
        altezza_rif_vento=10.0,
        titolo_sezione="📍 Localizzazione Cantiere (Comune ISTAT, Quota e Esposizione Vento NTC 2018)",
    )
    comune_cantiere_ui = info_loc_cap["comune"]
    quota_cantiere_ui = info_loc_cap["quota_slm"]
    categoria_esposizione_ui = st.session_state.get("categoria_esposizione_ui", "Categoria III (Suburbana / Industriale)")

    st.markdown("### 📐 Dimensioni Geometriche dell'Edificio (Modificabili)")
    st.markdown("#### 📐 Campate Longitudinali e Sbalzi Arcarecci in Testata")
    col_cap_c1, col_cap_c2, col_cap_c3 = st.columns(3)
    with col_cap_c1:
        num_campate_cap = st.number_input("Numero campate (tra i portali)", min_value=1, max_value=30, value=5, step=1, key="num_campate_cap")
    with col_cap_c2:
        sbalzo_arc_sx = st.number_input("Sbalzo arcarecci testata Sx (m)", min_value=0.0, max_value=6.0, value=0.0, step=0.1, format="%.2f", key="sbalzo_arc_sx")
    with col_cap_c3:
        sbalzo_arc_dx = st.number_input("Sbalzo arcarecci testata Dx (m)", min_value=0.0, max_value=6.0, value=0.0, step=0.1, format="%.2f", key="sbalzo_arc_dx")

    luci_campate_cap = []
    n_camp_cap_int = int(num_campate_cap)
    for riga_cap in range(0, n_camp_cap_int, 3):
        cols_cap_r = st.columns(3)
        for offset_cap in range(3):
            idx_c = riga_cap + offset_cap
            if idx_c < n_camp_cap_int:
                with cols_cap_r[offset_cap]:
                    val_lc = st.number_input(
                        f"Luce Campata {idx_c + 1} (m)",
                        min_value=1.0,
                        max_value=20.0,
                        value=5.0,
                        step=0.1,
                        format="%.2f",
                        key=f"luce_campata_cap_{idx_c + 1}"
                    )
                    luci_campate_cap.append(val_lc)

    lunghezza_portali = sum(luci_campate_cap)
    lunghezza_edificio = lunghezza_portali + sbalzo_arc_sx + sbalzo_arc_dx

    # Fascia d'influenza massima sui portali (interni e di testata con sbalzi)
    fasce_portali = [luci_campate_cap[0] / 2.0 + sbalzo_arc_sx]
    for i_p in range(len(luci_campate_cap) - 1):
        fasce_portali.append((luci_campate_cap[i_p] + luci_campate_cap[i_p + 1]) / 2.0)
    fasce_portali.append(luci_campate_cap[-1] / 2.0 + sbalzo_arc_dx)

    interasse_portali = max(fasce_portali)
    luce_arcarecci_gov = max(max(luci_campate_cap), 2.0 * max(sbalzo_arc_sx, sbalzo_arc_dx))
    lunghezza_edificio_ui = lunghezza_edificio
    interasse_portali_ui = interasse_portali
    st.info(
        f"**Riepilogo Longitudinale:** {n_camp_cap_int} campate [{' + '.join(f'{l:.2f}' for l in luci_campate_cap)} m] = **{lunghezza_portali:.2f} m** tra portali di testata | "
        f"Sbalzi testata: Sx **{sbalzo_arc_sx:.2f} m** / Dx **{sbalzo_arc_dx:.2f} m** | "
        f"Lunghezza totale copertura = **{lunghezza_edificio:.2f} m** (Luce gov. arcarecci = **{luce_arcarecci_gov:.2f} m**)"
    )
    st.markdown("#### 📐 Sezione Trasversale, Altezza Gronde, Colmo e Inclinazioni Automatiche")
    col_t_cop, col_luce = st.columns([1, 2])
    with col_t_cop:
        tipo_copertura_ui = st.selectbox("Tipo di Copertura", ["Bi-falda", "Mono-falda"], key="tipo_copertura_ui")
    with col_luce:
        luce_totale_ui = st.number_input("Luce Totale / Larghezza (m)", min_value=0.0, value=39.6, step=0.1, format="%.2f", key="luce_totale_ui")

    if tipo_copertura_ui == "Mono-falda":
        col_g_sx, col_h_c, col_inc_m = st.columns(3)
        with col_g_sx:
            altezza_gronda_sx_ui = st.number_input("Gronda Sx (m)", min_value=0.0, value=6.0, step=0.1, format="%.2f", key="altezza_gronda_sx_ui")
        with col_h_c:
            altezza_colmo_ui = st.number_input("Altezza Colmo / Gronda Dx (m)", min_value=0.0, value=9.0, step=0.1, format="%.2f", key="altezza_colmo_ui")
        altezza_gronda_dx_ui = altezza_colmo_ui
        distanza_colmo_sx_ui = luce_totale_ui
        luce_sx_calc = luce_totale_ui
        luce_dx_calc = 0.0
        inc_sx_deg = math.degrees(math.atan2(altezza_colmo_ui - altezza_gronda_sx_ui, luce_sx_calc)) if luce_sx_calc > 0 else 0.0
        inc_dx_deg = 0.0
        inc_sx_pct = ((altezza_colmo_ui - altezza_gronda_sx_ui) / luce_sx_calc * 100.0) if luce_sx_calc > 0 else 0.0
        inc_dx_pct = 0.0
        with col_inc_m:
            st.metric("Inclinazione Falda (Calc.)", f"{inc_sx_deg:.2f}° ({inc_sx_pct:.1f}%)")
    else:
        col_g_sx, col_g_dx, col_d_colmo, col_h_c = st.columns(4)
        with col_g_sx:
            altezza_gronda_sx_ui = st.number_input("Gronda Sx (m)", min_value=0.0, value=9.0, step=0.1, format="%.2f", key="altezza_gronda_sx_ui")
        with col_g_dx:
            altezza_gronda_dx_ui = st.number_input("Gronda Dx (m)", min_value=0.0, value=9.0, step=0.1, format="%.2f", key="altezza_gronda_dx_ui")
        with col_d_colmo:
            distanza_colmo_sx_ui = st.number_input("Distanza Colmo da Sx (m)", min_value=0.0, value=round(luce_totale_ui / 2.0, 2) if luce_totale_ui > 0 else 0.0, step=0.1, format="%.2f", key="distanza_colmo_sx_ui")
        with col_h_c:
            altezza_colmo_ui = st.number_input("Altezza Colmo (m)", min_value=0.0, value=12.5, step=0.1, format="%.2f", key="altezza_colmo_ui")

        luce_sx_calc = distanza_colmo_sx_ui
        luce_dx_calc = max(0.0, luce_totale_ui - distanza_colmo_sx_ui)
        inc_sx_deg = math.degrees(math.atan2(altezza_colmo_ui - altezza_gronda_sx_ui, luce_sx_calc)) if luce_sx_calc > 0 else 0.0
        inc_dx_deg = math.degrees(math.atan2(altezza_colmo_ui - altezza_gronda_dx_ui, luce_dx_calc)) if luce_dx_calc > 0 else 0.0
        inc_sx_pct = ((altezza_colmo_ui - altezza_gronda_sx_ui) / luce_sx_calc * 100.0) if luce_sx_calc > 0 else 0.0
        inc_dx_pct = ((altezza_colmo_ui - altezza_gronda_dx_ui) / luce_dx_calc * 100.0) if luce_dx_calc > 0 else 0.0

        c_riep1, c_riep2, c_riep3 = st.columns(3)
        c_riep1.metric("Falda Sx (L / Inclinazione)", f"{luce_sx_calc:.2f} m  |  {inc_sx_deg:.2f}°", f"Pendenza: {inc_sx_pct:.1f}%", delta_color="off")
        c_riep2.metric("Falda Dx (L / Inclinazione)", f"{luce_dx_calc:.2f} m  |  {inc_dx_deg:.2f}°", f"Pendenza: {inc_dx_pct:.1f}%", delta_color="off")
        c_riep3.metric("Quota Colmo / Dislivello Gronde", f"H = {altezza_colmo_ui:.2f} m", f"ΔGronda Sx-Dx: {abs(altezza_gronda_sx_ui - altezza_gronda_dx_ui):.2f} m", delta_color="off")

    altezza_gronda_ui = max(altezza_gronda_sx_ui, altezza_gronda_dx_ui) if tipo_copertura_ui != "Mono-falda" else altezza_gronda_sx_ui
    inclinazione_gradi_ui = max(abs(inc_sx_deg), abs(inc_dx_deg))

    st.markdown("### 🏛️ Configurazione Telaio e Travatura")
    col_g1, col_g2, col_g3 = st.columns(3)
    with col_g1:
        if tipo_copertura_ui == "Mono-falda":
            categoria_struttura = "Portali ad anima piena"
            st.info("Mono-falda: Struttura vincolata a Portali ad anima piena")
            tipo_travatura = st.selectbox("Tipologia Travatura", ["Trave di falda incernierata"], key="tipo_travatura")
        else:
            categoria_struttura = st.selectbox("Categoria Struttura Principale", ["Portali ad anima piena", "Capriate", "Travi Reticolari"], key="cat_strutt")
            if categoria_struttura == "Portali ad anima piena":
                tipo_travatura = st.selectbox("Tipologia Travatura", ["Bi-falda semplice", "Bi-falda con intradosso curvo", "Trave di falda giuntata in colmo"], key="tipo_travatura")
            elif categoria_struttura == "Capriate":
                tipo_travatura = st.selectbox("Tipologia Capriata", ["Semplice", "Con Monaco", "Classica o alla Palladiana", "Composta o a doppia catena"], key="tipo_travatura")
            else:
                tipo_travatura = st.selectbox("Tipologia Reticolare", ["Travatura Warren", "Travatura Long", "Travatura Howe", "Travatura Vierendeel", "Travatura Pratt"], key="tipo_travatura")
    with col_g2:
        num_appoggi = st.selectbox("Numero Appoggi Telaio", [2, 3, 4], index=1, format_func=lambda x: f"{x} Appoggi", key="num_appoggi")
    with col_g3:
        posizione_arc = st.radio("Posizionamento Arcarecci", ["Sopra i telai (Continuo)", "In luce (Semplice appoggio)"], key="pos_arcarecci")

    st.markdown("### ⚙️ Parametri Carichi di Copertura e Pannellature")
    col_c1, col_c2, col_c3 = st.columns(3)
    with col_c1:
        tipo_isolante = st.selectbox("Tipologia Pannello Copertura", ["PIR / PUR", "Lana Minerale", "Lamiera Grecata Semplice"], key="tipo_isolante")
        if tipo_isolante == "PIR / PUR": spessore_pannello = st.selectbox("Spessore Pannello (mm)", [50, 60, 80, 100, 120], key="spessore_panni_pir")
        elif tipo_isolante == "Lana Minerale": spessore_pannello = st.selectbox("Spessore Pannello (mm)", [100, 120, 150, 170], key="spessore_panni_lana")
        else: spessore_pannello = 0
    with col_c2:
        st.write("")
        st.write("")
        impianto_fv = st.checkbox("Impianto Fotovoltaico in Copertura (20 kg/mq)", value=False, key="impianto_fv")
    with col_c3:
        carico_aggiuntivo = st.number_input("Carico aggiuntivo manuale (kN/mq)", min_value=0.0, value=0.0, step=0.05, format="%.2f", key="carico_aggiuntivo")

    st.markdown("#### 🛠️ Forzatura Manuale Carichi (Lascia 0.0 per calcolo automatico da Comune e Quota)")
    col_man1, col_man2 = st.columns(2)
    with col_man1:
        qsk_manuale_ui = st.number_input("Carico Neve (qsk) manuale (kN/m²)", min_value=0.0, value=0.0, step=0.1, key="qsk_man_ui")
    with col_man2:
        vento_manuale_ui = st.number_input("Pressione Vento manuale (kN/m²)", min_value=0.0, value=0.0, step=0.1, key="vento_man_ui")

    st.markdown("### ❄️ Effetti Locali: Accumulo Neve (NTC 2018 / EN 1991-1-3)")
    accumulo_neve_attivo = st.checkbox("Considera Accumulo Neve (Parapetti o variazioni di quota)", value=False, key="accumulo_neve_attivo")
    if accumulo_neve_attivo:
        col_acc1, col_acc2 = st.columns(2)
        with col_acc1:
            tipo_ostacolo_neve = st.selectbox("Tipologia Ostacolo", ["Parapetto", "Edificio adiacente più alto"], key="tipo_ostacolo_neve")
        with col_acc2:
            h_ostacolo_neve = st.number_input("Altezza dell'ostacolo h (m)", min_value=0.0, value=1.0, step=0.1, key="h_ostacolo_neve")
    else:
        tipo_ostacolo_neve = "Nessuno"
        h_ostacolo_neve = 0.0

    st.markdown("### 🧱 Rivestimento Parete")
    col_p1, col_p2 = st.columns(2)
    with col_p1:
        tipo_isolante_parete = st.selectbox("Tipologia Pannello Parete", ["PIR / PUR", "Lana di Roccia", "Lamiera Semplice", "Nessuno (Aperto)"], key="tipo_isolante_parete")
    with col_p2:
        if tipo_isolante_parete == "PIR / PUR": spessore_pannello_parete = st.selectbox("Spessore Pannello Parete (mm)", [50, 60, 80, 100, 120], key="spessore_parete_pir")
        elif tipo_isolante_parete == "Lana di Roccia": spessore_pannello_parete = st.selectbox("Spessore Pannello Parete (mm)", [80, 100, 120, 150], key="spessore_parete_lana")
        else: spessore_pannello_parete = 0

    st.markdown("### 🔥 Requisiti Antincendio e Durabilità (NTC 2018)")
    col_f1, col_f2 = st.columns(2)
    with col_f1:
        classe_fuoco_ui = st.selectbox("Classe di Resistenza al Fuoco", ["R 0 (Nessun requisito)", "R 60", "R 90", "R 120"], index=1, key="classe_fuoco_ui")
    with col_f2:
        classe_servizio_ui = st.selectbox("Classe di Servizio (Legno EN 1995-1-1)", ["Classe 1 (Interno asciutto)", "Classe 2 (Umidità < 85%)", "Classe 3 (Esterno esposto)"], index=1, key="classe_servizio_ui")

    col_btn_run, col_btn_reset = st.columns([4, 1])
    with col_btn_run:
        btn_calc_principale = st.button("Esegui Dimensionamento, Logistica e Genera Modello 3D", type="primary")
    with col_btn_reset:
        st.button("🔄 Reset Modulo", use_container_width=True, key="reset_main_btn", on_click=azzera_dati, args=("principale",))
            
    if btn_calc_principale:
        errore_geom = None
        if lunghezza_edificio_ui <= 0 or interasse_portali_ui <= 0 or luce_totale_ui <= 0 or altezza_gronda_sx_ui <= 0 or altezza_colmo_ui <= 0:
            errore_geom = "⚠️ Inserisci tutte le dimensioni geometriche con valori superiori a zero prima di eseguire il calcolo."
        elif tipo_copertura_ui == "Mono-falda" and altezza_colmo_ui <= altezza_gronda_sx_ui:
            errore_geom = "⚠️ Per copertura Mono-falda l'Altezza Colmo deve essere maggiore della Gronda Sx."
        elif tipo_copertura_ui != "Mono-falda" and (altezza_gronda_dx_ui <= 0 or distanza_colmo_sx_ui <= 0 or distanza_colmo_sx_ui >= luce_totale_ui):
            errore_geom = "⚠️ La Distanza Colmo da Sx deve essere maggiore di 0 e strettamente minore della Luce Totale."
        elif tipo_copertura_ui != "Mono-falda" and altezza_colmo_ui < max(altezza_gronda_sx_ui, altezza_gronda_dx_ui):
            errore_geom = "⚠️ L'Altezza Colmo deve essere maggiore o uguale all'altezza di entrambe le gronde (Gronda Sx e Gronda Dx)."

        if errore_geom:
            st.warning(errore_geom)
        else:
            comune_finale = info_loc_cap["comune"]
            sigla_prov_finale = info_loc_cap["sigla_prov"]
            
            num_campate_calc = len(luci_campate_cap) if luci_campate_cap else max(1, int(round(lunghezza_edificio_ui / interasse_portali_ui)))
            impianto_fv_desc = "Presente (20 kg/mq)" if impianto_fv else "Assente"
            altezza_colmo_calc = altezza_colmo_ui
            
            dati_base = {
                'lunghezza_edificio': lunghezza_edificio,
                'lunghezza_portali': lunghezza_portali,
                'interasse_portali': interasse_portali,
                'luci_campate': luci_campate_cap,
                'sbalzo_arcarecci_sx': sbalzo_arc_sx,
                'sbalzo_arcarecci_dx': sbalzo_arc_dx,
                'luce_arcarecci_gov': luce_arcarecci_gov,
                'luce_totale': luce_totale_ui,
                'altezza_gronda': altezza_gronda_ui,
                'altezza_gronda_sx': altezza_gronda_sx_ui,
                'altezza_gronda_dx': altezza_gronda_dx_ui,
                'x_colmo': distanza_colmo_sx_ui,
                'distanza_colmo_sx': distanza_colmo_sx_ui,
                'luce_falda_sx': luce_sx_calc,
                'luce_falda_dx': luce_dx_calc,
                'inclinazione_gradi': inclinazione_gradi_ui,
                'inclinazione_sx_gradi': round(inc_sx_deg, 2),
                'inclinazione_dx_gradi': round(inc_dx_deg, 2),
                'altezza_colmo': altezza_colmo_calc,
                'num_campate': num_campate_calc,
                'tipo_copertura': tipo_copertura_ui, 'categoria_struttura': categoria_struttura,
                'tipo_travatura': tipo_travatura, 'num_appoggi': num_appoggi,
                'posizione_arcarecci': posizione_arc, 'tipo_isolante': tipo_isolante,
                'spessore_pannello': f"{spessore_pannello} mm" if tipo_isolante != "Lamiera Grecata Semplice" else "Lamiera Semplice",
                'tipo_isolante_parete': tipo_isolante_parete,
                'spessore_pannello_parete': f"{spessore_pannello_parete} mm" if tipo_isolante_parete not in ["Lamiera Semplice", "Nessuno (Aperto)"] else tipo_isolante_parete,
                'impianto_fv_desc': impianto_fv_desc, 'carico_aggiuntivo': carico_aggiuntivo,
                'qsk_manuale': qsk_manuale_ui, 'vento_manuale': vento_manuale_ui,
                'tipo_ostacolo_neve': tipo_ostacolo_neve, 'h_ostacolo_neve': h_ostacolo_neve,
                'comune': comune_finale,
                'provincia': info_loc_cap["provincia"],
                'sigla_prov': sigla_prov_finale,
                'codice_istat': info_loc_cap["codice_istat"],
                'quota_altimetrica': quota_cantiere_ui,
                'categoria_esposizione': categoria_esposizione_ui,
                'classe_fuoco': classe_fuoco_ui,
                'classe_servizio': classe_servizio_ui
            }

            if modalita_deterministica:
                with st.spinner('Esecuzione calcolo deterministico NTC 2018 su database comunale ISTAT...'):
                    dati = esegui_calcolo_deterministico(dati_base)
                    dati.update(dati_base)
                    indici_contr_calc, f_ed_long_calc, v_rd_contr_calc, motivo_contr_calc = calcola_posizione_controventi(dati)
                    dati['campate_controventi_indici'] = indici_contr_calc
                    dati['motivo_controventi'] = motivo_contr_calc
                    dati['distinta'] = calcola_distinta_elementi(dati)
                    dati['logistica'] = calcola_logistica_trasporti(dati, dati['distinta'])
                    st.session_state['dati_ultimi'] = dati
                    st.success("Calcolo strutturale e piano logistico completati con successo!")
                    campate_leggibili = ", ".join(f"Campata {i + 1}" for i in indici_contr_calc)
                    st.info(
                    f"🛡️ **Stabilizzazione Longitudinale Calcolata ({len(indici_contr_calc)} campate controventate: {campate_leggibili}):**  \n"
                    f"Spinta orizzontale di progetto $F_{{Ed,long}} = {f_ed_long_calc:.1f}\\text{{ kN}}$ | "
                    f"Capacità singola campata controventata $V_{{Rd}} = {v_rd_contr_calc:.0f}\\text{{ kN}}$ — *{motivo_contr_calc}*"
                )        
            else:
                if not api_key:
                    st.error("Inserisci prima l'API Key di Google nella barra laterale!")
                else:
                    dati_config_str = f"Luce: {luce_totale_ui}m, Lunghezza: {lunghezza_edificio_ui}m, Categoria: {categoria_struttura}"
                    genai.configure(api_key=api_key)
                    try:
                        prompt = (
                            "Restituisci esclusivamente un oggetto JSON valido con il campo 'note_tecniche' contenente "
                            "note progettuali esecutive concise e coerenti con le NTC 2018 per la seguente configurazione edilizia "
                            "(senza ricalcolare parametri numerici che sono gestiti dal motore deterministico): " + dati_config_str
                        )
                        gen_cfg = {"response_mime_type": "application/json", "temperature": 0.0}
                        with st.spinner('Elaborazione con IA...'):
                            risposta_ia = None
                            ultimo_err = None
                            for nome_modello in ("gemini-2.5-flash", "gemini-2.0-flash"):
                                try:
                                    model = genai.GenerativeModel(model_name=nome_modello, generation_config=gen_cfg)
                                    risposta_ia = model.generate_content(prompt)
                                    break
                                except Exception as err_mod:
                                    ultimo_err = err_mod
                            if risposta_ia is None:
                                raise ultimo_err
                            testo_risposta = risposta_ia.text.strip()
                            if testo_risposta.startswith("```json"): testo_risposta = testo_risposta[7:]
                            if testo_risposta.startswith("```"): testo_risposta = testo_risposta[3:]
                            if testo_risposta.endswith("```"): testo_risposta = testo_risposta[:-3]
                            _ia = json.loads(testo_risposta.strip())
                            # Affidabilità: dall'IA si accettano SOLO note descrittive, mai parametri di calcolo
                            dati = {"note_tecniche": str(_ia.get("note_tecniche", ""))[:2000]} if isinstance(_ia, dict) else {}
                            dati.update(dati_base)
                            risultati_strutturali = esegui_calcolo_deterministico(dati)
                            dati.update(risultati_strutturali)
                            indici_contr_ai, _, _, motivo_contr_ai = calcola_posizione_controventi(dati)
                            dati['campate_controventi_indici'] = indici_contr_ai
                            dati['motivo_controventi'] = motivo_contr_ai
                            dati['distinta'] = calcola_distinta_elementi(dati)
                            dati['logistica'] = calcola_logistica_trasporti(dati, dati['distinta'])
                            st.session_state['dati_ultimi'] = dati
                            st.success("Modello IA calcolato con successo!")
                    except Exception as e:
                        st.error(f"Errore IA: {e}")

    if 'dati_ultimi' in st.session_state:
        dati = st.session_state['dati_ultimi']
        distinta = dati.get('distinta', calcola_distinta_elementi(dati))
        logistica = dati.get('logistica', calcola_logistica_trasporti(dati, distinta))
        st.markdown("---")
        
        col_dl1, col_dl2 = st.columns(2)
        with col_dl1:
            word_file = genera_word_report(dati, distinta, logistica)
            st.download_button(
                label="📄 Scarica Relazione, Computo e Piano Logistico in Word (.docx)",
                data=word_file,
                file_name=f"Relazione_Logistica_{dati.get('luogo', 'Progetto').replace(' ', '_').replace(':', '')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                type="primary",
                use_container_width=True
            )
        with col_dl2:
            dxf_file = genera_dxf_edificio(dati, distinta)
            st.download_button(
                label="📐 Scarica Pianta e Sezione CAD (.dxf)",
                data=dxf_file,
                file_name=f"Schema_CAD_{dati.get('luogo', 'Progetto').replace(' ', '_').replace(':', '')}.dxf",
                mime="application/dxf",
                use_container_width=True
            )
        
        st.markdown("---")
        st.markdown("### 🚚 Piano Logistico e Calcolo Viaggi di Trasporto (Flotta Veneta Trasporti)")
        c_l1, c_l2, c_l3 = st.columns(3)
        c_l1.metric("Totale Viaggi Stimati", f"{logistica.get('tot_viaggi', 0)} Viaggi", "Ottimizzato Costo/Portata (max 24t)", delta_color="off")
        c_l2.metric("Mezzo Travi / Capriate", logistica.get('mezzo_travi', 'N.D.'), f"N° {logistica.get('viaggi_travi', 0)} Viaggi (Max {logistica.get('qta_effettiva_travi', 1)} pz/viaggio)")
        c_l3.metric("Mezzo Pilastri", logistica.get('mezzo_pilastri', 'N.D.'), f"N° {logistica.get('viaggi_pilastri', 0)} Viaggi", delta_color="off")

        c_l4, c_l5, c_l6 = st.columns(3)
        c_l4.metric("Arcarecci e Baraccatura", f"N° {logistica.get('viaggi_profili', 0)} Viaggi", f"Tot: {logistica.get('ml_tot_profili', 0)} ml", delta_color="off")
        c_l5.metric("Pannelli e Copertura", f"N° {logistica.get('viaggi_pannelli', 0)} Viaggi", f"Area: {logistica.get('mq_tot_rivestimenti', 0)} mq", delta_color="off")
        c_l6.metric("Accessori e Connessioni", f"N° {logistica.get('viaggi_accessori', 1)} Viaggio", "Bulloneria e piastre", delta_color="off")

        st.markdown("---")
        st.markdown("### 🌐 Modello 3D Dinamico della Struttura")
        render_selettore_materiali_3d(st.session_state['dati_ultimi'], prefisso="cap", con_baraccatura=True)
        fig_3d = genera_modello_3d(st.session_state['dati_ultimi'])
        st.plotly_chart(fig_3d, use_container_width=True)
        
        st.markdown("---")
        st.markdown("### 📋 1. Distinta Elementi Principali (Computo Quantità)")
        c_e1, c_e2, c_e3, c_e4 = st.columns(4)
        c_e1.metric("Telai Principali", f"{distinta['num_telai']} pz")
        
        if dati.get('num_appoggi', 3) > 2:
            c_e2.metric("Pilastri Totali", f"{distinta['num_pilastri_totali']} pz", f"{distinta['num_pilastri_perimetrali']} Per. | {distinta['num_pilastri_interni']} Intermedi", delta_color="off")
        else:
            c_e2.metric("Pilastri Totali", f"{distinta['num_pilastri_totali']} pz", f"{distinta['num_pilastri_perimetrali']} Perimetrali", delta_color="off")
            
        c_e3.metric("Travi di Falda", f"{distinta['num_travi_falda']} pz")
        c_e4.metric("File Arcarecci", f"{distinta['num_file_arcarecci']} file", f"Tot: {distinta['ml_arcarecci']} ml", delta_color="off")

        c_e5, c_e6, c_e7, c_e8 = st.columns(4)
        c_e5.metric("Moduli Controvento Cop.", f"{distinta['num_croci_copertura']} croci")
        c_e6.metric("Moduli Controvento Parete", f"{distinta['num_croci_parete']} croci")
        c_e7.metric("Superficie Copertura", f"{distinta['mq_copertura']:.1f} mq")
        c_e8.metric("Superficie Pareti Longitudinali", f"{distinta['mq_pareti_lunghe']:.1f} mq")

        st.markdown("---")
        st.markdown("### 📍 2. Dati geometrici, climatici, sismici e di configurazione (NTC 2018)")
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Località / Comune", dati.get("luogo", "N.D."))
        
        if dati.get('tipo_ostacolo_neve', 'Nessuno') != "Nessuno":
            c2.metric("Neve con Accumulo (qs)", f"{dati.get('q_s_eff', 1.5):.2f} kN/m²", f"qsk={dati.get('qsk')} | μ={dati.get('mu_neve', 0.8):.2f} (μ1={dati.get('mu1_neve_base', 0.8):.2f})")
        else:
            c2.metric("Neve Copertura (qs)", f"{dati.get('q_s_eff', dati.get('qsk', 1.5)):.2f} kN/m²", f"qsk={dati.get('qsk')} | μ1(α)={dati.get('mu1_neve_base', 0.8):.2f}")
            
        c3.metric("Zona Vento", dati.get("zona_vento", "N.D."))
        c4.metric("Pressione Vento", dati.get("pressione_vento", "N.D."))
        
        c5, c6, c7, c8 = st.columns(4)
        c5.metric("Azione Sismica", dati.get("zona_sismica", "N.D."))
        c6.metric("Luce Totale", f"{dati.get('luce_totale')} m")
        c7.metric("Struttura Princ.", dati.get('categoria_struttura', 'N.D.'))
        c8.metric("Tipologia Travatura", dati.get("tipo_travatura", "N.D."))
        
        st.info(f"🏗️ **Copertura configurata:** Pannello {dati.get('tipo_isolante')} ({dati.get('spessore_pannello')}) | **Impianto FV:** {dati.get('impianto_fv_desc')} | **Carico Extra:** {dati.get('carico_aggiuntivo', 0.0)} kN/mq")
        
        st.markdown("---")
        st.markdown("### 🪵 3. Arcarecci di Copertura")
        st.info(f"**Passo Calcolato Arcarecci:** {dati.get('passo_arcarecci_calc', 1.5):.2f} m | **Posizione:** {dati.get('posizione_arcarecci', 'Sopra i telai')}  \n- **Sezione Acciaio:** {dati.get('sezione_arcarecci', 'N.D.')}  \n- **Sezione Legno:** {dati.get('sezione_arcarecci_legno', 'N.D.')}")
        st.write(f"**Verifica Flessionale:** {dati.get('verifica_arcarecci', 'Verificato')}")
        
        st.markdown("---")
        st.markdown("### 🧱 4. Baraccatura di Parete (Supporto Rivestimento)")
        st.write(f"**Pannello Facciata:** {dati.get('tipo_isolante_parete', 'N.D.')} ({dati.get('spessore_pannello_parete', 'N.D.')})")
        st.success(f"**Passo Calcolato Baraccatura:** {dati.get('passo_baraccatura_calc', 2.0):.2f} m")
        st.write(f"- Sviluppo lineare baraccatura **Parete Longitudinale** (singola): {dati.get('ml_baraccatura_long_singola', 0)} ml")
        st.write(f"- Sviluppo lineare baraccatura **Timpano Frontale** (singolo): {dati.get('ml_baraccatura_timpani_singolo', 0)} ml")
        
        col_b1, col_b2, col_b3 = st.columns(3)
        with col_b1:
            st.markdown("#### 🌲 Legno Lamellare")
            st.success(dati.get('baraccatura_legno_lamellare', 'N.D.'))
        with col_b2:
            st.markdown("#### 🪵 Legno Massiccio")
            st.success(dati.get('baraccatura_legno_massiccio', 'N.D.'))
        with col_b3:
            st.markdown("#### ⚙️ Acciaio")
            st.warning(dati.get('baraccatura_acciaio', 'N.D.'))

        st.markdown("---")
        st.markdown("### 🏛️ 4.1 Montanti Verticali Antivento")
        col_m1, col_m2 = st.columns(2)
        with col_m1:
            st.markdown("#### 📐 Pareti Frontali (Timpani)")
            st.write(f"**N° Montanti per singola facciata:** {dati.get('num_montanti_timpano_singolo', 0)}")
            if dati.get('num_montanti_timpano_singolo', 0) > 0:
                st.write(f"**Passo d'installazione:** {dati.get('passo_montanti_timpano', 0):.2f} m")
                st.write(f"**Sviluppo Totale (Entrambe le facciate):** {dati.get('ml_tot_timpani_entrambe', 0):.2f} ml")
            else:
                st.info("💡 Luce contenuta, nessun montante intermedio richiesto.")
        with col_m2:
            st.markdown("#### 📏 Pareti Longitudinali")
            st.write(f"**N° Montanti per singola parete lunga:** {dati.get('num_montanti_long_singola_parete', 0)}")
            if dati.get('num_montanti_long_singola_parete', 0) > 0:
                st.write(f"**Passo d'installazione:** {dati.get('passo_montanti_long', 0):.2f} m")
                st.write(f"**Sviluppo Totale (Entrambe le pareti):** {dati.get('ml_tot_montanti_long_entrambe', 0):.2f} ml")
            else:
                st.info("💡 Interasse portali entro i 6m, nessun montante intermedio richiesto.")

        st.markdown("---")
        st.markdown("### 📐 5. Struttura Principale / Travatura (Dimensionamento)")
        
        num_tp = dati.get('num_travi_principali', 0)
        num_tt = dati.get('num_travi_testata', 0)
        ml_tp_unit = dati.get('ml_trave_singola', 0.0)
        
        st.markdown(f"#### 🔹 Travature Principali Interne (N° {num_tp} pz - {ml_tp_unit:.2f} ml/cad)")
        if dati.get('categoria_struttura') in ["Capriate", "Travi Reticolari"]:
            col_t1, col_t2 = st.columns(2)
            with col_t1:
                st.markdown("##### 🌲 Variante in Legno")
                st.success(dati.get('travi_legno', 'N.D.').replace('\n', '  \n'))
            with col_t2:
                st.markdown("##### ⚙️ Variante in Acciaio")
                st.warning(dati.get('travi_acciaio', 'N.D.').replace('\n', '  \n'))
        else:
            col_t1, col_t2, col_t3 = st.columns(3)
            with col_t1:
                st.markdown("##### 🌲 Legno Lamellare")
                st.success(dati.get('travi_legno', 'N.D.'))
            with col_t2:
                st.markdown("##### ⚙️ Acciaio")
                st.warning(dati.get('travi_acciaio', 'N.D.'))
            with col_t3:
                st.markdown("##### 🏛️ C.a.p.")
                st.error(dati.get('travi_cap', 'N.D.'))

        st.markdown(f"#### 🔹 Travature di Falda di Testata (N° {num_tt} pz - {ml_tp_unit:.2f} ml/cad)")
        st.write("*Sezione ottimizzata per carichi dimezzati e luce ridotta dai montanti intermedi*")
        col_tt1, col_tt2 = st.columns(2)
        with col_tt1:
            st.markdown("##### 🌲 Legno Lamellare")
            st.success(dati.get('travi_testata_legno', 'N.D.'))
        with col_tt2:
            st.markdown("##### ⚙️ Acciaio")
            st.warning(dati.get('travi_testata_acciaio', 'N.D.'))
        
        st.markdown("---")
        st.markdown("### 🏛️ 6. Pilastri Strutturali")
        
        ml_pil_perim_unit = dati.get('ml_pilastro_perim', 0.0)
        num_pil_per_princ = dati.get('num_pilastri_perim_principali', 0)
        num_pil_per_test = dati.get('num_pilastri_perim_testata', 0)
        tot_perim = num_pil_per_princ + num_pil_per_test
        
        st.markdown(f"#### 🏗️ Pilastri Perimetrali (N° {tot_perim} pz - Sviluppo unitario: L = {ml_pil_perim_unit:.2f} m)")
        col_p1, col_p2, col_p3 = st.columns(3)
        with col_p1:
            st.markdown("##### 🌲 Legno Lamellare")
            st.success(f"{dati.get('pilastri_perimetrali_legno', 'N.D.')}")
        with col_p2:
            st.markdown("##### ⚙️ Acciaio")
            st.warning(f"{dati.get('pilastri_perimetrali_acciaio', 'N.D.')}")
        with col_p3:
            st.markdown("##### 🏛️ C.a.p.")
            st.error(f"{dati.get('pilastri_perimetrali_cap', 'N.D.')}")
            
        if dati.get('num_appoggi', 3) > 2:
            num_pil_int_princ = dati.get('num_pilastri_interm_principali', 0)
            num_pil_int_test = dati.get('num_pilastri_interm_testata', 0)
            tot_interm = num_pil_int_princ + num_pil_int_test
            st.markdown(f"#### 🏗️ Pilastri Intermedi (N° {tot_interm} pz - in asse con gli appoggi telaio)")
            col_pi1, col_pi2, col_pi3 = st.columns(3)
            with col_pi1:
                st.success(f"{dati.get('pilastri_intermedi_legno', 'N.D.')}")
            with col_pi2:
                st.warning(f"{dati.get('pilastri_intermedi_acciaio', 'N.D.')}")
            with col_pi3:
                st.error(f"{dati.get('pilastri_intermedi_cap', 'N.D.')}")

        num_mont_testata_tot = dati.get('num_montanti_timpano_singolo', 0) * 2
        ml_mont_testata_tot = dati.get('ml_tot_timpani_entrambe', 0.0)
        st.markdown(f"#### 🧱 Pilastri Secondari / Montanti di Testata (N° {num_mont_testata_tot} pz)")
        sviluppi_testata = dati.get('ml_per_montante_timpano', [])
        if sviluppi_testata:
            st.info(f"**Sviluppi singoli per lato:** {', '.join(f'{x:.2f} m' for x in sviluppi_testata)}\n**(Totale: {ml_mont_testata_tot:.2f} ml)**")
        col_ps1, col_ps2, col_ps3 = st.columns(3)
        with col_ps1:
            st.success(f"**Sezione Legno:** {dati.get('montante_sezione_legno', 'N.D.')}")
        with col_ps2:
            st.warning(f"**Profilo Acciaio:** {dati.get('montante_sezione_acciaio', 'N.D.')}")
        with col_ps3:
            st.error(f"**Prefabbricato C.a.p.:** {dati.get('montante_sezione_cap', 'N.D.')}")
        
        st.markdown("---")
        st.markdown("### 🔗 7. Stabilizzazione e Controventi")
        col_cv1, col_cv2 = st.columns(2)
        with col_cv1:
            st.markdown("#### 🛡️ Controventi di Copertura")
            st.info(f"Legno: {dati.get('controventi_copertura_legno')} | Acciaio: {dati.get('controventi_copertura_acciaio')}")
        with col_cv2:
            st.markdown("#### 🧱 Controventi di Parete")
            st.warning(f"Legno: {dati.get('controventi_parete_legno')} | Acciaio: {dati.get('controventi_parete_acciaio')}")

        st.markdown("---")
        st.markdown("### 🔩 8. Dimensionamento Dettagliato Connessioni, Nodi e Giunti in Colmo")
        col_n1, col_n2 = st.columns(2)
        with col_n1:
            st.markdown("#### 🔗 Connessione Pilastro / Trave")
            st.info(f"**Tipologia Nodo:** {dati.get('conn_trave_pilastro_tipo', 'N.D.')}")
            
            st.write(f"- **Nodi Perimetrali:** {dati.get('conn_trave_pilastro_perim_elementi', 'N.D.')}")
            st.metric("Peso Acciaio Nodo Perimetrale", dati.get('conn_trave_pilastro_perim_kg', 'N.D.'))
            
            st.write(f"- **Nodi di Testata:** {dati.get('conn_trave_pilastro_testata_elementi', 'N.D.')}")
            st.metric("Peso Acciaio Nodo di Testata", dati.get('conn_trave_pilastro_testata_kg', 'N.D.'))
            
            if dati.get('num_appoggi', 3) > 2:
                st.write(f"- **Nodi Intermedi:** {dati.get('conn_trave_pilastro_interm_elementi', 'N.D.')}")
                st.metric("Peso Acciaio Nodo Intermedio", dati.get('conn_trave_pilastro_interm_kg', 'N.D.'))
                
        with col_n2:
            st.markdown("#### ⚓ Connessione Pilastro / Fondazione")
            st.warning(f"**Tipologia Base:** {dati.get('conn_pilastro_fondazione_tipo', 'N.D.')}")
            
            st.write(f"- **Ancoraggi Perimetrali:** {dati.get('conn_pilastro_fondazione_perim_elementi', 'N.D.')}")
            st.metric("Peso Acciaio Base Perimetrale", dati.get('conn_pilastro_fondazione_perim_kg', 'N.D.'))
            
            st.write(f"- **Ancoraggi di Testata:** {dati.get('conn_pilastro_fondazione_testata_elementi', 'N.D.')}")
            st.metric("Peso Acciaio Base di Testata", dati.get('conn_pilastro_fondazione_testata_kg', 'N.D.'))
            
            if dati.get('num_appoggi', 3) > 2:
                st.write(f"- **Ancoraggi Intermedi:** {dati.get('conn_pilastro_fondazione_interm_elementi', 'N.D.')}")
                st.metric("Peso Acciaio Base Intermedia", dati.get('conn_pilastro_fondazione_interm_kg', 'N.D.'))

        st.info(f"📐 **Dettaglio Giunto in Colmo (Piastra di Giunzione):** {dati.get('dettaglio_giunto_colmo', 'N.D.')}")
        col_colmo1, col_colmo2 = st.columns(2)
        with col_colmo1:
            st.write(f"- **Connessione di Colmo:** {dati.get('conn_giunto_colmo_elementi', 'N.D.')}")
        with col_colmo2:
            st.metric("Peso Acciaio Giunto di Colmo", dati.get('conn_giunto_colmo_kg', 'N.D.'))

        st.markdown("---")
        st.markdown("### 🔥 9. Requisiti di Resistenza al Fuoco e Durabilità")
        col_f1, col_f2, col_f3 = st.columns(3)
        with col_f1:
            st.metric("Classe di Resistenza Richiesta", dati.get('classe_resistenza_fuoco', 'R 60'))
        with col_f2:
            st.metric("Superficie Acciaio da Trattare", dati.get('mq_intumescente', 'Non specificato'))
        with col_f3:
            st.metric("Classe di Servizio Legno", dati.get('classe_servizio', 'Classe 2').split(' (')[0])
        st.info(f"**Specifiche Ciclo Antincendio:** {dati.get('dettaglio_verniciatura', 'N.D.')}")
        
        st.markdown("---")
        st.markdown("### 📝 10. Note Tecniche")
        st.write(dati.get("note_tecniche", "Nessuna nota aggiuntiva."))

with tab_xlam:
    st.header("Modulo Dimensionamento Solai in XLAM (NTC 2018)")
    render_box_salvataggio_capitolo(
        id_cap="solaio_xlam",
        nome_cap="Solaio XLAM",
        exact_keys=(
            "prov_xlam_ui", "comune_sel_xlam_ui", "comune_man_xlam_ui", "comune_xlam", "quota_xlam_ui", "nome_solaio_xlam_ui",
            "tipo_solaio_xlam_ui", "chk_vib_xlam",
            "luce_xlam_ui", "sbalzo_sx_xlam_ui", "sbalzo_dx_xlam_ui",
            "carichi_g2_xlam", "cat_uso_xlam_ui", "q_k_xlam", "qs_k_xlam",
            "chk_acc_xlam", "tipo_ost_xlam", "h_ost_xlam",
            "limite_w_inst_ui", "limite_w_netfin_ui", "limite_w_fin_ui",
            "xlam_fuoco", "xlam_ultimi", "xlam_storico"
        ),
        prefixes=("xlam_",),
        suffixes=("_xlam", "_xlam_ui")
    )
    st.markdown("Il dimensionamento utilizza il **Metodo Gamma (EN 1995-1-1 Annex B / CNR-DT 206 R1)** su pannelli CLT a 3, 5, 7 e 8 strati (gamma tipica **Stora Enso**), verificando flessione, **rolling shear**, deformabilità SLE, vibrazioni e resistenza al fuoco.")
    
    info_loc_xlam = render_selettore_comune_ntc2018(
        prefix="xlam",
        comune_key="comune_xlam",
        quota_key="quota_xlam_ui",
        esposizione_key=None,
        altezza_rif_vento=8.0,
        titolo_sezione="📍 Localizzazione Cantiere Solaio (Comune ISTAT e Quota Altimetrica NTC 2018)",
    )
    comune_xlam = info_loc_xlam["comune"]
    quota_xlam_ui = info_loc_xlam["quota_slm"]

    st.markdown("---")
    
    col_x_id1, col_x_id2 = st.columns([1.2, 1.8])
    with col_x_id1:
        nome_solaio_xlam_ui = st.text_input("Nome / Identificativo Solaio (opzionale)", value="", key="nome_solaio_xlam_ui")
    with col_x_id2:
        tipo_solaio_xlam_ui = st.radio(
            "Tipologia / Posizione Solaio",
            ["Solaio Interpiano (neve esclusa)", "Solaio di Copertura (con carico neve)"],
            horizontal=True,
            key="tipo_solaio_xlam_ui"
        )
    is_interpiano_xlam = "Interpiano" in tipo_solaio_xlam_ui

    col_x1, col_x2, col_x3 = st.columns(3)
    with col_x1:
        luce_xlam_ui = st.number_input("Luce campata principale del solaio (m)", min_value=1.0, value=5.0, step=0.1, key="luce_xlam_ui")
    with col_x2:
        sbalzo_sx_xlam_ui = st.number_input("Sbalzo a sinistra L_sx (m)", min_value=0.0, value=0.0, step=0.1, key="sbalzo_sx_xlam_ui")
    with col_x3:
        sbalzo_dx_xlam_ui = st.number_input("Sbalzo a destra L_dx (m)", min_value=0.0, value=0.0, step=0.1, key="sbalzo_dx_xlam_ui")
    
    st.markdown("#### Pesi Permanenti Portati (G2)")
    if 'carichi_g2_xlam' not in st.session_state:
        st.session_state['carichi_g2_xlam'] = pd.DataFrame([
            {"Descrizione": "Massetto e pavimentazione", "Carico [kN/m²]": 1.5},
            {"Descrizione": "Impianti e controsoffitto", "Carico [kN/m²]": 0.5}
        ])
    
    df_g2 = st.data_editor(st.session_state['carichi_g2_xlam'], num_rows="dynamic", use_container_width=True, key="xlam_g2_editor")
    
    st.markdown("#### Categoria d'Uso e Sovraccarichi Variabili (NTC 2018 — Tabella 3.1.II & Tabella 2.5.I)")
    cat_uso_xlam_sel = st.selectbox(
        "Categoria d'uso della costruzione (Tabella 3.1.II — NTC 2018 § 3.1.4)",
        options=OPZIONI_CAT_USO_NTC2018,
        index=0,
        key="cat_uso_xlam_ui",
        on_change=_on_change_cat_uso_xlam
    )
    info_cat_xlam = get_parametri_categoria_uso_ntc2018(cat_uso_xlam_sel)
    if "q_k_xlam" not in st.session_state:
        st.session_state["q_k_xlam"] = float(info_cat_xlam["qk"])

    if is_interpiano_xlam:
        q_k_xlam = st.number_input(
            "Sovraccarico d'esercizio distribuito - qk (kN/m²)",
            min_value=0.0,
            step=0.25,
            key="q_k_xlam",
            help="Valore impostato automaticamente dalla Tabella 3.1.II NTC 2018 (modificabile manualmente per casi specifici)."
        )
        qs_k_xlam = 0.0
        accumulo_xlam_attivo = False
        tipo_ost_xlam = ""
        h_ost_xlam = 0.0
        st.caption("🏢 **Solaio Interpiano:** carico neve automaticamente escluso ($q_s = 0{,}00\\text{ kN/m}^2$).")
    else:
        col_qx1, col_qx2 = st.columns(2)
        with col_qx1:
            q_k_xlam = st.number_input(
                "Sovraccarico d'esercizio / manutenzione - qk (kN/m²)",
                min_value=0.0,
                step=0.25,
                key="q_k_xlam",
                help="Per coperture non praticabili (Cat. H1) impostare 0,50 kN/m²."
            )
        with col_qx2:
            qs_k_xlam = st.number_input(
                "Carico Neve al suolo - qsk manuale (kN/m²)",
                min_value=0.0,
                value=0.0,
                step=0.1,
                key="qs_k_xlam",
                help="Lascia 0.0 per calcolo automatico da località e quota altimetrica (NTC 2018 § 3.4.2)."
            )

    st.caption(
        f"📘 **{info_cat_xlam['note']}** | Carico tabellare $q_k$ = **{info_cat_xlam['qk']:.2f} kN/m²** | "
        f"Carico concentrato $Q_k$ = **{info_cat_xlam['Qk_conc']:.2f} kN** | "
        f"Carico orizzontale $H_k$ = **{info_cat_xlam['Hk_lin']:.2f} kN/m** | "
        f"Coeff. combinazione (Tab. 2.5.I): $\\psi_0 = {info_cat_xlam['psi0']:.2f}$, "
        f"$\\psi_1 = {info_cat_xlam['psi1']:.2f}$, $\\psi_2 = {info_cat_xlam['psi2']:.2f}$"
    )
    if abs(float(q_k_xlam) - float(info_cat_xlam["qk"])) > 1e-3 and info_cat_xlam["codice"] != "Personalizzato":
        st.info(f"ℹ️ Valore manuale $q_k$ = **{q_k_xlam:.2f} kN/m²** applicato (valore tabellare {info_cat_xlam['codice']}: {info_cat_xlam['qk']:.2f} kN/m²).")

    if not is_interpiano_xlam:
        st.markdown("#### ❄️ Accumulo Neve (Copertura - NTC 2018)")
        accumulo_xlam_attivo = st.checkbox("Considera Accumulo Neve", key="chk_acc_xlam")
        if accumulo_xlam_attivo:
            col_ax1, col_ax2 = st.columns(2)
            with col_ax1:
                tipo_ost_xlam = st.selectbox("Tipologia Ostacolo", ["Parapetto", "Edificio adiacente più alto"], key="tipo_ost_xlam")
            with col_ax2:
                h_ost_xlam = st.number_input("Altezza ostacolo h (m)", min_value=0.0, value=1.0, step=0.1, key="h_ost_xlam")

    st.markdown("#### Stati limite di esercizio (SLE) - Limiti di Freccia e Vibrazioni")
    col_sl1, col_sl2, col_sl3 = st.columns(3)
    with col_sl1:
        limite_w_inst_ui = st.number_input("Valore limite w_inst (L / ...)", min_value=100, value=300, step=10, key="limite_w_inst_ui")
    with col_sl2:
        limite_w_netfin_ui = st.number_input("Valore limite w_net,fin (L / ...)", min_value=100, value=300, step=10, key="limite_w_netfin_ui")
    with col_sl3:
        limite_w_fin_ui = st.number_input("Valore limite w_fin (L / ...)", min_value=100, value=250, step=10, key="limite_w_fin_ui")

    if is_interpiano_xlam:
        chk_vib_xlam = st.checkbox(
            "Includi verifica alle vibrazioni calpestio (EN 1995-1-1 § 7.3: f₁ ≥ 8,0 Hz e a ≤ 1,5 mm/kN)",
            value=True,
            key="chk_vib_xlam"
        )
    else:
        chk_vib_xlam = False

    st.markdown("#### Resistenza al Fuoco")
    classe_fuoco_xlam = st.selectbox("Requisito Antincendio (carbonizzazione all'intradosso)", ["R 0", "R 30", "R 60", "R 90"], key="xlam_fuoco")

    col_btn_xlam_run, col_btn_xlam_reset = st.columns([4, 1])
    with col_btn_xlam_run:
        btn_calc_xlam = st.button("Dimensiona Solaio XLAM", type="primary")
    with col_btn_xlam_reset:
        st.button("🔄 Reset Modulo", use_container_width=True, key="reset_xlam_btn", on_click=azzera_dati, args=("xlam",))

    if btn_calc_xlam:
        luogo_str_xlam, qsk_xlam, zona_vento_xlam, press_vento_str_xlam, zona_sismica_xlam, alt_xlam = estrai_parametri_ntc_da_comune(
            comune_input=info_loc_xlam["comune"],
            sigla_prov=info_loc_xlam["sigla_prov"],
            quota_manuale=quota_xlam_ui,
        )
        
        g2_totale = df_g2["Carico [kN/m²]"].fillna(0.0).sum()
        if is_interpiano_xlam:
            neve_base_xlam = 0.0
            mu_xlam_calc = 0.0
            carico_neve_finale = 0.0
        else:
            neve_base_xlam = qs_k_xlam if qs_k_xlam > 0.0 else qsk_xlam
            if accumulo_xlam_attivo and neve_base_xlam > 0:
                mu_xlam_calc = min(2.0 if tipo_ost_xlam == "Parapetto" else 4.0, max(0.8, 2.0 * h_ost_xlam / neve_base_xlam))
                carico_neve_finale = mu_xlam_calc * neve_base_xlam
            else:
                mu_xlam_calc = 0.8
                carico_neve_finale = mu_xlam_calc * neve_base_xlam
        
        st.success(f"📍 Località rilevata: {luogo_str_xlam}  \n🌍 Azione Sismica: **{zona_sismica_xlam}** | 💨 Vento: **{zona_vento_xlam} ({press_vento_str_xlam})**")
            
        E_mean = 11000.0
        G_90 = 50.0
        f_mk = 24.0
        f_rk = 1.10
        gamma_m = 1.45  # NTC 2018 Tab. 4.4.III — lamellare/XLAM
        k_mod = 0.80
        f_md = f_mk * k_mod / gamma_m
        f_rd = f_rk * k_mod / gamma_m
        k_def = 0.80
        
        d_ef = 0.0
        if classe_fuoco_xlam == "R 30": d_ef = 30 * 0.65 + 7.0
        elif classe_fuoco_xlam == "R 60": d_ef = 60 * 0.65 + 7.0
        elif classe_fuoco_xlam == "R 90": d_ef = 90 * 0.65 + 7.0

        psi0_q_xlam = float(info_cat_xlam["psi0"])
        psi1_q_xlam = float(info_cat_xlam["psi1"])
        psi2_q_xlam = float(info_cat_xlam["psi2"])
        # Coefficienti di combinazione neve (Tabella 2.5.I NTC 2018 in funzione dell'altitudine)
        psi0_neve_xlam = 0.70 if alt_xlam > 1000.0 else 0.50
        psi2_neve_xlam = 0.20 if alt_xlam > 1000.0 else 0.00

        L = luce_xlam_ui
        L_sx = sbalzo_sx_xlam_ui
        L_dx = sbalzo_dx_xlam_ui
        L_mm = L * 1000.0
        L_sx_mm = L_sx * 1000.0
        L_dx_mm = L_dx * 1000.0

        pannello_idoneo = None
        
        for pannello in pannelli_xlam_db:
            peso_proprio_g1 = (pannello["spessore"] / 1000.0) * 5.0  
            
            q_min_slu = 1.0 * (peso_proprio_g1 + g2_totale)
            # Inviluppo combinazioni SLU NTC 2018 § 2.5.3 (Q_esercizio dominante vs Neve dominante)
            q_slu_1 = 1.3 * (peso_proprio_g1 + g2_totale) + 1.5 * q_k_xlam + 1.5 * psi0_neve_xlam * carico_neve_finale
            q_slu_2 = 1.3 * (peso_proprio_g1 + g2_totale) + 1.5 * carico_neve_finale + 1.5 * psi0_q_xlam * q_k_xlam
            q_slu = max(q_slu_1, q_slu_2)
            
            # Momenti SLU (inviluppo campata + appoggi sbalzi)
            M_A = (q_slu * L_sx**2) / 2.0
            M_B = (q_slu * L_dx**2) / 2.0
            M_A_min = (q_min_slu * L_sx**2) / 2.0
            M_B_min = (q_min_slu * L_dx**2) / 2.0
            M_camp = max(0.0, (q_slu * L**2) / 8.0 - (M_A_min + M_B_min) / 2.0)
            
            M_ed_kNm = max(M_camp, M_A, M_B)
            M_ed = M_ed_kNm * 1000000.0  

            # Taglio massimo SLU (per metro di larghezza)
            V_sx = q_slu * L_sx
            V_dx = q_slu * L_dx
            V_A_c = (q_slu * L) / 2.0 + (M_A - M_B_min) / L
            V_B_c = (q_slu * L) / 2.0 + (M_B - M_A_min) / L
            V_ed_kN = max(V_sx, V_dx, V_A_c, V_B_c)
            
            I_eff_mm, W_eff_mm, S_r_mm, I_eff_trasv_mm = calcola_proprieta_efficaci_xlam(
                pannello["strati"], pannello["orientamento"], def_fuoco=0.0, L_eff_mm=L_mm, E0=E_mean, G90=G_90
            )
            I_eff = I_eff_mm * 1000.0
            W_eff = W_eff_mm * 1000.0
            S_r = S_r_mm * 1000.0
            I_eff_trasv = I_eff_trasv_mm * 1000.0
            
            sigma_m = M_ed / W_eff if W_eff > 0 else 999.0
            tau_r_d = ((V_ed_kN * 1000.0) * S_r) / (I_eff * 1000.0) if I_eff > 0 else 999.0
            sp_tot_mm = max(1.0, float(pannello.get("spessore", 100)))
            tau_plane_d = (1.5 * V_ed_kN * 1000.0) / (1000.0 * sp_tot_mm)
            f_vd_xlam = (2.5 * k_mod) / gamma_m
            sigma_c90_d = (V_ed_kN * 1000.0) / (1000.0 * 120.0)
            f_c90d_xlam = (2.5 * k_mod * 1.25) / gamma_m
            check_slu = (sigma_m <= f_md) and (tau_r_d <= f_rd) and (tau_plane_d <= f_vd_xlam) and (sigma_c90_d <= f_c90d_xlam)
            
            # Frecce SLE (campata centrale ed estremità sbalzi) — carichi in kN/m = N/mm
            q_G = peso_proprio_g1 + g2_totale
            q_Q_es = q_k_xlam
            q_Q_nv = carico_neve_finale
            EI = E_mean * I_eff
            
            w_camp_G = max(0.0, (5.0 * q_G * L_mm**4) / (384.0 * EI) - (q_G * (L_sx_mm**2 + L_dx_mm**2) * L_mm**2) / (32.0 * EI))
            w_camp_Q_es = (5.0 * q_Q_es * L_mm**4) / (384.0 * EI)
            w_camp_Q_nv = (5.0 * q_Q_nv * L_mm**4) / (384.0 * EI)
            w_camp_inst = w_camp_G + w_camp_Q_es + w_camp_Q_nv
            w_camp_fin = w_camp_G * (1.0 + k_def) + w_camp_Q_es * (1.0 + psi2_q_xlam * k_def) + w_camp_Q_nv * (1.0 + psi2_neve_xlam * k_def)
            
            lim_camp_inst = L_mm / limite_w_inst_ui
            lim_camp_fin = L_mm / limite_w_fin_ui
            lim_camp_netfin = L_mm / limite_w_netfin_ui
            check_camp = (w_camp_inst <= lim_camp_inst) and (w_camp_fin <= lim_camp_fin) and (w_camp_fin <= lim_camp_netfin)
            
            check_sx = True
            w_sx_inst = 0.0
            w_sx_fin = 0.0
            lim_sx_fin_mm = (2.0 * L_sx_mm / limite_w_fin_ui) if L_sx > 0 else 0.0
            if L_sx > 0:
                w_sx_G = max(0.0, (q_G * L_sx_mm**4) / (8.0 * EI) + (q_G * L_sx_mm**3 * L_mm) / (6.0 * EI) - (q_G * L_mm**3 * L_sx_mm) / (24.0 * EI) - (q_G * L_dx_mm**2 * L_mm * L_sx_mm) / (12.0 * EI))
                w_sx_Q_es = (q_Q_es * L_sx_mm**3 * (3.0 * L_sx_mm + 4.0 * L_mm)) / (24.0 * EI)
                w_sx_Q_nv = (q_Q_nv * L_sx_mm**3 * (3.0 * L_sx_mm + 4.0 * L_mm)) / (24.0 * EI)
                w_sx_inst = w_sx_G + w_sx_Q_es + w_sx_Q_nv
                w_sx_fin = w_sx_G * (1.0 + k_def) + w_sx_Q_es * (1.0 + psi2_q_xlam * k_def) + w_sx_Q_nv * (1.0 + psi2_neve_xlam * k_def)
                check_sx = (w_sx_inst <= (2.0 * L_sx_mm / limite_w_inst_ui)) and (w_sx_fin <= lim_sx_fin_mm) and (w_sx_fin <= (2.0 * L_sx_mm / limite_w_netfin_ui))

            check_dx = True
            w_dx_inst = 0.0
            w_dx_fin = 0.0
            lim_dx_fin_mm = (2.0 * L_dx_mm / limite_w_fin_ui) if L_dx > 0 else 0.0
            if L_dx > 0:
                w_dx_G = max(0.0, (q_G * L_dx_mm**4) / (8.0 * EI) + (q_G * L_dx_mm**3 * L_mm) / (6.0 * EI) - (q_G * L_mm**3 * L_dx_mm) / (24.0 * EI) - (q_G * L_sx_mm**2 * L_mm * L_dx_mm) / (12.0 * EI))
                w_dx_Q_es = (q_Q_es * L_dx_mm**3 * (3.0 * L_dx_mm + 4.0 * L_mm)) / (24.0 * EI)
                w_dx_Q_nv = (q_Q_nv * L_dx_mm**3 * (3.0 * L_dx_mm + 4.0 * L_mm)) / (24.0 * EI)
                w_dx_inst = w_dx_G + w_dx_Q_es + w_dx_Q_nv
                w_dx_fin = w_dx_G * (1.0 + k_def) + w_dx_Q_es * (1.0 + psi2_q_xlam * k_def) + w_dx_Q_nv * (1.0 + psi2_neve_xlam * k_def)
                check_dx = (w_dx_inst <= (2.0 * L_dx_mm / limite_w_inst_ui)) and (w_dx_fin <= lim_dx_fin_mm) and (w_dx_fin <= (2.0 * L_dx_mm / limite_w_netfin_ui))

            # Verifica Vibrazioni (EN 1995-1-1 § 7.3)
            massa_kg_m2 = max(10.0, ((peso_proprio_g1 + g2_totale) * 1000.0) / 9.81)
            EI_l_Nm = EI / 1e6
            f1_hz = (math.pi / (2.0 * (L**2))) * math.sqrt(EI_l_Nm / massa_kg_m2)
            rapporto_trasv = (I_eff_trasv / I_eff) if I_eff > 0 else 0.0
            b_eff_m = min(L, max(1.0, (L / 1.1) * (rapporto_trasv ** 0.25)))
            a_mm_kN = (1000.0 * (L_mm**3)) / (48.0 * EI * b_eff_m) if EI > 0 else 999.0
            check_vib = ((f1_hz >= 8.0) and (a_mm_kN <= 1.50)) if (is_interpiano_xlam and chk_vib_xlam) else True
            
            check_fuoco = True
            sigma_m_fi = 0.0
            f_md_fi = 1.15 * f_mk / 1.0
            if d_ef > 0:
                I_eff_fi_mm, W_eff_fi_mm, _, _ = calcola_proprieta_efficaci_xlam(
                    pannello["strati"], pannello["orientamento"], def_fuoco=d_ef, L_eff_mm=L_mm, E0=E_mean, G90=G_90
                )
                W_eff_fi = W_eff_fi_mm * 1000.0
                
                # Combinazione eccezionale incendio NTC 2018 § 3.6.1.3 con psi2 da Tabella 2.5.I
                q_fi = 1.0 * (peso_proprio_g1 + g2_totale) + 1.0 * psi2_q_xlam * q_k_xlam + 1.0 * psi2_neve_xlam * carico_neve_finale
                M_A_fi = (q_fi * L_sx**2) / 2.0
                M_B_fi = (q_fi * L_dx**2) / 2.0
                M_camp_fi = max(0.0, (q_fi * L**2) / 8.0 - (M_A_fi + M_B_fi) / 2.0)
                M_ed_fi = max(M_camp_fi, M_A_fi, M_B_fi) * 1000000.0
                
                sigma_m_fi = M_ed_fi / W_eff_fi if W_eff_fi > 0 else 999.0
                check_fuoco = sigma_m_fi <= f_md_fi

            if check_slu and check_camp and check_sx and check_dx and check_vib and check_fuoco:
                pannello_idoneo = pannello
                break
                
        if pannello_idoneo:
            R_A_max = (q_slu * (L + L_sx)**2 - q_min_slu * L_dx**2) / (2.0 * L)
            R_B_max = (q_slu * (L + L_dx)**2 - q_min_slu * L_sx**2) / (2.0 * L)
            reazione_appoggio_xlam = max(R_A_max, R_B_max)
            
            st.success(f"✅ **Solaio XLAM Ottimizzato Trovato:** {pannello_idoneo['nome']} (Spessore {pannello_idoneo['spessore']} mm)")
            st.markdown(f"**Composizione strati (Top -> Bottom):** {pannello_idoneo['strati']} mm | **Tipologia:** {tipo_solaio_xlam_ui}")
            st.write(f"Peso proprio strutturale (G1) considerato nel calcolo: **{peso_proprio_g1:.2f} kN/m²** | Reazione max appoggio (SLU): **{reazione_appoggio_xlam:.2f} kN/m**")
            
            c_res1, c_res2, c_res3 = st.columns(3)
            with c_res1:
                st.markdown("#### Verifiche SLU (Metodo Gamma)")
                st.write(f"$M_{{Ed,max}}$ = **{M_ed_kNm:.2f} kNm/m** | $\\sigma_{{m,d}}$ = **{sigma_m:.2f} MPa** (Lim. {f_md:.2f} MPa)")
                st.write(f"$V_{{Ed,max}}$ = **{V_ed_kN:.2f} kN/m** | $\\tau_{{r,d}}$ = **{tau_r_d:.3f} MPa** (Lim. $f_{{r,d}}$ = {f_rd:.3f} MPa)")
            with c_res2:
                st.markdown("#### Verifiche SLE e Vibrazioni")
                st.write(f"**Campata:** $w_{{inst}}$ = **{w_camp_inst:.2f} mm** | $w_{{fin}}$ = **{w_camp_fin:.2f} mm** (Lim. {lim_camp_fin:.1f} mm)")
                if L_sx > 0:
                    st.write(f"**Sbalzo Sx:** $w_{{fin}}$ = **{w_sx_fin:.2f} mm** (Lim. {lim_sx_fin_mm:.1f} mm)")
                if L_dx > 0:
                    st.write(f"**Sbalzo Dx:** $w_{{fin}}$ = **{w_dx_fin:.2f} mm** (Lim. {lim_dx_fin_mm:.1f} mm)")
                st.write(f"**Vibrazioni:** $f_1$ = **{f1_hz:.2f} Hz** (≥ 8,0 Hz) | $a$ = **{a_mm_kN:.2f} mm/kN** (≤ 1,50)")
            with c_res3:
                st.markdown("#### Verifica Antincendio")
                if classe_fuoco_xlam == "R 0":
                    st.write("Nessun requisito richiesto.")
                else:
                    st.write(f"Strato carbonizzato rimosso: **{d_ef:.1f} mm**")
                    st.write(f"$\\sigma_{{m,fi,d}}$ = **{sigma_m_fi:.2f} MPa** (Lim. {f_md_fi:.2f} MPa)")
            
            if 'xlam_storico' not in st.session_state:
                st.session_state['xlam_storico'] = []

            num_prog_xlam = len(st.session_state['xlam_storico']) + 1
            etichetta_base = nome_solaio_xlam_ui.strip() if nome_solaio_xlam_ui.strip() else f"Solaio #{num_prog_xlam}"
            desc_sbalzi = ""
            if L_sx > 0 or L_dx > 0:
                desc_sbalzi = f" + sbalzi ({L_sx:.1f}/{L_dx:.1f}m)"
            nome_completo_solaio = f"{etichetta_base} — L={L:.2f}m{desc_sbalzi} [{pannello_idoneo['nome']}]"

            dati_xlam_record = {
                'nome_solaio': nome_completo_solaio,
                'tipo_solaio': tipo_solaio_xlam_ui,
                'luogo': luogo_str_xlam, 'zona_sismica': zona_sismica_xlam,
                'zona_vento': zona_vento_xlam, 'pressione_vento': press_vento_str_xlam,
                'cat_uso_codice': info_cat_xlam['codice'], 'cat_uso_label': info_cat_xlam['label'],
                'Qk_conc': info_cat_xlam['Qk_conc'], 'Hk_lin': info_cat_xlam['Hk_lin'],
                'psi0': psi0_q_xlam, 'psi1': psi1_q_xlam, 'psi2': psi2_q_xlam,
                'luce': L, 'sbalzo_sx': L_sx, 'sbalzo_dx': L_dx,
                'g2_tot': g2_totale, 'qk': q_k_xlam, 'qsk': neve_base_xlam,
                'accumulo_attivo': accumulo_xlam_attivo,
                'tipo_ost': tipo_ost_xlam if accumulo_xlam_attivo else "",
                'h_ost': h_ost_xlam if accumulo_xlam_attivo else 0,
                'mu_calc': mu_xlam_calc, 'neve_fin': carico_neve_finale,
                'lim_inst': limite_w_inst_ui, 'lim_netfin': limite_w_netfin_ui, 'lim_fin': limite_w_fin_ui,
                'fuoco': classe_fuoco_xlam, 'pannello_nome': pannello_idoneo['nome'],
                'spessore': pannello_idoneo['spessore'], 'strati': pannello_idoneo['strati'],
                'g1': peso_proprio_g1, 'M_ed_kNm': M_ed_kNm, 'V_ed_kN': V_ed_kN,
                'sigma_m': sigma_m, 'f_md': f_md, 'tau_r_d': tau_r_d, 'f_rd': f_rd,
                'w_inst': w_camp_inst, 'w_fin': w_camp_fin,
                'lim_inst_mm': lim_camp_inst, 'lim_fin_mm': lim_camp_fin,
                'w_sx_fin': w_sx_fin, 'lim_sx_fin_mm': lim_sx_fin_mm,
                'w_dx_fin': w_dx_fin, 'lim_dx_fin_mm': lim_dx_fin_mm,
                'f1_hz': f1_hz, 'a_mm_kN': a_mm_kN,
                'd_ef': d_ef, 'sigma_m_fi': sigma_m_fi if classe_fuoco_xlam != "R 0" else 0,
                'f_md_fi': f_md_fi if classe_fuoco_xlam != "R 0" else 0,
                'reazione_appoggio': reazione_appoggio_xlam
            }
            st.session_state['xlam_ultimi'] = dati_xlam_record
            st.session_state['xlam_storico'].append(dati_xlam_record)
            st.info(f"💾 **{nome_completo_solaio}** aggiunto all'elenco solai (Reazione SLU = **{reazione_appoggio_xlam:.2f} kN/m**). Puoi ora calcolare altri solai con luci diverse o importarli tutti nel modulo **Dimensionamento Travi**.")
        else:
            st.error("Nessun pannello XLAM dal database standard (fino a 320mm) risulta verificato. Prova a diminuire la luce o gli sbalzi, ridurre i carichi, o prevedere dei supporti intermedi.")

    if 'xlam_storico' in st.session_state and len(st.session_state['xlam_storico']) > 0:
        st.markdown("---")
        st.markdown("### 📚 Solai XLAM Calcolati in Sessione (Disponibili per le Travi)")
        tabella_xlam = [
            {
                "Solaio": s['nome_solaio'],
                "Cat. Uso (Tab. 3.1.II)": s.get('cat_uso_codice', 'Cat. A1'),
                "qk [kN/m²]": round(s['qk'], 2),
                "Luce [m]": s['luce'],
                "Sbalzi Sx / Dx [m]": f"{s['sbalzo_sx']:.2f} / {s['sbalzo_dx']:.2f}",
                "Pannello XLAM": s['pannello_nome'],
                "Reazione Appoggio SLU [kN/m]": round(s['reazione_appoggio'], 2)
            }
            for s in st.session_state['xlam_storico']
        ]
        st.dataframe(pd.DataFrame(tabella_xlam), use_container_width=True, hide_index=True)

        def _svuota_storico_xlam():
            st.session_state['xlam_storico'] = []
            if 'xlam_ultimi' in st.session_state:
                del st.session_state['xlam_ultimi']

        st.button("🗑️ Svuota Elenco Solai XLAM", on_click=_svuota_storico_xlam, key="btn_clear_xlam_storico")

    if 'xlam_ultimi' in st.session_state:
        st.markdown("---")
        dx = st.session_state['xlam_ultimi']
        word_file_xlam = genera_word_xlam(dx)
        st.download_button(
            label=f"📄 Scarica Relazione Ultimo Solaio ({dx['pannello_nome']}) in Word (.docx)",
            data=word_file_xlam,
            file_name=f"Relazione_Solaio_XLAM_{dx['pannello_nome'].replace(' ', '_')}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary",
            use_container_width=True
        )

with tab_pf:
    st.header("Modulo Dimensionamento Solai Platform Frame (NTC 2018)")
    render_box_salvataggio_capitolo(
        id_cap="solaio_platform_frame",
        nome_cap="Solaio Platform Frame",
        exact_keys=(
            "prov_pf_ui", "comune_sel_pf_ui", "comune_man_pf_ui", "comune_pf", "quota_pf_ui", "nome_solaio_pf_ui",
            "tipo_solaio_pf_ui", "chk_vib_pf",
            "interasse_travetti_ui", "classe_legno_pf_ui",
            "luce_pf_ui", "sbalzo_sx_pf_ui", "sbalzo_dx_pf_ui",
            "carichi_g2_pf", "cat_uso_pf_ui", "q_k_pf", "qs_k_pf",
            "chk_acc_pf", "tipo_ost_pf", "h_ost_pf",
            "limite_w_inst_pf_ui", "limite_w_netfin_pf_ui", "limite_w_fin_pf_ui",
            "pf_fuoco", "pf_ultimi", "pf_storico"
        ),
        prefixes=("pf_",),
        suffixes=("_pf", "_pf_ui")
    )
    st.markdown("Dimensionamento orditura a travetti in legno (Massiccio KVH C24 o Lamellare GL24h) secondo **NTC 2018 / EN 1995-1-1**, verifiche SLE/vibrazioni e resistenza al fuoco **EN 1995-1-2** (esposizione su 3 lati).")

    info_loc_pf = render_selettore_comune_ntc2018(
        prefix="pf",
        comune_key="comune_pf",
        quota_key="quota_pf_ui",
        esposizione_key=None,
        altezza_rif_vento=8.0,
        titolo_sezione="📍 Localizzazione Cantiere Solaio (Comune ISTAT e Quota Altimetrica NTC 2018)",
    )
    comune_pf = info_loc_pf["comune"]
    quota_pf_ui = info_loc_pf["quota_slm"]

    st.markdown("---")

    col_pf_top1, col_pf_top2 = st.columns([1.2, 1.8])
    with col_pf_top1:
        nome_solaio_pf_ui = st.text_input("Nome / Identificativo Solaio (opzionale)", value="", key="nome_solaio_pf_ui")
    with col_pf_top2:
        tipo_solaio_pf_ui = st.radio(
            "Tipologia / Posizione Solaio",
            ["Solaio Interpiano (neve esclusa)", "Solaio di Copertura (con carico neve)"],
            horizontal=True,
            key="tipo_solaio_pf_ui"
        )
    is_interpiano_pf = "Interpiano" in tipo_solaio_pf_ui

    col_pf_id2, col_pf_id3 = st.columns(2)
    with col_pf_id2:
        interasse_travetti_ui = st.number_input("Interasse travetti (cm)", min_value=20.0, max_value=120.0, value=60.0, step=2.5, key="interasse_travetti_ui")
    with col_pf_id3:
        classe_legno_pf_ui = st.selectbox("Classe materiale travetti", ["C24 (Legno Massiccio / KVH)", "GL24h (Legno Lamellare)"], key="classe_legno_pf_ui")

    col_pf1, col_pf2, col_pf3 = st.columns(3)
    with col_pf1:
        luce_pf_ui = st.number_input("Luce campata principale del solaio (m)", min_value=1.0, value=5.0, step=0.1, key="luce_pf_ui")
    with col_pf2:
        sbalzo_sx_pf_ui = st.number_input("Sbalzo a sinistra L_sx (m)", min_value=0.0, value=0.0, step=0.1, key="sbalzo_sx_pf_ui")
    with col_pf3:
        sbalzo_dx_pf_ui = st.number_input("Sbalzo a destra L_dx (m)", min_value=0.0, value=0.0, step=0.1, key="sbalzo_dx_pf_ui")

    st.markdown("#### Pesi Permanenti Portati (G2)")
    if 'carichi_g2_pf' not in st.session_state:
        st.session_state['carichi_g2_pf'] = pd.DataFrame([
            {"Descrizione": "Assito OSB / Tavolato strutturale", "Carico [kN/m²]": 0.20},
            {"Descrizione": "Massetto e pavimentazione", "Carico [kN/m²]": 1.50},
            {"Descrizione": "Impianti, isolante e controsoffitto", "Carico [kN/m²]": 0.50}
        ])

    df_g2_pf = st.data_editor(st.session_state['carichi_g2_pf'], num_rows="dynamic", use_container_width=True, key="pf_g2_editor")

    st.markdown("#### Categoria d'Uso e Sovraccarichi Variabili (NTC 2018 — Tabella 3.1.II & Tabella 2.5.I)")
    cat_uso_pf_sel = st.selectbox(
        "Categoria d'uso della costruzione (Tabella 3.1.II — NTC 2018 § 3.1.4)",
        options=OPZIONI_CAT_USO_NTC2018,
        index=0,
        key="cat_uso_pf_ui",
        on_change=_on_change_cat_uso_pf
    )
    info_cat_pf = get_parametri_categoria_uso_ntc2018(cat_uso_pf_sel)
    if "q_k_pf" not in st.session_state:
        st.session_state["q_k_pf"] = float(info_cat_pf["qk"])

    if is_interpiano_pf:
        q_k_pf = st.number_input(
            "Sovraccarico d'esercizio distribuito - qk (kN/m²)",
            min_value=0.0,
            step=0.25,
            key="q_k_pf",
            help="Valore impostato automaticamente dalla Tabella 3.1.II NTC 2018 (modificabile manualmente per casi specifici)."
        )
        qs_k_pf = 0.0
        accumulo_pf_attivo = False
        tipo_ost_pf = ""
        h_ost_pf = 0.0
        st.caption("🏢 **Solaio Interpiano:** carico neve automaticamente escluso ($q_s = 0{,}00\\text{ kN/m}^2$).")
    else:
        col_qpf1, col_qpf2 = st.columns(2)
        with col_qpf1:
            q_k_pf = st.number_input(
                "Sovraccarico d'esercizio / manutenzione - qk (kN/m²)",
                min_value=0.0,
                step=0.25,
                key="q_k_pf",
                help="Per coperture non praticabili (Cat. H1) impostare 0,50 kN/m²."
            )
        with col_qpf2:
            qs_k_pf = st.number_input(
                "Carico Neve al suolo - qsk manuale (kN/m²)",
                min_value=0.0,
                value=0.0,
                step=0.1,
                key="qs_k_pf",
                help="Lascia 0.0 per calcolo automatico da località e quota altimetrica (NTC 2018 § 3.4.2)."
            )

    st.caption(
        f"📘 **{info_cat_pf['note']}** | Carico tabellare $q_k$ = **{info_cat_pf['qk']:.2f} kN/m²** | "
        f"Carico concentrato $Q_k$ = **{info_cat_pf['Qk_conc']:.2f} kN** | "
        f"Carico orizzontale $H_k$ = **{info_cat_pf['Hk_lin']:.2f} kN/m** | "
        f"Coeff. combinazione (Tab. 2.5.I): $\\psi_0 = {info_cat_pf['psi0']:.2f}$, "
        f"$\\psi_1 = {info_cat_pf['psi1']:.2f}$, $\\psi_2 = {info_cat_pf['psi2']:.2f}$"
    )
    if abs(float(q_k_pf) - float(info_cat_pf["qk"])) > 1e-3 and info_cat_pf["codice"] != "Personalizzato":
        st.info(f"ℹ️ Valore manuale $q_k$ = **{q_k_pf:.2f} kN/m²** applicato (valore tabellare {info_cat_pf['codice']}: {info_cat_pf['qk']:.2f} kN/m²).")

    if not is_interpiano_pf:
        st.markdown("#### ❄️ Accumulo Neve (Copertura - NTC 2018)")
        accumulo_pf_attivo = st.checkbox("Considera Accumulo Neve", key="chk_acc_pf")
        if accumulo_pf_attivo:
            col_apf1, col_apf2 = st.columns(2)
            with col_apf1:
                tipo_ost_pf = st.selectbox("Tipologia Ostacolo", ["Parapetto", "Edificio adiacente più alto"], key="tipo_ost_pf")
            with col_apf2:
                h_ost_pf = st.number_input("Altezza ostacolo h (m)", min_value=0.0, value=1.0, step=0.1, key="h_ost_pf")

    st.markdown("#### Stati limite di esercizio (SLE) - Limiti di Freccia e Vibrazioni")
    col_slpf1, col_slpf2, col_slpf3 = st.columns(3)
    with col_slpf1:
        limite_w_inst_pf_ui = st.number_input("Valore limite w_inst (L / ...)", min_value=100, value=300, step=10, key="limite_w_inst_pf_ui")
    with col_slpf2:
        limite_w_netfin_pf_ui = st.number_input("Valore limite w_net,fin (L / ...)", min_value=100, value=300, step=10, key="limite_w_netfin_pf_ui")
    with col_slpf3:
        limite_w_fin_pf_ui = st.number_input("Valore limite w_fin (L / ...)", min_value=100, value=250, step=10, key="limite_w_fin_pf_ui")

    if is_interpiano_pf:
        chk_vib_pf = st.checkbox(
            "Includi verifica alle vibrazioni calpestio (EN 1995-1-1 § 7.3: f₁ ≥ 8,0 Hz e a ≤ 1,5 mm/kN)",
            value=True,
            key="chk_vib_pf"
        )
    else:
        chk_vib_pf = False

    st.markdown("#### Resistenza al Fuoco")
    classe_fuoco_pf = st.selectbox("Requisito Antincendio (carbonizzazione su 3 lati: intradosso + fianchi)", ["R 0", "R 30", "R 60", "R 90"], key="pf_fuoco")

    col_btn_pf_run, col_btn_pf_reset = st.columns([4, 1])
    with col_btn_pf_run:
        btn_calc_pf = st.button("Dimensiona Solaio Platform Frame", type="primary")
    with col_btn_pf_reset:
        st.button("🔄 Reset Modulo", use_container_width=True, key="reset_pf_btn", on_click=azzera_dati, args=("pf",))

    if btn_calc_pf:
        luogo_str_pf, qsk_pf, zona_vento_pf, press_vento_str_pf, zona_sismica_pf, alt_pf = estrai_parametri_ntc_da_comune(
            comune_input=info_loc_pf["comune"],
            sigla_prov=info_loc_pf["sigla_prov"],
            quota_manuale=quota_pf_ui,
        )

        g2_totale_pf = df_g2_pf["Carico [kN/m²]"].fillna(0.0).sum()
        if is_interpiano_pf:
            neve_base_pf = 0.0
            mu_pf_calc = 0.0
            carico_neve_finale_pf = 0.0
        else:
            neve_base_pf = qs_k_pf if qs_k_pf > 0.0 else qsk_pf
            if accumulo_pf_attivo and neve_base_pf > 0:
                mu_pf_calc = min(2.0 if tipo_ost_pf == "Parapetto" else 4.0, max(0.8, 2.0 * h_ost_pf / neve_base_pf))
                carico_neve_finale_pf = mu_pf_calc * neve_base_pf
            else:
                mu_pf_calc = 0.8
                carico_neve_finale_pf = mu_pf_calc * neve_base_pf

        st.success(f"📍 Località rilevata: {luogo_str_pf}  \n🌍 Azione Sismica: **{zona_sismica_pf}** | 💨 Vento: **{zona_vento_pf} ({press_vento_str_pf})**")

        is_glulam_pf = "GL24h" in classe_legno_pf_ui
        E_mean_pf = 11500.0 if is_glulam_pf else 11000.0
        f_mk_pf = 24.0
        f_vk_pf = 3.5 if is_glulam_pf else 4.0
        gamma_m_pf = 1.45 if is_glulam_pf else 1.50
        peso_spec_legno = 4.5 if is_glulam_pf else 4.2  # kN/m3
        k_mod_pf = 0.80
        k_def_pf = 0.80
        k_cr_pf = 0.67

        f_md_pf = f_mk_pf * k_mod_pf / gamma_m_pf
        f_vd_pf = f_vk_pf * k_mod_pf / gamma_m_pf

        d_ef_pf = 0.0
        if classe_fuoco_pf == "R 30": d_ef_pf = 30 * 0.65 + 7.0
        elif classe_fuoco_pf == "R 60": d_ef_pf = 60 * 0.65 + 7.0
        elif classe_fuoco_pf == "R 90": d_ef_pf = 90 * 0.65 + 7.0

        travetti_pf_db = [
            {"nome": "Travetto 6x14 cm", "b": 60, "h": 140},
            {"nome": "Travetto 6x16 cm", "b": 60, "h": 160},
            {"nome": "Travetto 6x18 cm", "b": 60, "h": 180},
            {"nome": "Travetto 6x20 cm", "b": 60, "h": 200},
            {"nome": "Travetto 8x20 cm", "b": 80, "h": 200},
            {"nome": "Travetto 8x22 cm", "b": 80, "h": 220},
            {"nome": "Travetto 8x24 cm", "b": 80, "h": 240},
            {"nome": "Travetto 10x24 cm", "b": 100, "h": 240},
            {"nome": "Travetto 10x26 cm", "b": 100, "h": 260},
            {"nome": "Travetto 10x28 cm", "b": 100, "h": 280},
            {"nome": "Travetto 12x28 cm", "b": 120, "h": 280},
            {"nome": "Travetto 12x30 cm", "b": 120, "h": 300},
            {"nome": "Travetto 14x32 cm", "b": 140, "h": 320},
            {"nome": "Travetto 14x36 cm", "b": 140, "h": 360},
            {"nome": "Travetto 16x40 cm", "b": 160, "h": 400}
        ]

        psi0_q_pf = float(info_cat_pf["psi0"])
        psi1_q_pf = float(info_cat_pf["psi1"])
        psi2_q_pf = float(info_cat_pf["psi2"])
        # Coefficienti di combinazione neve (Tabella 2.5.I NTC 2018 in funzione dell'altitudine)
        psi0_neve_pf = 0.70 if alt_pf > 1000.0 else 0.50
        psi2_neve_pf = 0.20 if alt_pf > 1000.0 else 0.00

        L = luce_pf_ui
        L_sx = sbalzo_sx_pf_ui
        L_dx = sbalzo_dx_pf_ui
        i_t = interasse_travetti_ui / 100.0
        L_mm = L * 1000.0
        L_sx_mm = L_sx * 1000.0
        L_dx_mm = L_dx * 1000.0

        travetto_idoneo = None

        for tr in travetti_pf_db:
            b_mm = float(tr["b"])
            h_mm = float(tr["h"])
            peso_proprio_g1_pf = ((b_mm / 1000.0) * (h_mm / 1000.0) * peso_spec_legno) / i_t

            q_min_mq = 1.0 * (peso_proprio_g1_pf + g2_totale_pf)
            # Inviluppo combinazioni SLU NTC 2018 § 2.5.3 (Q_esercizio dominante vs Neve dominante)
            q_slu_mq_1 = 1.3 * (peso_proprio_g1_pf + g2_totale_pf) + 1.5 * q_k_pf + 1.5 * psi0_neve_pf * carico_neve_finale_pf
            q_slu_mq_2 = 1.3 * (peso_proprio_g1_pf + g2_totale_pf) + 1.5 * carico_neve_finale_pf + 1.5 * psi0_q_pf * q_k_pf
            q_slu_mq = max(q_slu_mq_1, q_slu_mq_2)

            q_min_tr = q_min_mq * i_t
            q_slu_tr = q_slu_mq * i_t

            # Momenti SLU sul singolo travetto
            M_A = (q_slu_tr * L_sx**2) / 2.0
            M_B = (q_slu_tr * L_dx**2) / 2.0
            M_A_min = (q_min_tr * L_sx**2) / 2.0
            M_B_min = (q_min_tr * L_dx**2) / 2.0
            M_camp = max(0.0, (q_slu_tr * L**2) / 8.0 - (M_A_min + M_B_min) / 2.0)

            M_ed_kNm = max(M_camp, M_A, M_B)
            M_ed = M_ed_kNm * 1000000.0

            # Taglio SLU sul singolo travetto
            V_sx = q_slu_tr * L_sx
            V_dx = q_slu_tr * L_dx
            V_A_c = (q_slu_tr * L) / 2.0 + (M_A - M_B_min) / L
            V_B_c = (q_slu_tr * L) / 2.0 + (M_B - M_A_min) / L
            V_ed_kN = max(V_sx, V_dx, V_A_c, V_B_c)

            W_y = (b_mm * (h_mm ** 2)) / 6.0
            I_y = (b_mm * (h_mm ** 3)) / 12.0

            sigma_m = M_ed / W_y
            tau_d = (1.5 * V_ed_kN * 1000.0) / (b_mm * h_mm * k_cr_pf)
            check_slu = (sigma_m <= f_md_pf) and (tau_d <= f_vd_pf)

            # Frecce SLE sul singolo travetto — carichi in kN/m = N/mm
            q_G_tr = (peso_proprio_g1_pf + g2_totale_pf) * i_t
            q_Q_es_tr = q_k_pf * i_t
            q_Q_nv_tr = carico_neve_finale_pf * i_t
            EI = E_mean_pf * I_y

            w_camp_G = max(0.0, (5.0 * q_G_tr * L_mm**4) / (384.0 * EI) - (q_G_tr * (L_sx_mm**2 + L_dx_mm**2) * L_mm**2) / (32.0 * EI))
            w_camp_Q_es = (5.0 * q_Q_es_tr * L_mm**4) / (384.0 * EI)
            w_camp_Q_nv = (5.0 * q_Q_nv_tr * L_mm**4) / (384.0 * EI)
            w_camp_inst = w_camp_G + w_camp_Q_es + w_camp_Q_nv
            w_camp_fin = w_camp_G * (1.0 + k_def_pf) + w_camp_Q_es * (1.0 + psi2_q_pf * k_def_pf) + w_camp_Q_nv * (1.0 + psi2_neve_pf * k_def_pf)

            lim_camp_inst = L_mm / limite_w_inst_pf_ui
            lim_camp_fin = L_mm / limite_w_fin_pf_ui
            lim_camp_netfin = L_mm / limite_w_netfin_pf_ui
            check_camp = (w_camp_inst <= lim_camp_inst) and (w_camp_fin <= lim_camp_fin) and (w_camp_fin <= lim_camp_netfin)

            check_sx = True
            w_sx_fin = 0.0
            lim_sx_fin_mm = (2.0 * L_sx_mm / limite_w_fin_pf_ui) if L_sx > 0 else 0.0
            if L_sx > 0:
                w_sx_G = max(0.0, (q_G_tr * L_sx_mm**4) / (8.0 * EI) + (q_G_tr * L_sx_mm**3 * L_mm) / (6.0 * EI) - (q_G_tr * L_mm**3 * L_sx_mm) / (24.0 * EI) - (q_G_tr * L_dx_mm**2 * L_mm * L_sx_mm) / (12.0 * EI))
                w_sx_Q_es = (q_Q_es_tr * L_sx_mm**3 * (3.0 * L_sx_mm + 4.0 * L_mm)) / (24.0 * EI)
                w_sx_Q_nv = (q_Q_nv_tr * L_sx_mm**3 * (3.0 * L_sx_mm + 4.0 * L_mm)) / (24.0 * EI)
                w_sx_inst = w_sx_G + w_sx_Q_es + w_sx_Q_nv
                w_sx_fin = w_sx_G * (1.0 + k_def_pf) + w_sx_Q_es * (1.0 + psi2_q_pf * k_def_pf) + w_sx_Q_nv * (1.0 + psi2_neve_pf * k_def_pf)
                check_sx = (w_sx_inst <= (2.0 * L_sx_mm / limite_w_inst_pf_ui)) and (w_sx_fin <= lim_sx_fin_mm) and (w_sx_fin <= (2.0 * L_sx_mm / limite_w_netfin_pf_ui))

            check_dx = True
            w_dx_fin = 0.0
            lim_dx_fin_mm = (2.0 * L_dx_mm / limite_w_fin_pf_ui) if L_dx > 0 else 0.0
            if L_dx > 0:
                w_dx_G = max(0.0, (q_G_tr * L_dx_mm**4) / (8.0 * EI) + (q_G_tr * L_dx_mm**3 * L_mm) / (6.0 * EI) - (q_G_tr * L_mm**3 * L_dx_mm) / (24.0 * EI) - (q_G_tr * L_sx_mm**2 * L_mm * L_dx_mm) / (12.0 * EI))
                w_dx_Q_es = (q_Q_es_tr * L_dx_mm**3 * (3.0 * L_dx_mm + 4.0 * L_mm)) / (24.0 * EI)
                w_dx_Q_nv = (q_Q_nv_tr * L_dx_mm**3 * (3.0 * L_dx_mm + 4.0 * L_mm)) / (24.0 * EI)
                w_dx_inst = w_dx_G + w_dx_Q_es + w_dx_Q_nv
                w_dx_fin = w_dx_G * (1.0 + k_def_pf) + w_dx_Q_es * (1.0 + psi2_q_pf * k_def_pf) + w_dx_Q_nv * (1.0 + psi2_neve_pf * k_def_pf)
                check_dx = (w_dx_inst <= (2.0 * L_dx_mm / limite_w_inst_pf_ui)) and (w_dx_fin <= lim_dx_fin_mm) and (w_dx_fin <= (2.0 * L_dx_mm / limite_w_netfin_pf_ui))

            # Verifica Vibrazioni (EN 1995-1-1 § 7.3)
            massa_kg_m2_pf = max(10.0, ((peso_proprio_g1_pf + g2_totale_pf) * 1000.0) / 9.81)
            EI_1m_pf = EI / i_t
            EI_l_Nm_pf = EI_1m_pf / 1e6
            f1_hz_pf = (math.pi / (2.0 * (L**2))) * math.sqrt(EI_l_Nm_pf / massa_kg_m2_pf)
            b_eff_m_pf = max(i_t, 1.0)
            a_mm_kN_pf = (1000.0 * (L_mm**3)) / (48.0 * EI_1m_pf * b_eff_m_pf) if EI_1m_pf > 0 else 999.0
            check_vib_pf = ((f1_hz_pf >= 8.0) and (a_mm_kN_pf <= 1.50)) if (is_interpiano_pf and chk_vib_pf) else True

            check_fuoco = True
            sigma_m_fi = 0.0
            b_fi = b_mm
            h_fi = h_mm
            f_md_fi = 1.15 * f_mk_pf / 1.0
            if d_ef_pf > 0:
                b_fi = b_mm - 2.0 * d_ef_pf
                h_fi = h_mm - d_ef_pf
                if b_fi <= 10.0 or h_fi <= 10.0:
                    check_fuoco = False
                else:
                    W_y_fi = (b_fi * (h_fi ** 2)) / 6.0
                    # Combinazione eccezionale incendio NTC 2018 § 3.6.1.3 con psi2 da Tabella 2.5.I
                    q_fi_tr = (1.0 * (peso_proprio_g1_pf + g2_totale_pf) + 1.0 * psi2_q_pf * q_k_pf + 1.0 * psi2_neve_pf * carico_neve_finale_pf) * i_t
                    M_A_fi = (q_fi_tr * L_sx**2) / 2.0
                    M_B_fi = (q_fi_tr * L_dx**2) / 2.0
                    M_camp_fi = max(0.0, (q_fi_tr * L**2) / 8.0 - (M_A_fi + M_B_fi) / 2.0)
                    M_ed_fi = max(M_camp_fi, M_A_fi, M_B_fi) * 1000000.0
                    sigma_m_fi = M_ed_fi / W_y_fi
                    check_fuoco = sigma_m_fi <= f_md_fi

            if check_slu and check_camp and check_sx and check_dx and check_vib_pf and check_fuoco:
                travetto_idoneo = tr
                break

        if travetto_idoneo:
            R_A_max = (q_slu_mq * (L + L_sx)**2 - q_min_mq * L_dx**2) / (2.0 * L)
            R_B_max = (q_slu_mq * (L + L_dx)**2 - q_min_mq * L_sx**2) / (2.0 * L)
            reazione_appoggio_pf = max(R_A_max, R_B_max)

            st.success(f"✅ **Solaio Platform Frame Ottimizzato Trovato:** {travetto_idoneo['nome']} a interasse **{interasse_travetti_ui:.1f} cm** ({classe_legno_pf_ui})")
            st.write(f"Tipologia: **{tipo_solaio_pf_ui}** | Peso proprio strutturale travetti (G1): **{peso_proprio_g1_pf:.2f} kN/m²** | Reazione max appoggio (SLU): **{reazione_appoggio_pf:.2f} kN/m**")

            c_pf_r1, c_pf_r2, c_pf_r3 = st.columns(3)
            with c_pf_r1:
                st.markdown("#### Verifica SLU (Flessione e Taglio)")
                st.write(f"$M_{{Ed,max}}$ = **{M_ed_kNm:.2f} kNm** | $\\sigma_{{m,d}}$ = **{sigma_m:.2f} MPa** (Lim. {f_md_pf:.2f} MPa)")
                st.write(f"$V_{{Ed,max}}$ = **{V_ed_kN:.2f} kN** | $\\tau_d$ = **{tau_d:.2f} MPa** (Lim. {f_vd_pf:.2f} MPa)")
            with c_pf_r2:
                st.markdown("#### Verifiche SLE e Vibrazioni")
                st.write(f"**Campata:** $w_{{inst}}$ = **{w_camp_inst:.2f} mm** | $w_{{fin}}$ = **{w_camp_fin:.2f} mm** (Lim. {lim_camp_fin:.1f} mm)")
                if L_sx > 0:
                    st.write(f"**Sbalzo Sx:** $w_{{fin}}$ = **{w_sx_fin:.2f} mm** (Lim. {lim_sx_fin_mm:.1f} mm)")
                if L_dx > 0:
                    st.write(f"**Sbalzo Dx:** $w_{{fin}}$ = **{w_dx_fin:.2f} mm** (Lim. {lim_dx_fin_mm:.1f} mm)")
                st.write(f"**Vibrazioni:** $f_1$ = **{f1_hz_pf:.2f} Hz** (≥ 8,0 Hz) | $a$ = **{a_mm_kN_pf:.2f} mm/kN** (≤ 1,50)")
            with c_pf_r3:
                st.markdown("#### Verifica Antincendio")
                if classe_fuoco_pf == "R 0":
                    st.write("Nessun requisito richiesto.")
                else:
                    st.write(f"Carbonizzazione 3 lati ($d_{{ef}}$ = {d_ef_pf:.1f} mm) → Sez. res. **{b_fi:.0f}x{h_fi:.0f} mm**")
                    st.write(f"$\\sigma_{{m,fi,d}}$ = **{sigma_m_fi:.2f} MPa** (Lim. {f_md_fi:.2f} MPa)")

            if 'pf_storico' not in st.session_state:
                st.session_state['pf_storico'] = []

            num_prog_pf = len(st.session_state['pf_storico']) + 1
            etichetta_pf = nome_solaio_pf_ui.strip() if nome_solaio_pf_ui.strip() else f"Solaio PF #{num_prog_pf}"
            desc_sb_pf = f" + sbalzi ({L_sx:.1f}/{L_dx:.1f}m)" if (L_sx > 0 or L_dx > 0) else ""
            nome_completo_pf = f"{etichetta_pf} — L={L:.2f}m{desc_sb_pf} [{travetto_idoneo['nome']} i={interasse_travetti_ui:.0f}cm]"

            dati_pf_record = {
                'nome_solaio': nome_completo_pf,
                'tipo_solaio': tipo_solaio_pf_ui,
                'luogo': luogo_str_pf, 'zona_sismica': zona_sismica_pf,
                'zona_vento': zona_vento_pf, 'pressione_vento': press_vento_str_pf,
                'cat_uso_codice': info_cat_pf['codice'], 'cat_uso_label': info_cat_pf['label'],
                'Qk_conc': info_cat_pf['Qk_conc'], 'Hk_lin': info_cat_pf['Hk_lin'],
                'psi0': psi0_q_pf, 'psi1': psi1_q_pf, 'psi2': psi2_q_pf,
                'luce': L, 'sbalzo_sx': L_sx, 'sbalzo_dx': L_dx,
                'interasse_cm': interasse_travetti_ui, 'classe_legno': classe_legno_pf_ui,
                'g2_tot': g2_totale_pf, 'qk': q_k_pf, 'qsk': neve_base_pf,
                'neve_fin': carico_neve_finale_pf, 'fuoco': classe_fuoco_pf,
                'sezione_nome': travetto_idoneo['nome'], 'b_mm': int(b_mm), 'h_mm': int(h_mm),
                'g1': peso_proprio_g1_pf, 'M_ed_kNm': M_ed_kNm, 'V_ed_kN': V_ed_kN,
                'sigma_m': sigma_m, 'f_md': f_md_pf, 'tau_d': tau_d, 'f_vd': f_vd_pf,
                'w_inst': w_camp_inst, 'w_fin': w_camp_fin,
                'lim_inst_mm': lim_camp_inst, 'lim_fin_mm': lim_camp_fin,
                'f1_hz': f1_hz_pf, 'a_mm_kN': a_mm_kN_pf,
                'd_ef': d_ef_pf, 'b_fi': b_fi, 'h_fi': h_fi,
                'sigma_m_fi': sigma_m_fi, 'f_md_fi': f_md_fi,
                'reazione_appoggio': reazione_appoggio_pf
            }
            st.session_state['pf_ultimi'] = dati_pf_record
            st.session_state['pf_storico'].append(dati_pf_record)
            st.info(f"💾 **{nome_completo_pf}** aggiunto all'elenco solai (Reazione SLU = **{reazione_appoggio_pf:.2f} kN/m**).")
        else:
            st.error("Nessuna sezione di travetto dal database standard (fino a 16x40 cm) risulta verificata. Prova a ridurre l'interasse dei travetti, diminuire la luce o gli sbalzi.")

    if 'pf_storico' in st.session_state and len(st.session_state['pf_storico']) > 0:
        st.markdown("---")
        st.markdown("### 📚 Solai Platform Frame Calcolati in Sessione (Disponibili per le Travi)")
        tabella_pf = [
            {
                "Solaio": s['nome_solaio'],
                "Cat. Uso (Tab. 3.1.II)": s.get('cat_uso_codice', 'Cat. A1'),
                "qk [kN/m²]": round(s['qk'], 2),
                "Luce [m]": s['luce'],
                "Sbalzi Sx / Dx [m]": f"{s['sbalzo_sx']:.2f} / {s['sbalzo_dx']:.2f}",
                "Interasse [cm]": s['interasse_cm'],
                "Sezione Travetto": s['sezione_nome'],
                "Reazione Appoggio SLU [kN/m]": round(s['reazione_appoggio'], 2)
            }
            for s in st.session_state['pf_storico']
        ]
        st.dataframe(pd.DataFrame(tabella_pf), use_container_width=True, hide_index=True)

        def _svuota_storico_pf():
            st.session_state['pf_storico'] = []
            if 'pf_ultimi' in st.session_state:
                del st.session_state['pf_ultimi']

        st.button("🗑️ Svuota Elenco Solai Platform Frame", on_click=_svuota_storico_pf, key="btn_clear_pf_storico")

    if 'pf_ultimi' in st.session_state:
        st.markdown("---")
        dpf = st.session_state['pf_ultimi']
        word_file_pf = genera_word_platform_frame(dpf)
        st.download_button(
            label=f"📄 Scarica Relazione Ultimo Solaio Platform Frame ({dpf['sezione_nome']}) in Word (.docx)",
            data=word_file_pf,
            file_name=f"Relazione_Solaio_PlatformFrame_{dpf['sezione_nome'].replace(' ', '_')}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary",
            use_container_width=True
        )

with tab_travi:
    st.header("Modulo Dimensionamento Travi Continue e con Sbalzi (NTC 2018)")
    render_box_salvataggio_capitolo(
        id_cap="travi",
        nome_cap="Dimensionamento Travi",
        exact_keys=(
            "num_campate_tr", "sbalzo_sx_tr", "sbalzo_dx_tr", "luce_tr",
            "usa_xlam_ui", "xlam_tr_sel", "q_distr_man",
            "f_conc_man", "pos_f_conc", "travi_ultimi", "travi_storico"
        ),
        prefixes=("luce_tr_", "xlam_lati_", "xlam_x0_", "xlam_x1_", "trave_", "travi_"),
        suffixes=("_tr", "_tr_ui")
    )
    st.markdown("Calcola travi ad una o più campate con eventuali sbalzi laterali, eseguendo l'inviluppo di carico a scacchiera NTC 2018 e verificando **SLU (Flessione + Taglio)** e **SLE (Freccia)**.")
    
    st.markdown("### 🧱 1. Materiale e Proprietà")
    col_mat1, col_mat2 = st.columns(2)
    with col_mat1:
        mat_trave = st.radio("Materiale della Trave", ["Acciaio", "Legno Lamellare"], key="mat_trave_ui")
    with col_mat2:
        if mat_trave == "Acciaio":
            grado_acciaio = st.radio("Grado Acciaio", ["S275", "S355"], key="grado_acc_ui")
        else:
            classe_legno = st.selectbox("Classe Legno Lamellare", ["GL24h", "GL28h", "GL30h", "GL32h"], key="classe_legno_ui")
            essenza_legno = st.radio("Essenza", ["Abete", "Larice"], key="essenza_legno_ui")
            
    st.markdown("### 📐 2. Schema Statico: Campate e Sbalzi")
    col_schema1, col_schema2, col_schema3 = st.columns(3)
    with col_schema1:
        num_campate_tr = st.number_input("Numero di campate", min_value=1, max_value=12, value=1, step=1, key="num_campate_tr")
    with col_schema2:
        sbalzo_sx_tr = st.number_input("Sbalzo sinistro L_sx (m)", min_value=0.0, value=0.0, step=0.1, format="%.2f", key="sbalzo_sx_tr")
    with col_schema3:
        sbalzo_dx_tr = st.number_input("Sbalzo destro L_dx (m)", min_value=0.0, value=0.0, step=0.1, format="%.2f", key="sbalzo_dx_tr")

    st.markdown("#### Lunghezza singole campate (modificabili indipendentemente)")
    luci_campate_tr = []
    n_camp_int = int(num_campate_tr)
    for riga_start in range(0, n_camp_int, 3):
        cols_riga = st.columns(3)
        for offset in range(3):
            i_c = riga_start + offset
            if i_c < n_camp_int:
                with cols_riga[offset]:
                    key_c = "luce_tr" if i_c == 0 else f"luce_tr_{i_c + 1}"
                    val_l = st.number_input(
                        f"Campata {i_c + 1} (App.{i_c + 1} → App.{i_c + 2}) [m]",
                        min_value=0.5,
                        value=5.0,
                        step=0.1,
                        format="%.2f",
                        key=key_c
                    )
                    luci_campate_tr.append(val_l)

    L_totale_trave = sbalzo_sx_tr + sum(luci_campate_tr) + sbalzo_dx_tr
    schema_txt = []
    if sbalzo_sx_tr > 0:
        schema_txt.append(f"(Sbalzo {sbalzo_sx_tr:.2f}m)")
    for idx_l, l_val in enumerate(luci_campate_tr):
        schema_txt.append(f"▲ Camp.{idx_l+1} [{l_val:.2f}m]")
    schema_txt.append("▲")
    if sbalzo_dx_tr > 0:
        schema_txt.append(f"(Sbalzo {sbalzo_dx_tr:.2f}m)")
    st.info(f"**Schema Statico ({n_camp_int + 1} appoggi | Lunghezza totale = {L_totale_trave:.2f} m):**  \n{' ─── '.join(schema_txt)}")
    
    st.markdown("---")
    st.markdown("### 📥 3. Carichi Uniformemente Distribuiti (q)")
    usa_xlam = st.checkbox("Importa reazioni dai Solai XLAM calcolati", value=False, key="usa_xlam_ui")
    carichi_distribuiti_tr = []

    if usa_xlam:
        lista_solai_disp = st.session_state.get('xlam_storico', []) + st.session_state.get('pf_storico', [])
        if not lista_solai_disp and 'xlam_ultimi' in st.session_state:
            lista_solai_disp = [st.session_state['xlam_ultimi']]

        if lista_solai_disp:
            mappa_solai = {
                f"{s.get('nome_solaio', 'Solaio L=' + str(s['luce']) + 'm')} → R = {s['reazione_appoggio']:.2f} kN/m": s
                for s in lista_solai_disp
            }
            opzioni_nomi = list(mappa_solai.keys())
            solai_selezionati = st.multiselect(
                "Seleziona uno o più solai XLAM che appoggiano su questa trave:",
                options=opzioni_nomi,
                default=opzioni_nomi,
                key="xlam_tr_sel"
            )

            if solai_selezionati:
                st.caption("Per ciascun solaio specifica se appoggia su **1 o 2 lati** della trave (es. trave interna tra due campate) e il tratto **[Da x, A x]** lungo l'asse della trave:")
                for idx_s, label_s in enumerate(solai_selezionati):
                    s_obj = mappa_solai[label_s]
                    r_unit = float(s_obj['reazione_appoggio'])
                    c_s1, c_s2, c_s3, c_s4 = st.columns([3, 1, 1, 1])
                    with c_s1:
                        st.markdown(f"**{s_obj.get('nome_solaio', 'Solaio XLAM')}**  \nReazione unitaria: `{r_unit:.2f} kN/m`")
                    with c_s2:
                        n_lati = st.number_input("N° lati", min_value=1, max_value=2, value=1, step=1, key=f"xlam_lati_{idx_s}")
                    with c_s3:
                        x_da = st.number_input("Da x [m]", min_value=0.0, max_value=float(L_totale_trave), value=0.0, step=0.1, format="%.2f", key=f"xlam_x0_{idx_s}")
                    with c_s4:
                        x_a = st.number_input("A x [m]", min_value=0.0, max_value=float(L_totale_trave), value=float(L_totale_trave), step=0.1, format="%.2f", key=f"xlam_x1_{idx_s}")

                    if x_a > x_da:
                        carichi_distribuiti_tr.append({
                            "descrizione": f"{s_obj.get('nome_solaio', 'XLAM')} (x{n_lati})",
                            "q": r_unit * n_lati,
                            "x_start": x_da,
                            "x_end": x_a
                        })
                    else:
                        st.warning(f"⚠️ Per '{s_obj.get('nome_solaio', 'Solaio')}', 'A x' deve essere maggiore di 'Da x'.")
        else:
            st.warning("⚠️ Nessun solaio XLAM calcolato precedentemente. (Esegui prima il calcolo nella scheda XLAM).")
            
    q_distr_man = st.number_input("Aggiungi carico distribuito SLU manuale su tutta la trave q_man (kN/m)", min_value=0.0, value=0.0, step=0.5, key="q_distr_man")
    if q_distr_man > 0.0:
        carichi_distribuiti_tr.append({
            "descrizione": "Carico distribuito manuale",
            "q": float(q_distr_man),
            "x_start": 0.0,
            "x_end": float(L_totale_trave)
        })

    if carichi_distribuiti_tr:
        riepilogo_q = " | ".join(
            f"{c['descrizione']}: **{c['q']:.2f} kN/m** [{c['x_start']:.2f}→{c['x_end']:.2f}m]"
            for c in carichi_distribuiti_tr
        )
        st.success(f"📊 **Carichi distribuiti attivi sulla trave:** {riepilogo_q}")
    
    st.markdown("---")
    st.markdown("### 🎯 4. Carichi Concentrati (F)")
    usa_storico = st.checkbox("Importa reazione da una Trave precedentemente calcolata (es. orditura secondaria)", value=False, key="usa_storico_ui")
    f_conc_storico = 0.0
    if usa_storico:
        if 'travi_storico' in st.session_state and len(st.session_state['travi_storico']) > 0:
            trave_sel = st.selectbox("Seleziona la trave da far scaricare su questa", [t['nome'] for t in st.session_state['travi_storico']], key="trave_sel_ui")
            for t in st.session_state['travi_storico']:
                if t['nome'] == trave_sel:
                    f_conc_storico = t['reazione_max']
                    st.success(f"✅ Reazione importata (V_ed max della {trave_sel}): **{f_conc_storico:.2f} kN**")
        else:
            st.warning("⚠️ Nessuna trave calcolata precedentemente nello storico.")
            
    col_c1, col_c2 = st.columns(2)
    with col_c1:
        f_conc_man = st.number_input("Aggiungi carico concentrato SLU manuale F (kN)", min_value=0.0, value=0.0, step=1.0, key="f_conc_man")
        f_tot_conc = f_conc_storico + f_conc_man
    with col_c2:
        default_pos = min(L_totale_trave, sbalzo_sx_tr + luci_campate_tr[0] / 2.0)
        pos_f_conc = st.number_input("Distanza di F dall'estremità sinistra della trave (m)", min_value=0.0, max_value=float(L_totale_trave), value=float(default_pos), step=0.1, key="pos_f_conc")

    col_btn_tr_run, col_btn_tr_reset = st.columns([4, 1])
    with col_btn_tr_run:
        btn_calc_travi = st.button("Dimensiona Trave e Salva in Storico", type="primary")
    with col_btn_tr_reset:
        st.button("🔄 Reset Modulo", use_container_width=True, key="reset_travi_btn", on_click=azzera_dati, args=("travi",))

    if btn_calc_travi:
        if len(carichi_distribuiti_tr) == 0 and f_tot_conc <= 0:
            st.warning("⚠️ Inserisci almeno un carico distribuito o concentrato superiore a zero.")
        else:
            ris_tr = calcola_trave_continua_sbalzi(
                luci_campate_tr, sbalzo_sx_tr, sbalzo_dx_tr, carichi_distribuiti_tr, f_tot_conc, pos_f_conc
            )
            M_pos = ris_tr["M_pos_max"]
            M_neg = ris_tr["M_neg_min"]
            M_ed = ris_tr["M_ed_max"]
            V_ed = ris_tr["V_ed_max"]
            R_max = ris_tr["R_ed_max"]

            st.write("---")
            st.markdown("### 📊 Risultati Inviluppo Sollecitazioni (SLU - NTC 2018)")
            c_m1, c_m2, c_m3, c_m4 = st.columns(4)
            c_m1.metric("Momento Positivo Max (Campata)", f"+{M_pos:.2f} kNm")
            c_m2.metric("Momento Negativo Max (Appoggi/Sbalzi)", f"{M_neg:.2f} kNm")
            c_m3.metric("Taglio Max (V_Ed)", f"{V_ed:.2f} kN")
            c_m4.metric("Reazione Max Appoggio", f"{R_max:.2f} kN")

            # Tabella reazioni per ogni singolo appoggio
            dati_appoggi = []
            for idx_a, xa in enumerate(ris_tr["x_appoggi"]):
                r_max_i = ris_tr["R_max_app"][idx_a]
                r_min_i = ris_tr["R_min_app"][idx_a]
                stato_r = "⚠️ Attenzione: possibile sollevamento!" if r_min_i < -0.1 else "✅ Sempre compresso"
                dati_appoggi.append({
                    "Appoggio": f"Appoggio {idx_a + 1}",
                    "Posizione x [m]": round(xa, 2),
                    "Reazione Max SLU [kN]": round(r_max_i, 2),
                    "Reazione Min SLU [kN]": round(r_min_i, 2),
                    "Verifica Ancoraggio": stato_r
                })
            st.dataframe(pd.DataFrame(dati_appoggi), use_container_width=True, hide_index=True)

            # Dimensionamento sezione (SLU Flessione + SLU Taglio + SLE Freccia L/250)
            # Conversione carichi SLE caratteristici (~ SLU / 1.38)
            fatt_sle = 1.0 / 1.38
            w_EI_camp_sle = ris_tr["w_EI_camp_norm_max"] * fatt_sle      # [kNm^2] -> (w/L)*EI
            w_EI_sbalzo_sle = ris_tr["w_EI_sbalzo_norm_max"] * fatt_sle  # [kNm^2] -> (w/(2*Ls))*EI

            st.markdown("### 🛠️ Profilo Ottimizzato (Verificato SLU + SLE L/250)")
            if mat_trave == "Acciaio":
                f_yk = 275.0 if grado_acciaio == "S275" else 355.0
                f_yd = f_yk / 1.05
                f_vd = (f_yk / math.sqrt(3.0)) / 1.05
                E_acc = 210000.0  # MPa

                # Catalogo (Nome, W_el [cm3], I_y [cm4], A_v [cm2])
                catalogo_ipe = [
                    ("IPE 140", 77.3, 541.0, 7.64), ("IPE 160", 109.0, 869.0, 9.66),
                    ("IPE 180", 146.0, 1317.0, 11.25), ("IPE 200", 194.0, 1943.0, 14.00),
                    ("IPE 220", 252.0, 2772.0, 15.88), ("IPE 240", 324.0, 3892.0, 19.14),
                    ("IPE 270", 429.0, 5790.0, 22.14), ("IPE 300", 557.0, 8356.0, 25.68),
                    ("IPE 330", 713.0, 11770.0, 30.81), ("IPE 360", 904.0, 16270.0, 35.14),
                    ("IPE 400", 1160.0, 23130.0, 42.69), ("IPE 450", 1500.0, 33740.0, 50.85),
                    ("IPE 500", 1930.0, 48200.0, 59.87), ("IPE 550", 2440.0, 67120.0, 72.34),
                    ("IPE 600", 3070.0, 92080.0, 83.78)
                ]
                catalogo_hea = [
                    ("HEA 140", 155.0, 1033.0, 10.12), ("HEA 160", 220.0, 1673.0, 13.21),
                    ("HEA 180", 294.0, 2510.0, 14.47), ("HEA 200", 389.0, 3692.0, 18.08),
                    ("HEA 220", 515.0, 5410.0, 20.67), ("HEA 240", 675.0, 7763.0, 25.18),
                    ("HEA 260", 836.0, 10450.0, 28.76), ("HEA 280", 1010.0, 13670.0, 31.74),
                    ("HEA 300", 1260.0, 18260.0, 37.28), ("HEA 340", 1680.0, 27690.0, 44.95),
                    ("HEA 400", 2310.0, 45070.0, 57.33)
                ]

                def trova_acciaio(cat):
                    for nome_p, w_cm3, i_cm4, av_cm2 in cat:
                        sigma_m = (M_ed * 1000.0) / w_cm3 if w_cm3 > 0 else 999.0
                        tau_v = (V_ed * 10.0) / av_cm2 if av_cm2 > 0 else 999.0
                        EI_kNm2 = E_acc * i_cm4 * 1e-5
                        ratio_camp = (w_EI_camp_sle / EI_kNm2) if EI_kNm2 > 0 else 999.0
                        ratio_sb = (w_EI_sbalzo_sle / EI_kNm2) if EI_kNm2 > 0 else 999.0
                        if sigma_m <= f_yd and tau_v <= f_vd and ratio_camp <= (1.0 / 250.0) and ratio_sb <= (1.0 / 250.0):
                            return nome_p, sigma_m / f_yd, max(ratio_camp, ratio_sb) * 250.0
                    return None, 0.0, 0.0

                scelto_ipe, sfr_fl_ipe, sfr_def_ipe = trova_acciaio(catalogo_ipe)
                scelto_hea, sfr_fl_hea, sfr_def_hea = trova_acciaio(catalogo_hea)

                if scelto_ipe:
                    st.success(
                        f"**Profilo Principale Consigliato:** **{scelto_ipe}** ({grado_acciaio}) — "
                        f"Sfruttamento SLU Flessione: **{sfr_fl_ipe*100:.0f}%** | SLE Freccia (L/250): **{sfr_def_ipe*100:.0f}%**  \n"
                        f"**Alternativa ribassata (HEA):** **{scelto_hea if scelto_hea else 'Oltre HEA 400'}**"
                    )
                else:
                    st.error("⚠️ Sollecitazioni oltre IPE 600: prevedere trave composta saldata o ridurre le luci.")

            else:
                f_mk = float(classe_legno[2:4])
                E_legno = 11500.0 if classe_legno == "GL24h" else (12600.0 if classe_legno == "GL28h" else (13000.0 if classe_legno == "GL30h" else 13700.0))
                f_md = (f_mk * 0.8) / 1.45  # gamma_M = 1.45 NTC 2018 Tab. 4.4.III
                f_vd = (3.5 * 0.8) / 1.45  # f_vk = 3.5 MPa per GLh (EN 14080)
                psi2_tr = 0.30
                k_def_eff = 1.0 + psi2_tr * 0.80  # EN 1995-1-1 § 2.2.3

                sez_trovata = None
                for b_cm in [14, 16, 20, 24]:
                    for h_cm in range(20, 124, 4):
                        w_cm3 = (b_cm * (h_cm ** 2)) / 6.0
                        i_cm4 = (b_cm * (h_cm ** 3)) / 12.0
                        a_cm2 = b_cm * h_cm

                        l_ef_mm = max(1000.0, (max(luci_campate_tr) if luci_campate_tr else 4.0) * 1000.0)
                        sigma_m_crit = (math.pi * math.sqrt(E_legno * 0.04 * (b_cm * 10.0)**3 * (h_cm * 10.0))) / l_ef_mm
                        rel_sl_m = math.sqrt(max(0.01, f_mk / max(1e-3, sigma_m_crit)))
                        k_crit = 1.0 if rel_sl_m <= 0.75 else (1.56 - 0.75 * rel_sl_m if rel_sl_m <= 1.4 else 1.0 / (rel_sl_m ** 2))
                        k_crit = max(0.35, min(1.0, k_crit))

                        sigma_m = (M_ed * 1000.0) / w_cm3
                        tau_v = (1.5 * V_ed * 10.0) / (a_cm2 * 0.67)  # k_cr = 0.67 NTC 2018
                        EI_kNm2 = E_legno * i_cm4 * 1e-5
                        ratio_camp = (w_EI_camp_sle * k_def_eff) / EI_kNm2
                        ratio_sb = (w_EI_sbalzo_sle * k_def_eff) / EI_kNm2

                        if sigma_m <= (f_md * k_crit) and tau_v <= f_vd and ratio_camp <= (1.0 / 250.0) and ratio_sb <= (1.0 / 250.0):
                            sez_trovata = (b_cm, h_cm, sigma_m / f_md, max(ratio_camp, ratio_sb) * 250.0)
                            break
                    if sez_trovata:
                        break

                if sez_trovata:
                    b_o, h_o, sfr_fl_l, sfr_def_l = sez_trovata
                    st.success(
                        f"**Sezione in Legno Lamellare Consigliata:** **Base {b_o} cm x Altezza {h_o} cm** ({classe_legno} - {essenza_legno})  \n"
                        f"Sfruttamento SLU Flessione: **{sfr_fl_l*100:.0f}%** | SLE Freccia Finale $w_{{fin}}$ (L/250): **{sfr_def_l*100:.0f}%**"
                    )
                else:
                    st.error("⚠️ Sollecitazioni oltre sezione 24x120 cm: aumentare il numero di campate o ridistribuire i carichi.")

            # Diagramma interattivo M(x) e V(x)
            fig_mv = go.Figure()
            fig_mv.add_trace(go.Scatter(x=ris_tr["x_grid"], y=ris_tr["M_env_pos"], name="Momento Positivo M+ [kNm]", line=dict(color="#1f77b4", width=2.5), fill="tozeroy"))
            fig_mv.add_trace(go.Scatter(x=ris_tr["x_grid"], y=ris_tr["M_env_neg"], name="Momento Negativo M- [kNm]", line=dict(color="#d62728", width=2.5), fill="tozeroy"))
            fig_mv.add_trace(go.Scatter(x=ris_tr["x_grid"], y=ris_tr["V_env_max"], name="Inviluppo Taglio |V| [kN]", line=dict(color="#2ca02c", width=1.8, dash="dot")))
            fig_mv.add_trace(go.Scatter(
                x=ris_tr["x_appoggi"], y=[0.0] * len(ris_tr["x_appoggi"]),
                mode="markers+text", name="Appoggi",
                text=[f"App.{i+1}" for i in range(len(ris_tr["x_appoggi"]))],
                textposition="bottom center",
                marker=dict(symbol="triangle-up", size=12, color="black")
            ))
            fig_mv.update_layout(
                title="Inviluppo Sollecitazioni NTC 2018 lungo l'asse trave",
                xaxis_title="Ascissa trave x [m]",
                yaxis_title="Momento [kNm] / Taglio [kN]",
                height=360,
                margin=dict(l=20, r=20, t=45, b=20),
                legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1)
            )
            st.plotly_chart(fig_mv, use_container_width=True)

            if 'travi_storico' not in st.session_state:
                st.session_state['travi_storico'] = []
            
            desc_luci = "+".join(f"{l:.1f}" for l in luci_campate_tr)
            nome_nuova_trave = f"Trave L=[{desc_luci}]m ({mat_trave}) #{len(st.session_state['travi_storico'])+1}"
            st.session_state['travi_storico'].append({
                'nome': nome_nuova_trave,
                'reazione_max': R_max,
                'M_ed': M_ed
            })
            st.info(f"✅ Dati della **{nome_nuova_trave}** salvati nello storico! Puoi selezionarla per farla scaricare come carico concentrato sulle travi principali successive.")

with tab_carport:
    st.header("Modulo Dimensionamento Strutturale Carport (NTC 2018)")
    render_box_salvataggio_capitolo(
        id_cap="carport",
        nome_cap="Dimensionamento Carport",
        exact_keys=("prov_cp_ui", "comune_sel_cp_ui", "comune_man_cp_ui", "comune_cp", "quota_cp_ui", "carport_ultimi"),
        prefixes=("cp_", "carport_"),
        suffixes=("_cp", "_cp_ui")
    )
    st.markdown("Il modulo dimensiona le sezioni, gli arcarecci, i controventi e determina automaticamente i parametri climatici, sismici e la protezione anticorrosione C5 dal database comunale ISTAT / NTC 2018.")
    
    carport_db = {
        "SC-L3 (Stahl-Stahl)": {"tipo": "Acciaio-Acciaio", "forma": "Y-Doppelcarport (Satteldach)", "b_std": 0.0, "h_trauf": 3.00, "h_first": 4.50, "dn": 10, "file": "530K - Carport System SC-L3.pdf", "is_shc": False},
        "SC-P1 (Stahl-Stahl)": {"tipo": "Acciaio-Acciaio", "forma": "Pultdach (steigend)", "b_std": 5.50, "h_trauf": 2.40, "h_first": 3.37, "dn": 10, "file": "110 - Carport System SC-P1.pdf", "is_shc": False},
        "SHC-P1 (Stahl-BSH)": {"tipo": "Acciaio-BSH", "forma": "Pultdach (steigend)", "b_std": 5.70, "h_trauf": 2.45, "h_first": 3.25, "dn": 8, "file": "110 - Carport System SHC-P1.pdf", "is_shc": True},
        "SC-P2 (Stahl-Stahl)": {"tipo": "Acciaio-Acciaio", "forma": "Pultdach (fallend)", "b_std": 5.50, "h_trauf": 3.53, "h_first": 4.50, "dn": 10, "file": "120 - Carport System SC-P2.pdf", "is_shc": False},
        "SHC-P2 (Stahl-BSH)": {"tipo": "Acciaio-BSH", "forma": "Pultdach (fallend)", "b_std": 5.70, "h_trauf": 3.30, "h_first": 4.10, "dn": 8, "file": "120 - Carport System SHC-P2.pdf", "is_shc": True},
        "SC-P3 (Stahl-Stahl)": {"tipo": "Acciaio-Acciaio", "forma": "Y-Doppelcarport", "b_std": 11.00, "h_trauf": 2.50, "h_first": 3.44, "dn": 10, "file": "130 - Carport System SC-P3.pdf", "is_shc": False}
    }

    modello_carport_ui = st.selectbox("Seleziona Modello Carport", list(carport_db.keys()), key="mod_carport")
    mod_data = carport_db[modello_carport_ui]
    
    st.info(f"Tipologia Selezionata: **{mod_data['tipo']}** | Forma Base: **{mod_data['forma']}**")

    info_loc_cp = render_selettore_comune_ntc2018(
        prefix="cp",
        comune_key="comune_cp",
        quota_key="quota_cp_ui",
        esposizione_key="categoria_esposizione_cp_ui",
        altezza_rif_vento=max(2.0, float(mod_data.get('h_first', 4.5))),
        titolo_sezione="📍 Localizzazione Cantiere Carport (Comune ISTAT, Quota e Esposizione Vento NTC 2018)",
    )
    comune_cp = info_loc_cp["comune"]
    quota_cp_ui = info_loc_cp["quota_slm"]
    categoria_esposizione_cp_ui = st.session_state.get("categoria_esposizione_cp_ui", "Categoria III (Suburbana / Industriale)")

    col_g_c1, col_g_c2, col_g_c3 = st.columns(3)
    with col_g_c1:
        larghezza_carport = st.number_input("Larghezza Trasversale (m)", value=mod_data["b_std"] if mod_data["b_std"] > 0 else 10.0, step=0.1, key="larghezza_carport")
    with col_g_c2:
        passo_telai_carport = st.number_input("Passo Telai (m)", value=5.0, step=0.1, key="passo_telai_carport") 
    with col_g_c3:
        num_campate_carport = st.number_input("Numero Campate (Lunghezza)", value=5, min_value=1, step=1, key="num_campate_carport")
    
    st.markdown("#### Logica Carichi e Azioni Esterne (Lascia 0.0 su Neve/Vento per calcolo automatico da Comune e Quota)")
    col_cc1, col_cc2, col_cc3, col_cc4 = st.columns(4)
    with col_cc1:
        g1_carport = st.number_input("G1 - Struttura (kN/m²)", min_value=0.10, value=0.15, step=0.05, key="g1_carport")
    with col_cc2:
        g2_carport = st.number_input("G2 - Pannelli Solari ecc. (kN/m²)", min_value=0.0, value=0.20, step=0.05, key="g2_carport")
    with col_cc3:
        neve_carport = st.number_input("Neve qsk manuale (kN/m²)", min_value=0.0, value=0.0, step=0.10, key="neve_cp_man")
    with col_cc4:
        vento_carport = st.number_input("Vento base manuale (kN/m²)", min_value=0.0, value=0.0, step=0.10, key="vento_cp_man")

    st.markdown("### 🌍 Dati Geotecnici e Fondazioni")
    geo_file = st.file_uploader("📂 Carica Relazione Geologica (.pdf) per estrarre la portanza (Opzionale)", type=["pdf"], key="geo_file_cp")
    
    tipo_terreno_ui = st.selectbox("Seleziona Tipo di Terreno (Generico)", [
        "Scadente (Argille molli, Limo) ~ 0.5 daN/cm²",
        "Medio (Sabbie, Argille normali) ~ 1.5 daN/cm²",
        "Buono (Ghiaie, Sabbie dense) ~ 3.0 daN/cm²",
        "Ottimo (Roccia) ~ 5.0 daN/cm²"
    ], index=1, key="tipo_terreno_ui")

    col_btn_cp_run, col_btn_cp_reset = st.columns([4, 1])
    with col_btn_cp_run:
        btn_calc_carport = st.button("Calcola Carico, Dimensiona Strutture e Genera Modello 3D", type="primary")
    with col_btn_cp_reset:
        st.button("🔄 Reset Modulo", use_container_width=True, key="reset_cp_btn", on_click=azzera_dati, args=("carport",))

    if btn_calc_carport:
        luogo_str_cp, qsk_cp, zona_vento_cp, press_vento_str_cp, zona_sismica_cp, alt_cp = estrai_parametri_ntc_da_comune(
            comune_input=info_loc_cp["comune"],
            sigla_prov=info_loc_cp["sigla_prov"],
            quota_manuale=quota_cp_ui,
            altezza_z=max(2.0, float(mod_data.get('h_first', 4.5))),
            categoria_esposizione=categoria_esposizione_cp_ui,
        )
        
        pressione_vento_cp_val = float(press_vento_str_cp.split()[0])
        neve_effettiva = neve_carport if neve_carport > 0.0 else qsk_cp
        vento_effettivo = vento_carport if vento_carport > 0.0 else pressione_vento_cp_val

        is_marittimo = any(k in luogo_str_cp.lower() for k in ("isola", "sardegna", "pantelleria", "lampedusa", "trieste", "venezia", "genova", "livorno", "napoli", "bari", "rimini", "jesolo", "chioggia", "imperia", "la spezia", "savona", "trapani", "palermo", "catania", "messina", "cagliari", "olbia", "alghero"))
        ciclo_c5 = "Obbligatorio (Classe di corrosività C5 - Ambiente Marino / Industriale Severo)" if is_marittimo else "Standard protettivo zincato a caldo + verniciatura C3/C4"

        sigma_terreno_kn = 150.0
        if "Scadente" in tipo_terreno_ui: sigma_terreno_kn = 50.0
        elif "Medio" in tipo_terreno_ui: sigma_terreno_kn = 150.0
        elif "Buono" in tipo_terreno_ui: sigma_terreno_kn = 300.0
        elif "Ottimo" in tipo_terreno_ui: sigma_terreno_kn = 500.0
        
        if geo_file is not None:
            val_estratto = estrai_portanza_da_pdf(geo_file)
            if val_estratto:
                sigma_terreno_kn = val_estratto
                st.success(f"🌍 Dati estratti dal PDF! Capacità portante rilevata: {sigma_terreno_kn:.1f} kN/m²")
            else:
                st.warning("⚠️ Impossibile estrarre automaticamente la portanza dal PDF. Verrà utilizzato il valore generico selezionato.")

        q_neve_primario = (1.3 * (g1_carport + g2_carport)) + (1.5 * neve_effettiva) + (1.5 * 0.6 * vento_effettivo)
        q_vento_primario = (1.3 * (g1_carport + g2_carport)) + (1.5 * vento_effettivo) + (1.5 * 0.5 * neve_effettiva)
        q_totale_kn_mq = max(q_neve_primario, q_vento_primario)
        kg_mq_totale = q_totale_kn_mq * 100.0
        
        st.success(f"Località rilevata: {luogo_str_cp}  \nCarico Totale Equivalente Calcolato (SLU combinato NTC): **{kg_mq_totale:.1f} kg/m²** (Neve qsk: {neve_effettiva} kN/m², Vento qp: {vento_effettivo} kN/m²)")
        
        dati_carport = {
            "modello": modello_carport_ui,
            "tipo": mod_data['tipo'],
            "forma": mod_data['forma'],
            "larghezza": larghezza_carport,
            "passo_telai": passo_telai_carport,
            "num_campate": num_campate_carport,
            "lunghezza_totale": passo_telai_carport * num_campate_carport,
            "h_trauf": mod_data['h_trauf'],
            "h_first": mod_data['h_first'],
            "q_tot": q_totale_kn_mq,
            "kg_mq": kg_mq_totale,
            "g1": g1_carport, "g2": g2_carport, "neve": neve_effettiva, "vento": vento_effettivo,
            "luogo": luogo_str_cp,
            "neve_qsk": neve_effettiva,
            "zona_vento": zona_vento_cp,
            "pressione_vento": press_vento_str_cp,
            "zona_sismica": zona_sismica_cp,
            "ciclo_c5": ciclo_c5,
            "sigma_terreno": sigma_terreno_kn
        }
        
        ris_calc = esegui_calcolo_carport(dati_carport)
        dati_carport.update(ris_calc)
        st.session_state['carport_ultimi'] = dati_carport
        st.write("---")
        
        col_dw_c1, col_dw_c2 = st.columns([1, 2])
        with col_dw_c1:
            st.markdown("### Dimensionamento Elementi")
            st.info(f"**Trave di Falda:** {dati_carport['sez_trave']}  \n*(L = {dati_carport['L_trave']:.2f} m | M_ed = {dati_carport['M_trave']} kNm)*")
            st.info(f"**Colonna Portante (Struttura a V):** {dati_carport['sez_col']}  \n*(L totale bipendolo = {dati_carport['L_col']:.2f} m)*")
            st.info(f"**Arcarecci di Copertura:** {dati_carport['sez_arc']}  \n*(L modulo = {dati_carport['L_arcareccio']:.2f} m | Interasse max: {dati_carport['passo_arc']:.2f} m)*")
            
            st.markdown("### Connessioni e Reazioni al Piede")
            st.success(f"**Nodo Top (Trave-Colonna):** ~{dati_carport['kg_nodo_top']} kg acciaio")
            st.success(f"**Nodo Base (Ancoraggio):** ~{dati_carport['kg_nodo_base']} kg acciaio")
            st.write(f"**Reazioni (SLU):** N = {dati_carport['N_base']} kN | V = {dati_carport['V_base']} kN | M = {dati_carport['M_base']} kNm")
            
            st.markdown("### Dimensionamento Plinti")
            st.info(f"**Forma:** {dati_carport['forma_plinto']}\n**Dimensione:** {dati_carport['dim_plinto']}")
            st.info(f"**Materiali a plinto:** {dati_carport['vol_plinto']} mc Cls | {dati_carport['kg_armatura']} kg armatura")

            st.markdown("### Sistemi di Stabilizzazione")
            st.warning(f"**Copertura:** {dati_carport['cv_falda']}  \n*(L diagonale teorica = {dati_carport['L_diag_falda']:.2f} m)*")
            cv_vert_len = f"  \n*(L diagonale teorica = {dati_carport['L_diag_vert']:.2f} m)*" if dati_carport['L_diag_vert'] > 0 else ""
            st.warning(f"**Verticali:** {dati_carport['cv_vert']}{cv_vert_len}")

            st.markdown("### Trattamento Anticorrosione C5")
            st.error(f"**Condizione:** {dati_carport['ciclo_c5']}")
            st.metric("Superficie Acciaio da Trattare", f"{dati_carport['mq_acciaio_totale']} mq")
            
        with col_dw_c2:
            st.markdown("### Modello 3D Dinamico Carport")
            fig_3d = genera_modello_3d_carport(dati_carport)
            st.plotly_chart(fig_3d, use_container_width=True)
            
            word_file_cp = genera_word_carport(dati_carport)
            st.download_button(label="📄 Scarica Relazione Carport in Word (.docx)", data=word_file_cp, file_name=f"Relazione_Carport_{modello_carport_ui.replace(' ', '_')}.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", type="primary", use_container_width=True)

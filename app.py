import streamlit as st
import pandas as pd
from datetime import datetime, timedelta
import random
import os
import io
import hashlib
from sqlalchemy import create_engine, text, event
from sqlalchemy.pool import NullPool
from passlib.context import CryptContext
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

TABLES_EXPORT_BDD = [
    ("Eleves", "SELECT * FROM eleves ORDER BY annexe, classe, nom, prenom"),
    ("Historique_Inscriptions", "SELECT * FROM historique_inscriptions ORDER BY id DESC"),
    ("Notes", "SELECT * FROM notes ORDER BY annee_scolaire DESC, periode, classe, matiere, matricule"),
    ("Matieres", "SELECT * FROM matieres ORDER BY classe, nom_matiere"),
    ("Paiements", "SELECT * FROM paiements ORDER BY id DESC"),
    ("Tarifs", "SELECT * FROM config_tarifs ORDER BY cle"),
    ("Comptes", "SELECT id, username, nom_affichage, role, annexe_autorisee FROM comptes_utilisateurs ORDER BY id"),
    ("Journal_Connexions", "SELECT id, username, ip, success, date_attempt FROM login_attempts ORDER BY id DESC LIMIT 500"),
]

def generer_excel_base_complete(annee_ref: str = "") -> bytes:
    """Exporte l'intégralité des tables de la base dans un classeur Excel (.xlsx) multi-feuilles."""
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        feuilles_ecrites = 0
        for sheet_name, query_sql in TABLES_EXPORT_BDD:
            safe_name = sheet_name[:31]
            try:
                df_tbl = run_query(query_sql)
            except Exception:
                df_tbl = pd.DataFrame()
            if df_tbl.empty:
                df_tbl = pd.DataFrame({"Information": ["Aucune donnée enregistrée"]})
            df_tbl.to_excel(writer, sheet_name=safe_name, index=False)
            feuilles_ecrites += 1

            ws = writer.sheets[safe_name]
            ws.freeze_panes = "A2"
            header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
            header_font = Font(color="FFFFFF", bold=True)
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")

            for col_cells in ws.columns:
                col_letter = col_cells[0].column_letter
                max_len = max((len(str(c.value or "")) for c in col_cells), default=10)
                ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 45)

        if feuilles_ecrites == 0:
            pd.DataFrame({"Message": ["Base vide"]}).to_excel(writer, sheet_name="Resume", index=False)

    output.seek(0)
    return output.getvalue()


# ==============================================================================
# CONFIGURATION DE LA PAGE
# ==============================================================================
st.set_page_config(
    page_title="Gestion Scolaire Multi-Annexes - École Hombori",
    page_icon="🏫",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ==============================================================================
# CONFIGURATION MULTI-ANNEXES, CYCLES, PASSAGE DE CLASSE & ÉVALUATIONS
# ==============================================================================
ANNEXES = ["Kalaban Coura", "Sirakoro", "Badialan"]
CODES_ANNEXES = {"Kalaban Coura": "KC", "Sirakoro": "SIR", "Badialan": "BAD"}

CYCLES_CLASSES = {
    "Maternelle": ["Crèche", "Petite Section", "Moyenne Section", "Grande Section"],
    "Primaire": ["1ère Année", "2ème Année", "3ème Année", "4ème Année", "5ème Année", "6ème Année"],
    "Fondamental": ["7ème Année", "8ème Année", "9ème Année"],
}

CODES_CLASSES = {
    "Crèche": "CRE", "Petite Section": "PS", "Moyenne Section": "MS", "Grande Section": "GS",
    "1ère Année": "1A", "2ème Année": "2A", "3ème Année": "3A",
    "4ème Année": "4A", "5ème Année": "5A", "6ème Année": "6A",
    "7ème Année": "7A", "8ème Année": "8A", "9ème Année": "9A",
}

TOUTES_CLASSES = [c for liste in CYCLES_CLASSES.values() for c in liste]
CLASSE_TO_CYCLE = {c: cyc for cyc, classes in CYCLES_CLASSES.items() for c in classes}

PROGRESSION_CLASSE = {
    "Crèche": "Petite Section", "Petite Section": "Moyenne Section",
    "Moyenne Section": "Grande Section", "Grande Section": "1ère Année",
    "1ère Année": "2ème Année", "2ème Année": "3ème Année",
    "3ème Année": "4ème Année", "4ème Année": "5ème Année",
    "5ème Année": "6ème Année", "6ème Année": "7ème Année",
    "7ème Année": "8ème Année", "8ème Année": "9ème Année",
    "9ème Année": "Diplômé (Fin du Fondamental)",
}

ANNEES_SCOLAIRES = ["2024-2025", "2025-2026", "2026-2027",
                    "2027-2028", "2028-2029", "2029-2030", "2030-2031"]

MOIS_SCOLAIRES = ["Octobre", "Novembre", "Décembre", "Janvier",
                  "Février", "Mars", "Avril", "Mai", "Juin"]
PERIODES_MENSUELLES = MOIS_SCOLAIRES
PERIODES_TRIMESTRIELLES = ["1er Trimestre", "2ème Trimestre", "3ème Trimestre"]

def get_bareme_cycle(cycle):
    return 20.0 if cycle == "Fondamental" else 10.0

def get_seuil_reussite(cycle):
    return 10.0 if cycle == "Fondamental" else 5.0

def get_periodes_par_cycle(cycle):
    return PERIODES_TRIMESTRIELLES if cycle == "Fondamental" else PERIODES_MENSUELLES

def get_type_evaluation(cycle):
    return "Trimestre" if cycle == "Fondamental" else "Composition Mensuelle"

TARIFS_MENSUELS_DEFAUT = {
    "Crèche": 15000, "Petite Section": 15000, "Moyenne Section": 15000, "Grande Section": 15000,
    "1ère Année": 20000, "2ème Année": 20000, "3ème Année": 20000,
    "4ème Année": 22500, "5ème Année": 22500, "6ème Année": 25000,
    "7ème Année": 30000, "8ème Année": 30000, "9ème Année": 35000,
}
FRAIS_ANNUELS_DEFAUT = {"Outils scolaires": 15000, "Frais de tenue": 10000, "Frais de badge": 2500}

# ==============================================================================
# SÉCURITÉ — HACHAGE BCRYPT, RATE LIMITING, EXPIRATION DE SESSION
# ==============================================================================
pwd_context = CryptContext(schemes=["bcrypt"], deprecated="auto")

MAX_LOGIN_ATTEMPTS = 5
LOGIN_WINDOW_MINUTES = 15
SESSION_TIMEOUT_HOURS = 2
MIN_PASSWORD_LENGTH = 12
PURGE_ATTEMPTS_DAYS = 30

def hash_password(pwd: str) -> str:
    return pwd_context.hash(pwd.strip()[:72])

def verify_password(pwd_clair: str, hash_stocke: str) -> bool:
    if not pwd_clair or not hash_stocke:
        return False
    try:
        return pwd_context.verify(pwd_clair.strip()[:72], hash_stocke)
    except Exception:
        return False

def _is_sha256_hash(h: str) -> bool:
    if not h or len(h) != 64:
        return False
    try:
        int(h, 16)
        return True
    except (ValueError, TypeError):
        return False

COMPTES_CONFIG = [
    {"username": "direction", "nom_affichage": "Direction Générale — École Hombori",
     "role": "direction", "annexe_autorisee": None, "env_var": "PWD_DIRECTION"},
    {"username": "kalaban", "nom_affichage": "Secrétariat Annexe — Kalaban Coura",
     "role": "annexe", "annexe_autorisee": "Kalaban Coura", "env_var": "PWD_KALABAN"},
    {"username": "sirakoro", "nom_affichage": "Secrétariat Annexe — Sirakoro",
     "role": "annexe", "annexe_autorisee": "Sirakoro", "env_var": "PWD_SIRAKORO"},
    {"username": "badialan", "nom_affichage": "Secrétariat Annexe — Badialan",
     "role": "annexe", "annexe_autorisee": "Badialan", "env_var": "PWD_BADIALAN"},
]

# ==============================================================================
# CONNEXION BASE DE DONNÉES (POSTGRESQL CLOUD OU SQLITE WAL)
# ==============================================================================
@st.cache_resource
def get_engine():
    db_url = None
    try:
        if "DATABASE_URL" in st.secrets:
            db_url = st.secrets["DATABASE_URL"]
    except Exception:
        pass
    if not db_url:
        db_url = os.environ.get("DATABASE_URL", "sqlite:///ecole_hombori_multiannexes.db")
    if db_url.startswith("postgres://"):
        db_url = db_url.replace("postgres://", "postgresql://", 1)

    if db_url.startswith("sqlite"):
        eng = create_engine(db_url, connect_args={"timeout": 30, "check_same_thread": False}, poolclass=NullPool)
        @event.listens_for(eng, "connect")
        def set_sqlite_pragma(dbapi_connection, connection_record):
            cur = dbapi_connection.cursor()
            cur.execute("PRAGMA journal_mode=WAL;")
            cur.execute("PRAGMA synchronous=NORMAL;")
            cur.execute("PRAGMA busy_timeout=30000;")
            cur.close()
    else:
        eng = create_engine(db_url, pool_size=10, max_overflow=20, pool_pre_ping=True)
    return eng

engine = get_engine()

def run_query(sql, params=None):
    with engine.connect() as conn:
        return pd.read_sql_query(text(sql), conn, params=params or {})

def execute_sql(sql, params=None):
    with engine.begin() as conn:
        conn.execute(text(sql), params or {})

# ==============================================================================
# FONCTIONS DE SÉCURITÉ (dépendent de run_query / execute_sql)
# ==============================================================================
def verify_with_migration(username: str, pwd_clair: str) -> bool:
    df = run_query("SELECT password_hash FROM comptes_utilisateurs WHERE LOWER(username) = :u",
                   {"u": username.strip().lower()})
    if df.empty:
        return False
    stored = str(df["password_hash"].iloc[0])
    if _is_sha256_hash(stored):
        if hashlib.sha256(pwd_clair.strip().encode("utf-8")).hexdigest() == stored:
            execute_sql("UPDATE comptes_utilisateurs SET password_hash = :ph WHERE LOWER(username) = :u",
                        {"ph": hash_password(pwd_clair), "u": username.strip().lower()})
            return True
        return False
    return verify_password(pwd_clair, stored)

def get_client_ip() -> str:
    try:
        h = st.context.headers
        if h:
            xff = h.get("X-Forwarded-For") or h.get("x-forwarded-for")
            if xff:
                return xff.split(",")[0].strip()
            return h.get("Remote-Addr") or h.get("remote-addr") or "inconnu"
    except Exception:
        pass
    return "inconnu"

def enregistrer_tentative(username: str, success: bool):
    execute_sql("""INSERT INTO login_attempts (username, ip, success, date_attempt)
                   VALUES (:u, :ip, :s, :d)""",
                {"u": username.strip().lower(), "ip": get_client_ip(),
                 "s": 1 if success else 0,
                 "d": datetime.now().strftime("%Y-%m-%d %H:%M:%S")})

def compter_echecs_recents(username: str) -> int:
    limite = (datetime.now() - timedelta(minutes=LOGIN_WINDOW_MINUTES)).strftime("%Y-%m-%d %H:%M:%S")
    df = run_query("""SELECT COUNT(*) AS n FROM login_attempts
                      WHERE LOWER(username) = :u AND success = 0 AND date_attempt > :lim""",
                   {"u": username.strip().lower(), "lim": limite})
    return int(df["n"].iloc[0]) if not df.empty else 0

def purger_vieilles_tentatives():
    execute_sql("DELETE FROM login_attempts WHERE date_attempt < :d",
                {"d": (datetime.now() - timedelta(days=PURGE_ATTEMPTS_DAYS)).strftime("%Y-%m-%d %H:%M:%S")})

def session_expiree() -> bool:
    if not st.session_state.get("user_session"):
        return False
    last_seen = st.session_state.user_session.get("last_seen")
    if not last_seen:
        return False
    try:
        return (datetime.now() - datetime.fromisoformat(last_seen)).total_seconds() > SESSION_TIMEOUT_HOURS * 3600
    except Exception:
        return True

def touch_session():
    if st.session_state.get("user_session"):
        st.session_state.user_session["last_seen"] = datetime.now().isoformat()

# ==============================================================================
# INITIALISATION DU SCHÉMA
# ==============================================================================
def init_db():
    is_pg = engine.dialect.name == "postgresql"
    pk_def = "SERIAL PRIMARY KEY" if is_pg else "INTEGER PRIMARY KEY AUTOINCREMENT"

    with engine.begin() as conn:
        conn.execute(text(f"""
            CREATE TABLE IF NOT EXISTS comptes_utilisateurs (
                id {pk_def}, username TEXT UNIQUE NOT NULL, nom_affichage TEXT NOT NULL,
                role TEXT NOT NULL, annexe_autorisee TEXT, password_hash TEXT NOT NULL
            )"""))

        conn.execute(text(f"""
            CREATE TABLE IF NOT EXISTS login_attempts (
                id {pk_def}, username TEXT NOT NULL, ip TEXT,
                success INTEGER NOT NULL DEFAULT 0, date_attempt TEXT NOT NULL
            )"""))

        conn.execute(text(f"""
            CREATE TABLE IF NOT EXISTS eleves (
                id {pk_def}, matricule TEXT UNIQUE NOT NULL, annexe TEXT NOT NULL,
                nom TEXT NOT NULL, prenom TEXT NOT NULL, sexe TEXT NOT NULL,
                date_naissance TEXT, cycle TEXT NOT NULL, classe TEXT NOT NULL,
                annee_scolaire TEXT NOT NULL, tuteur TEXT, telephone_tuteur TEXT, date_inscription TEXT
            )"""))

        conn.execute(text(f"""
            CREATE TABLE IF NOT EXISTS historique_inscriptions (
                id {pk_def}, matricule TEXT NOT NULL, annee_scolaire TEXT NOT NULL,
                annexe TEXT NOT NULL, cycle TEXT NOT NULL, classe TEXT NOT NULL,
                statut_passage TEXT NOT NULL, operateur TEXT, date_action TEXT NOT NULL,
                UNIQUE(matricule, annee_scolaire)
            )"""))

        conn.execute(text(f"""
            CREATE TABLE IF NOT EXISTS matieres (
                id {pk_def}, classe TEXT NOT NULL, nom_matiere TEXT NOT NULL,
                coefficient REAL DEFAULT 1.0,
                coef_devoir REAL DEFAULT 1.0,
                coef_composition REAL DEFAULT 2.0,
                UNIQUE(classe, nom_matiere)
            )"""))
        try:
            conn.execute(text("ALTER TABLE matieres ADD COLUMN coef_devoir REAL DEFAULT 1.0"))
        except Exception:
            pass
        try:
            conn.execute(text("ALTER TABLE matieres ADD COLUMN coef_composition REAL DEFAULT 2.0"))
        except Exception:
            pass

        conn.execute(text(f"""
            CREATE TABLE IF NOT EXISTS notes (
                id {pk_def}, matricule TEXT NOT NULL, annexe TEXT NOT NULL,
                cycle TEXT NOT NULL, classe TEXT NOT NULL,
                annee_scolaire TEXT NOT NULL DEFAULT '2026-2027',
                type_evaluation TEXT NOT NULL, periode TEXT NOT NULL, matiere TEXT NOT NULL,
                type_note TEXT NOT NULL DEFAULT 'Composition',
                note_valeur REAL DEFAULT 0.0,
                note_devoir REAL DEFAULT 0.0, note_composition REAL DEFAULT 0.0,
                moyenne_matiere REAL DEFAULT 0.0, operateur TEXT,
                UNIQUE(matricule, annee_scolaire, periode, matiere)
            )"""))
        try:
            conn.execute(text("ALTER TABLE notes ADD COLUMN type_note TEXT NOT NULL DEFAULT 'Composition'"))
        except Exception:
            pass
        try:
            conn.execute(text("ALTER TABLE notes ADD COLUMN note_valeur REAL DEFAULT 0.0"))
        except Exception:
            pass

        conn.execute(text(f"""
            CREATE TABLE IF NOT EXISTS paiements (
                id {pk_def}, numero_recu TEXT UNIQUE NOT NULL, matricule TEXT NOT NULL,
                annexe TEXT NOT NULL, annee_scolaire TEXT NOT NULL,
                type_frais TEXT NOT NULL, periode TEXT NOT NULL,
                montant_du REAL NOT NULL, montant_paye REAL NOT NULL,
                mode_paiement TEXT, operateur TEXT, date_paiement TEXT NOT NULL
            )"""))

        conn.execute(text("""
            CREATE TABLE IF NOT EXISTS config_tarifs (
                cle TEXT PRIMARY KEY, valeur REAL NOT NULL
            )"""))

        for cpt in COMPTES_CONFIG:
            mdp_secret = None
            try:
                if "PASSWORDS" in st.secrets and cpt["username"] in st.secrets["PASSWORDS"]:
                    mdp_secret = str(st.secrets["PASSWORDS"][cpt["username"]]).strip()
            except Exception:
                pass
            mdp_final = mdp_secret or os.environ.get(cpt["env_var"], "").strip()
            if mdp_final:
                conn.execute(text("""INSERT INTO comptes_utilisateurs
                    (username, nom_affichage, role, annexe_autorisee, password_hash)
                    VALUES (:u, :nom, :role, :ann, :ph)
                    ON CONFLICT (username) DO NOTHING"""),
                    {"u": cpt["username"], "nom": cpt["nom_affichage"],
                     "role": cpt["role"], "ann": cpt["annexe_autorisee"],
                     "ph": hash_password(mdp_final)})

        for classe, montant in TARIFS_MENSUELS_DEFAUT.items():
            conn.execute(text("""INSERT INTO config_tarifs (cle, valeur) VALUES (:cle, :val)
                ON CONFLICT (cle) DO NOTHING"""),
                {"cle": f"MENSUALITE_{classe}", "val": montant})
        for frais, montant in FRAIS_ANNUELS_DEFAUT.items():
            conn.execute(text("""INSERT INTO config_tarifs (cle, valeur) VALUES (:cle, :val)
                ON CONFLICT (cle) DO NOTHING"""),
                {"cle": f"ANNUEL_{frais}", "val": montant})

def get_tarif(cle):
    df = run_query("SELECT valeur FROM config_tarifs WHERE cle = :cle", {"cle": cle})
    return float(df["valeur"].iloc[0]) if not df.empty else 0.0

def generer_matricule(conn, annee_scolaire, annexe, classe):
    """Génère un matricule dans la transaction en cours (retry-safe)."""
    annee_ref = annee_scolaire.split("-")[0].strip()
    prefixe = f"{annee_ref}-HOM-{CODES_ANNEXES.get(annexe, 'AN')}-{CODES_CLASSES.get(classe, 'CL')}-"
    rows = conn.execute(text("SELECT matricule FROM eleves WHERE matricule LIKE :p"),
                        {"p": f"{prefixe}%"}).fetchall()
    max_num = 0
    for r in rows:
        try:
            num = int(str(r[0]).split("-")[-1])
            if num > max_num:
                max_num = num
        except ValueError:
            pass
    return f"{prefixe}{max_num + 1:03d}"

def generer_numero_recu(annexe):
    code_ann = CODES_ANNEXES.get(annexe, "AN")
    ts = datetime.now().strftime("%Y%m%d-%H%M%S")
    return f"REC-HOM-{code_ann}-{ts}-{random.randint(10, 99)}"

init_db()
try:
    purger_vieilles_tentatives()
except Exception:
    pass

# ==============================================================================
# ÉCRAN DE CONNEXION SÉCURISÉ
# ==============================================================================
if "user_session" not in st.session_state:
    st.session_state.user_session = None

if st.session_state.user_session and session_expiree():
    st.session_state.user_session = None
    st.warning("⏱️ Session expirée après inactivité. Reconnectez-vous.")

if st.session_state.user_session:
    touch_session()

if st.session_state.user_session is None:
    st.title("🏫 Connexion — École Hombori")
    st.caption("Accès sécurisé multi-annexes : Kalaban Coura • Sirakoro • Badialan • Direction Générale")

    col_l1, col_l2 = st.columns([1.2, 1])
    with col_l1:
        with st.form("login_form"):
            st.subheader("Authentification")
            identifiant = st.text_input("Identifiant")
            mot_de_passe = st.text_input("Mot de passe", type="password")
            valider_login = st.form_submit_button("🔐 Se connecter")

            if valider_login:
                u_clean = identifiant.strip().lower()
                nb_echecs = compter_echecs_recents(u_clean)

                if nb_echecs >= MAX_LOGIN_ATTEMPTS:
                    st.error(f"⛔ Trop de tentatives échouées. Réessayez dans {LOGIN_WINDOW_MINUTES} minutes.")
                    enregistrer_tentative(u_clean, False)
                elif verify_with_migration(u_clean, mot_de_passe):
                    enregistrer_tentative(u_clean, True)
                    df_u = run_query("SELECT * FROM comptes_utilisateurs WHERE LOWER(username) = :u",
                                     {"u": u_clean})
                    if not df_u.empty:
                        row_u = df_u.iloc[0]
                        st.session_state.user_session = {
                            "username": row_u["username"],
                            "nom_affichage": row_u["nom_affichage"],
                            "role": row_u["role"],
                            "annexe_autorisee": row_u["annexe_autorisee"],
                            "last_seen": datetime.now().isoformat(),
                        }
                        st.rerun()
                else:
                    enregistrer_tentative(u_clean, False)
                    reste = MAX_LOGIN_ATTEMPTS - nb_echecs - 1
                    if 0 < reste <= 2:
                        st.error(f"Identifiant ou mot de passe incorrect. ⚠️ {reste} tentative(s) restante(s).")
                    else:
                        st.error("Identifiant ou mot de passe incorrect.")

    with col_l2:
        st.info(
            "**Accès réservé au personnel autorisé :**\n\n"
            "- **Direction Générale** : vue consolidée des annexes, tarifs et comptes.\n"
            "- **Secrétariats d'Annexes** : accès limité à l'annexe assignée.\n\n"
            "**Sécurité :**\n"
            "- Mots de passe hashés avec bcrypt\n"
            f"- Verrouillage après {MAX_LOGIN_ATTEMPTS} échecs / {LOGIN_WINDOW_MINUTES} min\n"
            f"- Expiration de session après {SESSION_TIMEOUT_HOURS}h d'inactivité"
        )
    st.stop()

# ==============================================================================
# SESSION ACTIVE
# ==============================================================================
user_info = st.session_state.user_session
is_direction = (user_info["role"] == "direction")
annexe_verrouillee = user_info["annexe_autorisee"]
poste_agent = user_info["nom_affichage"]

st.sidebar.title("🏫 ÉCOLE HOMBORI")
st.sidebar.markdown(f"👤 **{poste_agent}**")
if st.sidebar.button("🚪 Se déconnecter"):
    st.session_state.user_session = None
    st.rerun()

st.sidebar.divider()
annee_active = st.sidebar.selectbox("📅 Année Scolaire :", ANNEES_SCOLAIRES, index=2)

if is_direction:
    filtre_annexe_global = st.sidebar.selectbox("📍 Périmètre d'affichage :",
                                                ["Toutes les annexes"] + ANNEXES, index=0)
else:
    filtre_annexe_global = annexe_verrouillee
    st.sidebar.success(f"📍 Annexe verrouillée : **{annexe_verrouillee}**")

moteur_nom = "PostgreSQL Cloud" if engine.dialect.name == "postgresql" else "SQLite WAL"
st.sidebar.info(f"⚡ Base : {moteur_nom}")

menus_disponibles = [
    "📊 Tableau de Bord Multi-Annexes",
    "📝 Inscription, Réinscription & Élèves",
    "📚 Saisie des Notes (Sur 10 / Sur 20)",
    "🎓 Bulletin de Notes (Imprimable)",
    "💳 Paiements & Reçus (Imprimables)",
]
if is_direction:
    menus_disponibles.append("⚙️ Paramètres, Comptes & Sauvegarde")

menu = st.sidebar.radio("Navigation", menus_disponibles)

# ==============================================================================
# 1. TABLEAU DE BORD
# ==============================================================================
if menu == "📊 Tableau de Bord Multi-Annexes":
    st.title("📊 Tableau de Bord — École Hombori")
    col_t1, col_t2, col_t3 = st.columns([2.4, 0.9, 1.3])
    col_t1.markdown(f"**Année :** `{annee_active}` | **Périmètre :** `{filtre_annexe_global}` | **Compte :** `{poste_agent}`")
    if col_t2.button("🔄 Actualiser"):
        st.rerun()
    if is_direction:
        with col_t3:
            if st.button("📥 Préparer Excel complet (.xlsx)", key="btn_prep_xlsx"):
                st.session_state["export_xlsx_bytes"] = generer_excel_base_complete(annee_active)
            if "export_xlsx_bytes" in st.session_state and st.session_state["export_xlsx_bytes"]:
                nom_fichier_xlsx = f"base_complete_ecole_hombori_{datetime.now():%Y%m%d_%H%M}.xlsx"
                st.download_button(
                    label="⬇️ Télécharger la base (.xlsx)",
                    data=st.session_state["export_xlsx_bytes"],
                    file_name=nom_fichier_xlsx,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="dl_xlsx_bdd"
                )

    df_eleves = run_query("SELECT * FROM eleves")
    df_paiements = run_query("SELECT * FROM paiements WHERE annee_scolaire = :an", {"an": annee_active})
    df_notes = run_query("""
        SELECT n.*, m.coefficient FROM notes n
        LEFT JOIN matieres m ON n.classe = m.classe AND n.matiere = m.nom_matiere
        WHERE n.annee_scolaire = :an""", {"an": annee_active})

    if filtre_annexe_global != "Toutes les annexes":
        df_eleves = df_eleves[df_eleves["annexe"] == filtre_annexe_global]
        df_paiements = df_paiements[df_paiements["annexe"] == filtre_annexe_global]
        df_notes = df_notes[df_notes["annexe"] == filtre_annexe_global]

    if df_eleves.empty:
        st.warning("Aucun élève enregistré dans ce périmètre.")
    else:
        mois_exigibles = st.multiselect("Mois exigibles pour les impayés :",
                                        MOIS_SCOLAIRES, default=["Octobre", "Novembre"])
        total_encaisse = df_paiements["montant_paye"].sum() if not df_paiements.empty else 0.0
        attendu_mensuel = sum(get_tarif(f"MENSUALITE_{el['classe']}") * len(mois_exigibles)
                              for _, el in df_eleves.iterrows())
        nb_total = len(df_eleves)
        tarif_outils = get_tarif("ANNUEL_Outils scolaires")
        tarif_tenue = get_tarif("ANNUEL_Frais de tenue")
        tarif_badge = get_tarif("ANNUEL_Frais de badge")
        attendu_annuel = nb_total * (tarif_outils + tarif_tenue + tarif_badge)
        attendu_global = attendu_mensuel + attendu_annuel
        impayes_globaux = max(0.0, attendu_global - total_encaisse)

        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Effectif Total", f"{nb_total} élèves")
        c2.metric("Total Encaissé", f"{total_encaisse:,.0f} FCFA".replace(",", " "))
        c3.metric("Total Attendu", f"{attendu_global:,.0f} FCFA".replace(",", " "))
        c4.metric("Impayés Globaux", f"{impayes_globaux:,.0f} FCFA".replace(",", " "),
                  delta=f"-{impayes_globaux:,.0f} FCFA", delta_color="inverse")

        # Synthèse par cycle
        st.divider()
        st.subheader("🏫 Synthèse par Cycle")
        cycle_rows = []
        for cyc_nom, cyc_classes in CYCLES_CLASSES.items():
            el_c = df_eleves[df_eleves["cycle"] == cyc_nom]
            mats_c = set(el_c["matricule"].tolist())
            pa_c = df_paiements[df_paiements["matricule"].isin(mats_c)] if not df_paiements.empty else pd.DataFrame()
            no_c = df_notes[df_notes["cycle"] == cyc_nom] if not df_notes.empty else pd.DataFrame()
            moy_str = "—"
            if not no_c.empty:
                no_c = no_c.copy()
                no_c["coef"] = no_c["coefficient"].fillna(1.0)
                no_c["pts"] = no_c["moyenne_matiere"] * no_c["coef"]
                g = no_c.groupby(["periode", "matricule"]).agg(pts=("pts", "sum"), coef=("coef", "sum")).reset_index()
                g["moy"] = g["pts"] / g["coef"]
                moy_str = f"{g['moy'].mean():.2f}"
            cycle_rows.append({
                "Cycle": cyc_nom, "Classes": f"{cyc_classes[0]} à {cyc_classes[-1]}",
                "Effectif": len(el_c), "Garçons": int((el_c["sexe"] == "M").sum()),
                "Filles": int((el_c["sexe"] == "F").sum()),
                "Encaissé (FCFA)": float(pa_c["montant_paye"].sum()) if not pa_c.empty else 0.0,
                "Moyenne": moy_str
            })
        st.dataframe(pd.DataFrame(cycle_rows), use_container_width=True, hide_index=True)

        # Synthèse par annexe (direction uniquement en mode global)
        if is_direction and filtre_annexe_global == "Toutes les annexes":
            st.divider()
            st.subheader("🏢 Synthèse des 3 Annexes")
            comp = []
            for ann in ANNEXES:
                el_a = df_eleves[df_eleves["annexe"] == ann]
                pa_a = df_paiements[df_paiements["annexe"] == ann]
                enc = pa_a["montant_paye"].sum() if not pa_a.empty else 0.0
                att = sum(get_tarif(f"MENSUALITE_{cl}") * len(mois_exigibles) for cl in el_a["classe"]) + \
                      len(el_a) * (tarif_outils + tarif_tenue + tarif_badge)
                comp.append({"Annexe": ann, "Effectif": len(el_a),
                             "Garçons": int((el_a["sexe"] == "M").sum()),
                             "Filles": int((el_a["sexe"] == "F").sum()),
                             "Encaissé": enc, "Impayés": max(0.0, att - enc)})
            st.dataframe(pd.DataFrame(comp), use_container_width=True, hide_index=True)

        # Effectif par classe
        st.divider()
        st.subheader("👥 Effectif par Classe et Sexe")
        eff = df_eleves.pivot_table(index=["cycle", "classe"], columns="sexe",
                                    values="matricule", aggfunc="count", fill_value=0).reset_index()
        for c in ("M", "F"):
            if c not in eff.columns:
                eff[c] = 0
        eff["Total"] = eff["M"] + eff["F"]
        eff["ordre"] = eff["classe"].apply(lambda x: TOUTES_CLASSES.index(x) if x in TOUTES_CLASSES else 99)
        eff = eff.sort_values("ordre").drop(columns=["ordre"])
        st.dataframe(eff.rename(columns={"cycle": "Cycle", "classe": "Classe", "M": "Garçons", "F": "Filles"}),
                     use_container_width=True, hide_index=True)

        # Moyenne par classe
        st.divider()
        st.subheader("📈 Moyenne par Classe")
        moy_classe_rows = []
        for cl_nom in TOUTES_CLASSES:
            el_cl = df_eleves[df_eleves["classe"] == cl_nom]
            if el_cl.empty:
                continue
            cyc_cl = CLASSE_TO_CYCLE.get(cl_nom, "Primaire")
            bareme_cl = get_bareme_cycle(cyc_cl)
            seuil_cl = get_seuil_reussite(cyc_cl)
            no_cl = df_notes[df_notes["classe"] == cl_nom].copy() if not df_notes.empty else pd.DataFrame()
            if not no_cl.empty:
                no_cl["coef"] = no_cl["coefficient"].fillna(1.0)
                no_cl["pts"] = no_cl["moyenne_matiere"] * no_cl["coef"]
                par_el_per = no_cl.groupby(["periode", "matricule"]).agg(
                    pts=("pts", "sum"), coef=("coef", "sum")
                ).reset_index()
                par_el_per["moy_eleve"] = par_el_per["pts"] / par_el_per["coef"]
                moy_gen_cl = round(float(par_el_per["moy_eleve"].mean()), 2)
                nb_notes_saisies = len(par_el_per)
                taux_reussite = round(
                    float((par_el_per["moy_eleve"] >= seuil_cl).mean() * 100), 1
                )
                moy_str_cl = f"{moy_gen_cl:.2f} / {bareme_cl:.0f}"
                reussite_str = f"{taux_reussite:.1f}%"
            else:
                moy_str_cl = "—"
                reussite_str = "—"
                nb_notes_saisies = 0
            moy_classe_rows.append({
                "Cycle": cyc_cl,
                "Classe": cl_nom,
                "Effectif": len(el_cl),
                "Moyenne Classe": moy_str_cl,
                "Seuil": f"{seuil_cl:.1f}/{bareme_cl:.0f}",
                "Taux Réussite": reussite_str,
                "Bulletins Évalués": nb_notes_saisies,
            })
        if moy_classe_rows:
            st.dataframe(pd.DataFrame(moy_classe_rows), use_container_width=True, hide_index=True)
        else:
            st.info("Aucune note saisie pour calculer les moyennes par classe.")

        # Impayés par élève
        st.divider()
        st.subheader("🚨 Impayés par Élève")
        lignes = []
        for _, el in df_eleves.iterrows():
            p_el = df_paiements[df_paiements["matricule"] == el["matricule"]] if not df_paiements.empty else pd.DataFrame()
            tarif_m = get_tarif(f"MENSUALITE_{el['classe']}")
            du_m = tarif_m * len(mois_exigibles)
            paye_m = p_el[(p_el["type_frais"] == "Mensualité") &
                          (p_el["periode"].isin(mois_exigibles))]["montant_paye"].sum() if not p_el.empty else 0.0
            reste_m = max(0.0, du_m - paye_m)
            paye_out = p_el[p_el["type_frais"] == "Outils scolaires"]["montant_paye"].sum() if not p_el.empty else 0.0
            paye_ten = p_el[p_el["type_frais"] == "Frais de tenue"]["montant_paye"].sum() if not p_el.empty else 0.0
            paye_bad = p_el[p_el["type_frais"] == "Frais de badge"]["montant_paye"].sum() if not p_el.empty else 0.0
            reste_o = max(0.0, tarif_outils - paye_out)
            reste_t = max(0.0, tarif_tenue - paye_ten)
            reste_b = max(0.0, tarif_badge - paye_bad)
            total = reste_m + reste_o + reste_t + reste_b
            if total > 0:
                lignes.append({"Annexe": el["annexe"], "Matricule": el["matricule"],
                               "Élève": f"{el['prenom']} {el['nom']}", "Classe": el["classe"],
                               "Tuteur": el["tuteur"], "Téléphone": el["telephone_tuteur"],
                               "Mensualités": reste_m, "Outils": reste_o, "Tenue": reste_t,
                               "Badge": reste_b, "Total": total})
        if lignes:
            df_imp = pd.DataFrame(lignes)
            filtre = st.selectbox("Filtrer par classe :", ["Toutes"] + TOUTES_CLASSES)
            if filtre != "Toutes":
                df_imp = df_imp[df_imp["Classe"] == filtre]
            st.dataframe(df_imp, use_container_width=True, hide_index=True)
        else:
            st.success("Aucun impayé !")

# ==============================================================================
# 2. INSCRIPTION, RÉINSCRIPTION & REGISTRE
# ==============================================================================
elif menu == "📝 Inscription, Réinscription & Élèves":
    st.title("📝 Inscription, Réinscription & Registre")

    tab1, tab2, tab3 = st.tabs(["➕ Nouvelle Inscription", "🔁 Réinscription Annuelle", "📋 Registre & Historique"])

    with tab1:
        col_c0, col_c1, col_c2 = st.columns(3)
        if is_direction:
            default_idx = ANNEXES.index(filtre_annexe_global) if filtre_annexe_global in ANNEXES else 0
            annexe_choisie = col_c0.selectbox("Annexe *", ANNEXES, index=default_idx)
        else:
            annexe_choisie = annexe_verrouillee
            col_c0.text_input("Annexe *", value=annexe_choisie, disabled=True)
        cycle_choisi = col_c1.selectbox("Cycle *", list(CYCLES_CLASSES.keys()))
        classe_choisie = col_c2.selectbox("Classe *", CYCLES_CLASSES[cycle_choisi])

        st.info(f"🆔 Matricule unique permanent attribué : à générer à la validation (Annexe : {annexe_choisie})")

        with st.form("form_inscription", clear_on_submit=True):
            c1, c2, c3 = st.columns(3)
            nom = c1.text_input("Nom *").upper().strip()
            prenom = c2.text_input("Prénom(s) *").strip()
            sexe = c3.selectbox("Sexe *", ["M", "F"])
            c4, c5, c6 = st.columns(3)
            date_naiss = c4.date_input("Date de naissance", value=datetime(2018, 1, 1))
            tuteur = c5.text_input("Tuteur *")
            tel = c6.text_input("Téléphone Tuteur *")

            submitted = st.form_submit_button("✅ Enregistrer l'inscription")
            if submitted:
                if not nom or not prenom:
                    st.error("Nom et prénom obligatoires.")
                else:
                    from sqlalchemy.exc import IntegrityError
                    MAX_RETRY = 5
                    mat_final = None
                    for essai in range(MAX_RETRY):
                        try:
                            with engine.begin() as conn:
                                mat_final = generer_matricule(conn, annee_active, annexe_choisie, classe_choisie)
                                conn.execute(text("""
                                    INSERT INTO eleves (matricule, annexe, nom, prenom, sexe, date_naissance,
                                                        cycle, classe, annee_scolaire, tuteur, telephone_tuteur, date_inscription)
                                    VALUES (:mat, :ann, :nom, :pre, :sexe, :dn, :cyc, :cl, :an, :tut, :tel, :di)"""),
                                    {"mat": mat_final, "ann": annexe_choisie, "nom": nom, "pre": prenom,
                                     "sexe": sexe, "dn": str(date_naiss), "cyc": cycle_choisi,
                                     "cl": classe_choisie, "an": annee_active, "tut": tuteur,
                                     "tel": tel, "di": datetime.now().strftime("%Y-%m-%d")})
                                conn.execute(text("""
                                    INSERT INTO historique_inscriptions
                                    (matricule, annee_scolaire, annexe, cycle, classe, statut_passage, operateur, date_action)
                                    VALUES (:mat, :an, :ann, :cyc, :cl, 'Nouvelle Inscription', :op, :da)"""),
                                    {"mat": mat_final, "an": annee_active, "ann": annexe_choisie,
                                     "cyc": cycle_choisi, "cl": classe_choisie,
                                     "op": poste_agent, "da": datetime.now().strftime("%Y-%m-%d")})
                            break
                        except IntegrityError:
                            continue
                    if mat_final:
                        st.success(f"✅ **{prenom} {nom}** inscrit sous **{mat_final}**.")
                    else:
                        st.error("Conflit persistant. Réessayez dans un instant.")

    with tab2:
        st.caption("L'élève conserve son matricule unique : seule sa classe (et éventuellement annexe) est mise à jour.")
        sql_r = "SELECT * FROM eleves"
        params_r = {}
        if filtre_annexe_global != "Toutes les annexes":
            sql_r += " WHERE annexe = :ann"
            params_r["ann"] = filtre_annexe_global
        sql_r += " ORDER BY annexe, classe, nom"
        df_reinsc = run_query(sql_r, params_r)

        if df_reinsc.empty:
            st.warning("Aucun élève.")
        else:
            mode = st.radio("Mode :",
                            ["Individuelle", "Groupée (classe entière)"], horizontal=True)
            if mode == "Individuelle":
                opts = {f"{r['matricule']} — {r['prenom']} {r['nom']} ({r['classe']}, {r['annexe']})": r
                        for _, r in df_reinsc.iterrows()}
                choix = st.selectbox("Élève :", list(opts.keys()))
                el = opts[choix]
                mat_r = el["matricule"]
                cl_act = el["classe"]
                cl_sugg = PROGRESSION_CLASSE.get(cl_act, cl_act)
                st.info(f"Classe actuelle : **{cl_act}** → suggérée : **{cl_sugg}**")
                idx_an = min(len(ANNEES_SCOLAIRES) - 1,
                             ANNEES_SCOLAIRES.index(annee_active) + 1) if annee_active in ANNEES_SCOLAIRES else 2
                cr1, cr2, cr3, cr4 = st.columns(4)
                annee_cible = cr1.selectbox("Nouvelle année :", ANNEES_SCOLAIRES, index=idx_an)
                statut = cr2.selectbox("Statut :", ["Admis (Classe Supérieure)", "Redoublant", "Changement Classe"])
                default_cl = TOUTES_CLASSES.index(cl_act) if statut == "Redoublant" and cl_act in TOUTES_CLASSES \
                             else (TOUTES_CLASSES.index(cl_sugg) if cl_sugg in TOUTES_CLASSES else len(TOUTES_CLASSES) - 1)
                nouvelle_cl = cr3.selectbox("Classe d'accueil :", TOUTES_CLASSES, index=default_cl)
                if is_direction:
                    nouvelle_ann = cr4.selectbox("Annexe :", ANNEXES,
                                                  index=ANNEXES.index(el["annexe"]) if el["annexe"] in ANNEXES else 0)
                else:
                    nouvelle_ann = annexe_verrouillee
                    cr4.text_input("Annexe :", value=nouvelle_ann, disabled=True)
                nouveau_cyc = CLASSE_TO_CYCLE.get(nouvelle_cl, el["cycle"])

                if st.button("✅ Confirmer la réinscription"):
                    with engine.begin() as conn:
                        conn.execute(text("""UPDATE eleves SET classe=:cl, cycle=:cyc, annexe=:ann, annee_scolaire=:an
                                             WHERE matricule=:mat"""),
                                     {"cl": nouvelle_cl, "cyc": nouveau_cyc, "ann": nouvelle_ann,
                                      "an": annee_cible, "mat": mat_r})
                        conn.execute(text("""INSERT INTO historique_inscriptions
                            (matricule, annee_scolaire, annexe, cycle, classe, statut_passage, operateur, date_action)
                            VALUES (:mat, :an, :ann, :cyc, :cl, :st, :op, :da)
                            ON CONFLICT (matricule, annee_scolaire) DO UPDATE SET
                                annexe=EXCLUDED.annexe, cycle=EXCLUDED.cycle, classe=EXCLUDED.classe,
                                statut_passage=EXCLUDED.statut_passage, operateur=EXCLUDED.operateur,
                                date_action=EXCLUDED.date_action"""),
                                     {"mat": mat_r, "an": annee_cible, "ann": nouvelle_ann,
                                      "cyc": nouveau_cyc, "cl": nouvelle_cl, "st": statut,
                                      "op": poste_agent, "da": datetime.now().strftime("%Y-%m-%d")})
                    st.success(f"✅ Réinscription effectuée. Matricule **{mat_r}** conservé.")
            else:
                cg1, cg2, cg3 = st.columns(3)
                if is_direction:
                    ann_grp = cg1.selectbox("Annexe :", ANNEXES, key="ag")
                else:
                    ann_grp = annexe_verrouillee
                    cg1.text_input("Annexe :", value=ann_grp, disabled=True)
                cl_src = cg2.selectbox("Classe actuelle :", TOUTES_CLASSES[:-1], key="cs")
                idx_ag = min(len(ANNEES_SCOLAIRES) - 1,
                             ANNEES_SCOLAIRES.index(annee_active) + 1) if annee_active in ANNEES_SCOLAIRES else 2
                annee_grp = cg3.selectbox("Nouvelle année :", ANNEES_SCOLAIRES, index=idx_ag)
                cl_dest = PROGRESSION_CLASSE.get(cl_src)
                cyc_dest = CLASSE_TO_CYCLE.get(cl_dest, "Primaire")
                cand = df_reinsc[(df_reinsc["annexe"] == ann_grp) & (df_reinsc["classe"] == cl_src)]
                st.write(f"**{len(cand)} élève(s)** promus vers **{cl_dest}**.")
                if not cand.empty and st.button(f"🚀 Promouvoir {len(cand)} élèves"):
                    with engine.begin() as conn:
                        for _, r in cand.iterrows():
                            conn.execute(text("UPDATE eleves SET classe=:cl, cycle=:cyc, annee_scolaire=:an WHERE matricule=:mat"),
                                         {"cl": cl_dest, "cyc": cyc_dest, "an": annee_grp, "mat": r["matricule"]})
                            conn.execute(text("""INSERT INTO historique_inscriptions
                                (matricule, annee_scolaire, annexe, cycle, classe, statut_passage, operateur, date_action)
                                VALUES (:mat, :an, :ann, :cyc, :cl, 'Admis (Classe Supérieure)', :op, :da)
                                ON CONFLICT (matricule, annee_scolaire) DO UPDATE SET
                                    annexe=EXCLUDED.annexe, cycle=EXCLUDED.cycle, classe=EXCLUDED.classe,
                                    statut_passage=EXCLUDED.statut_passage, operateur=EXCLUDED.operateur,
                                    date_action=EXCLUDED.date_action"""),
                                         {"mat": r["matricule"], "an": annee_grp, "ann": ann_grp,
                                          "cyc": cyc_dest, "cl": cl_dest, "op": poste_agent,
                                          "da": datetime.now().strftime("%Y-%m-%d")})
                    st.success(f"✅ {len(cand)} élève(s) promus.")

    with tab3:
        df_el = run_query("SELECT * FROM eleves ORDER BY annexe, classe, nom")
        if filtre_annexe_global != "Toutes les annexes":
            df_el = df_el[df_el["annexe"] == filtre_annexe_global]
        fc = st.selectbox("Filtrer par classe :", ["Toutes"] + TOUTES_CLASSES)
        if fc != "Toutes":
            df_el = df_el[df_el["classe"] == fc]
        st.dataframe(df_el, use_container_width=True, hide_index=True)

        if not df_el.empty:
            st.divider()
            st.markdown("**❌ Annuler / Supprimer une inscription erronée (pour la reprendre)**")
            insc_opts = {
                f"{r['matricule']} — {r['prenom']} {r['nom']} ({r['classe']}, {r['annexe']} | {r['annee_scolaire']})": r["matricule"]
                for _, r in df_el.iterrows()
            }
            col_i1, col_i2 = st.columns([3, 1])
            sel_insc_mat = col_i1.selectbox("Inscription à annuler :", list(insc_opts.keys()), key="sel_insc_annul")
            suppr_donnees_liees = st.checkbox(
                "Supprimer également les notes, paiements et historiques liés à ce matricule",
                value=True,
                key="chk_suppr_liees_insc"
            )
            if col_i2.button("❌ Annuler l'inscription", key="btn_annul_insc"):
                mat_a_annul = insc_opts[sel_insc_mat]
                with engine.begin() as conn:
                    if suppr_donnees_liees:
                        conn.execute(text("DELETE FROM notes WHERE matricule = :m"), {"m": mat_a_annul})
                        conn.execute(text("DELETE FROM paiements WHERE matricule = :m"), {"m": mat_a_annul})
                    conn.execute(text("DELETE FROM historique_inscriptions WHERE matricule = :m"), {"m": mat_a_annul})
                    conn.execute(text("DELETE FROM eleves WHERE matricule = :m"), {"m": mat_a_annul})
                st.success(f"Inscription annulée pour le matricule **{mat_a_annul}**. Vous pouvez refaire l'inscription dans « Nouvelle Inscription ».")
                st.rerun()

        st.subheader("📜 Historique des inscriptions")
        df_h = run_query("""
            SELECT h.matricule, e.nom, e.prenom, h.annee_scolaire, h.annexe, h.cycle, h.classe,
                   h.statut_passage, h.operateur, h.date_action
            FROM historique_inscriptions h LEFT JOIN eleves e ON h.matricule = e.matricule
            ORDER BY h.id DESC""")
        if filtre_annexe_global != "Toutes les annexes":
            df_h = df_h[df_h["annexe"] == filtre_annexe_global]
        st.dataframe(df_h, use_container_width=True, hide_index=True)

# ==============================================================================
# 3. SAISIE DES NOTES
# ==============================================================================
elif menu == "📚 Saisie des Notes (Sur 10 / Sur 20)":
    st.title("📚 Saisie des Notes")
    tab_n, tab_m = st.tabs(["✍️ Saisie Collective", "⚙️ Matières & Coefficients"])

    with tab_m:
        c1, c2 = st.columns([2, 2])
        cl_mat = c1.selectbox("Classe", TOUTES_CLASSES, key="clm")
        nom_mat = c2.text_input("Matière")
        c3, c4, c5 = st.columns(3)
        coef_mat = c3.number_input("Coefficient Matière", min_value=0.5, max_value=10.0, value=2.0, step=0.5, key="coef_mat_in")
        coef_dev = c4.number_input("Coefficient Devoir", min_value=0.5, max_value=10.0, value=1.0, step=0.5, key="coef_dev_in")
        coef_comp = c5.number_input("Coefficient Composition", min_value=0.5, max_value=10.0, value=2.0, step=0.5, key="coef_comp_in")
        if st.button("➕ Ajouter / Mettre à jour"):
            if nom_mat.strip():
                execute_sql("""INSERT INTO matieres (classe, nom_matiere, coefficient, coef_devoir, coef_composition)
                               VALUES (:cl, :mat, :coef, :cd, :cc)
                               ON CONFLICT (classe, nom_matiere) DO UPDATE SET
                                   coefficient = EXCLUDED.coefficient,
                                   coef_devoir = EXCLUDED.coef_devoir,
                                   coef_composition = EXCLUDED.coef_composition""",
                            {"cl": cl_mat, "mat": nom_mat.strip(), "coef": coef_mat, "cd": coef_dev, "cc": coef_comp})
                st.success("Matière et coefficients enregistrés.")
                st.rerun()
        df_mats_cl = run_query("""SELECT classe, nom_matiere,
                                      COALESCE(coefficient, 1.0) AS coefficient,
                                      COALESCE(coef_devoir, 1.0) AS coef_devoir,
                                      COALESCE(coef_composition, 2.0) AS coef_composition
                                   FROM matieres WHERE classe = :cl ORDER BY nom_matiere""",
                               {"cl": cl_mat})
        st.dataframe(df_mats_cl, use_container_width=True, hide_index=True)

        if not df_mats_cl.empty:
            st.divider()
            st.markdown("**🗑️ Supprimer une matière de cette classe**")
            mats_opts = df_mats_cl["nom_matiere"].tolist()
            col_d1, col_d2 = st.columns([3, 1])
            mat_a_suppr = col_d1.selectbox("Matière à supprimer :", mats_opts, key="mat_del_sel")
            suppr_notes_assoc = st.checkbox("Supprimer également les notes saisies pour cette matière dans cette classe", value=False, key="chk_del_mat_notes")
            if col_d2.button("🗑️ Supprimer la matière", key="btn_del_mat"):
                with engine.begin() as conn:
                    if suppr_notes_assoc:
                        conn.execute(text("DELETE FROM notes WHERE classe = :cl AND matiere = :mat"),
                                     {"cl": cl_mat, "mat": mat_a_suppr})
                    conn.execute(text("DELETE FROM matieres WHERE classe = :cl AND nom_matiere = :mat"),
                                 {"cl": cl_mat, "mat": mat_a_suppr})
                st.success(f"Matière « {mat_a_suppr} » supprimée pour {cl_mat}.")
                st.rerun()

    with tab_n:
        if st.session_state.get("message_succes_notes"):
            st.success(st.session_state.pop("message_succes_notes"))
        col0, col1, col2, col3 = st.columns(4)
        if is_direction:
            di = ANNEXES.index(filtre_annexe_global) if filtre_annexe_global in ANNEXES else 0
            annexe_n = col0.selectbox("Annexe", ANNEXES, index=di, key="ann_n")
        else:
            annexe_n = annexe_verrouillee
            col0.text_input("Annexe", value=annexe_n, disabled=True)
        cycle_n = col1.selectbox("Cycle", list(CYCLES_CLASSES.keys()), key="cyc_n")
        classe_n = col2.selectbox("Classe", CYCLES_CLASSES[cycle_n], key="cl_n")
        periodes = get_periodes_par_cycle(cycle_n)
        label_p = "Mois / Trimestre" if cycle_n != "Fondamental" else "Trimestre"
        periode_n = col3.selectbox(label_p, periodes, key="per_n")

        mat_rows = run_query("""SELECT nom_matiere,
                                    COALESCE(coefficient, 1.0) AS coefficient,
                                    COALESCE(coef_devoir, 1.0) AS coef_devoir,
                                    COALESCE(coef_composition, 2.0) AS coef_composition
                                 FROM matieres WHERE classe = :cl ORDER BY nom_matiere""",
                             {"cl": classe_n})
        matieres = mat_rows["nom_matiere"].tolist()
        col_m1, col_m2 = st.columns([2, 1.5])
        matiere_n = col_m1.selectbox("Matière :", matieres if matieres else ["Aucune matière configurée"], key="mat_sel_saisie")
        if cycle_n == "Fondamental":
            vue_type_n = col_m2.selectbox("Type de saisie / affichage :",
                                          ["Trimestre (Devoir & Composition)", "Devoir", "Composition"],
                                          key="vue_type_fond")
        else:
            vue_type_n = col_m2.selectbox("Type de note :",
                                          ["Devoir & Composition", "Devoir", "Composition"],
                                          key="vue_type_prim")

        # Réinitialiser automatiquement la grille à 0 lors du changement de matière / période / type
        contexte_saisie = f"{annee_active}|{annexe_n}|{cycle_n}|{classe_n}|{periode_n}|{matiere_n}|{vue_type_n}"
        if st.session_state.get("dernier_contexte_saisie") != contexte_saisie:
            st.session_state["dernier_contexte_saisie"] = contexte_saisie
            st.session_state["forcer_notes_zero"] = True

        eleves = run_query("""SELECT matricule, nom, prenom FROM eleves
                              WHERE annexe = :ann AND classe = :cl ORDER BY nom, prenom""",
                           {"ann": annexe_n, "cl": classe_n})

        if not eleves.empty and matieres:
            m_info = mat_rows[mat_rows["nom_matiere"] == matiere_n].iloc[0]
            cd_val = float(m_info["coef_devoir"]) if float(m_info["coef_devoir"]) > 0 else 1.0
            cc_val = float(m_info["coef_composition"]) if float(m_info["coef_composition"]) > 0 else 2.0

            col_act1, col_act2 = st.columns([2, 1])
            if col_act1.button("🔄 Vider la grille à 0 (nouvelle saisie)", key="btn_vider_grille_0"):
                st.session_state["forcer_notes_zero"] = True
                st.rerun()

            exist_base = run_query("""SELECT matricule, note_devoir, note_composition FROM notes
                                    WHERE annexe = :ann AND classe = :cl AND annee_scolaire = :an
                                      AND periode = :per AND matiere = :mat""",
                                   {"ann": annexe_n, "cl": classe_n, "an": annee_active,
                                    "per": periode_n, "mat": matiere_n})
            prev_map = {
                r["matricule"]: (float(r["note_devoir"] or 0.0), float(r["note_composition"] or 0.0))
                for _, r in exist_base.iterrows()
            }

            if st.session_state.get("forcer_notes_zero", False):
                df_s = eleves.copy()
                df_s["note_devoir"] = 0.0
                df_s["note_composition"] = 0.0
            else:
                df_s = eleves.merge(exist_base, on="matricule", how="left").fillna({"note_devoir": 0.0, "note_composition": 0.0})

            bareme = get_bareme_cycle(cycle_n)
            st.info(
                f"📘 Barème {cycle_n} (sur {bareme:.0f}) • Période : **{periode_n}** • "
                f"Coefficients : Devoir = **{cd_val:g}**, Composition = **{cc_val:g}** → "
                f"Moyenne = (Devoir × {cd_val:g} + Composition × {cc_val:g}) / ({cd_val:g} + {cc_val:g})\n\n"
                "💡 Astuce : vous pouvez saisir la note d'un seul élève et enregistrer sans effacer les notes déjà enregistrées des autres élèves."
            )

            if vue_type_n == "Devoir":
                df_grid = df_s[["matricule", "nom", "prenom", "note_devoir"]].copy()
                cfg = {
                    "matricule": st.column_config.TextColumn("Matricule", disabled=True),
                    "nom": st.column_config.TextColumn("Nom", disabled=True),
                    "prenom": st.column_config.TextColumn("Prénom", disabled=True),
                    "note_devoir": st.column_config.NumberColumn(f"Devoir {periode_n} (/{bareme:.0f})", min_value=0.0, max_value=bareme, step=0.25),
                }
            elif vue_type_n == "Composition":
                df_grid = df_s[["matricule", "nom", "prenom", "note_composition"]].copy()
                cfg = {
                    "matricule": st.column_config.TextColumn("Matricule", disabled=True),
                    "nom": st.column_config.TextColumn("Nom", disabled=True),
                    "prenom": st.column_config.TextColumn("Prénom", disabled=True),
                    "note_composition": st.column_config.NumberColumn(f"Composition {periode_n} (/{bareme:.0f})", min_value=0.0, max_value=bareme, step=0.25),
                }
            else:
                df_grid = df_s[["matricule", "nom", "prenom", "note_devoir", "note_composition"]].copy()
                cfg = {
                    "matricule": st.column_config.TextColumn("Matricule", disabled=True),
                    "nom": st.column_config.TextColumn("Nom", disabled=True),
                    "prenom": st.column_config.TextColumn("Prénom", disabled=True),
                    "note_devoir": st.column_config.NumberColumn(f"Devoir (/{bareme:.0f})", min_value=0.0, max_value=bareme, step=0.25),
                    "note_composition": st.column_config.NumberColumn(f"Composition (/{bareme:.0f})", min_value=0.0, max_value=bareme, step=0.25),
                }

            editor_key = f"editor_notes_{contexte_saisie}_{1 if st.session_state.get('forcer_notes_zero') else 0}"
            edited = st.data_editor(df_grid, column_config=cfg, use_container_width=True, hide_index=True, key=editor_key)

            if st.button("💾 Enregistrer les notes"):
                type_eval = get_type_evaluation(cycle_n)
                nb_enregistres = 0
                with engine.begin() as conn:
                    for _, row in edited.iterrows():
                        mat_el = row["matricule"]
                        deja_en_base = mat_el in prev_map
                        old_dev, old_comp = prev_map.get(mat_el, (0.0, 0.0))

                        if vue_type_n == "Devoir":
                            saisi_dev = float(row["note_devoir"])
                            if not deja_en_base and saisi_dev == 0.0:
                                continue
                            dev = saisi_dev
                            comp = old_comp
                            t_note = "Devoir"
                            val_note = dev
                        elif vue_type_n == "Composition":
                            saisi_comp = float(row["note_composition"])
                            if not deja_en_base and saisi_comp == 0.0:
                                continue
                            comp = saisi_comp
                            dev = old_dev
                            t_note = "Composition"
                            val_note = comp
                        else:
                            saisi_dev = float(row["note_devoir"])
                            saisi_comp = float(row["note_composition"])
                            if not deja_en_base and saisi_dev == 0.0 and saisi_comp == 0.0:
                                continue
                            dev = saisi_dev
                            comp = saisi_comp
                            t_note = "Trimestre" if cycle_n == "Fondamental" else "Devoir & Composition"
                            val_note = round((dev * cd_val + comp * cc_val) / (cd_val + cc_val), 2)

                        moy_m = round((dev * cd_val + comp * cc_val) / (cd_val + cc_val), 2)
                        conn.execute(text("""INSERT INTO notes
                            (matricule, annexe, cycle, classe, annee_scolaire, type_evaluation, periode,
                             matiere, type_note, note_valeur, note_devoir, note_composition, moyenne_matiere, operateur)
                            VALUES (:mat_el, :ann, :cyc, :cl, :an, :te, :per, :mat_nom, :tn, :nv, :dev, :comp, :moy, :op)
                            ON CONFLICT (matricule, annee_scolaire, periode, matiere) DO UPDATE SET
                                annexe=EXCLUDED.annexe,
                                cycle=EXCLUDED.cycle,
                                classe=EXCLUDED.classe,
                                type_evaluation=EXCLUDED.type_evaluation,
                                type_note=EXCLUDED.type_note,
                                note_valeur=EXCLUDED.note_valeur,
                                note_devoir=EXCLUDED.note_devoir,
                                note_composition=EXCLUDED.note_composition,
                                moyenne_matiere=EXCLUDED.moyenne_matiere,
                                operateur=EXCLUDED.operateur"""),
                                     {"mat_el": mat_el, "ann": annexe_n, "cyc": cycle_n,
                                      "cl": classe_n, "an": annee_active, "te": type_eval,
                                      "per": periode_n, "mat_nom": matiere_n, "tn": t_note,
                                      "nv": val_note, "dev": dev, "comp": comp,
                                      "moy": moy_m, "op": poste_agent})
                        nb_enregistres += 1
                st.session_state["forcer_notes_zero"] = False
                st.session_state["dernier_contexte_saisie"] = contexte_saisie
                st.session_state["message_succes_notes"] = f"✅ {nb_enregistres} note(s) enregistrée(s) pour {matiere_n} ({periode_n}) sans effacer les autres notes."
                st.rerun()

            st.divider()
            st.markdown("**📋 Notes enregistrées & visibles (par Devoir, Composition ou Trimestre)**")
            notes_exist = run_query("""SELECT n.id, n.matricule,
                                            COALESCE(e.nom, '') AS nom,
                                            COALESCE(e.prenom, '') AS prenom,
                                            n.periode, n.type_note,
                                            n.note_devoir, n.note_composition, n.moyenne_matiere, n.operateur
                                     FROM notes n LEFT JOIN eleves e ON TRIM(n.matricule) = TRIM(e.matricule)
                                     WHERE n.annexe = :ann AND n.classe = :cl AND n.annee_scolaire = :an
                                       AND n.periode = :per AND n.matiere = :mat
                                     ORDER BY nom, prenom, n.matricule""",
                                    {"ann": annexe_n, "cl": classe_n, "an": annee_active,
                                     "per": periode_n, "mat": matiere_n})
            if not notes_exist.empty:
                filtre_vis = st.radio(
                    "Afficher les notes enregistrées :",
                    ["Toutes", "Devoir", "Composition", "Trimestre"],
                    horizontal=True,
                    key="filtre_vis_notes"
                )
                df_vis = notes_exist.copy()
                if filtre_vis == "Devoir":
                    df_vis = df_vis[["id", "matricule", "nom", "prenom", "periode", "note_devoir", "operateur"]]
                elif filtre_vis == "Composition":
                    df_vis = df_vis[["id", "matricule", "nom", "prenom", "periode", "note_composition", "operateur"]]
                elif filtre_vis == "Trimestre":
                    df_vis = df_vis[["id", "matricule", "nom", "prenom", "periode", "note_devoir", "note_composition", "moyenne_matiere", "operateur"]]
                st.dataframe(df_vis.drop(columns=["id"]), use_container_width=True, hide_index=True)

                st.markdown("**🗑️ Supprimer une note enregistrée (pour la reprendre)**")
                del_mode = st.radio("Portée de la suppression :",
                                    ["Un seul élève", "Toutes les notes de cette matière / période"],
                                    horizontal=True, key="del_note_scope")
                if del_mode == "Un seul élève":
                    note_opts = {
                        f"{r['matricule']} — {r['prenom']} {r['nom']} (Dev: {r['note_devoir']} | Comp: {r['note_composition']} | Moy: {r['moyenne_matiere']})": r["id"]
                        for _, r in notes_exist.iterrows()
                    }
                    sel_n_id = st.selectbox("Note à supprimer :", list(note_opts.keys()), key="sel_note_del")
                    if st.button("🗑️ Supprimer cette note", key="btn_del_one_note"):
                        execute_sql("DELETE FROM notes WHERE id = :nid", {"nid": int(note_opts[sel_n_id])})
                        st.session_state["forcer_notes_zero"] = True
                        st.success("Note supprimée. Vous pouvez la ressaisir.")
                        st.rerun()
                else:
                    if st.button("🗑️ Supprimer toutes les notes de cette matière/période", key="btn_del_all_notes"):
                        execute_sql("""DELETE FROM notes
                                       WHERE annexe = :ann AND classe = :cl AND annee_scolaire = :an
                                         AND periode = :per AND matiere = :mat""",
                                    {"ann": annexe_n, "cl": classe_n, "an": annee_active,
                                     "per": periode_n, "mat": matiere_n})
                        st.session_state["forcer_notes_zero"] = True
                        st.success("Toutes les notes de cette sélection ont été supprimées.")
                        st.rerun()
            else:
                st.caption("Aucune note enregistrée en base pour cette matière et cette période.")
        else:
            st.warning("Aucun élève ou aucune matière configurée.")

# ==============================================================================
# 4. BULLETIN DE NOTES
# ==============================================================================
elif menu == "🎓 Bulletin de Notes (Imprimable)":
    st.title("🎓 Bulletin de Notes — École Hombori")

    import streamlit.components.v1 as components

    def appr_bulletin(m: float, cyc_val: str) -> str:
        seuil = get_seuil_reussite(cyc_val)
        if m >= seuil * 1.6:
            return "Très Bien"
        if m >= seuil * 1.4:
            return "Bien"
        if m >= seuil * 1.2:
            return "Assez Bien"
        if m >= seuil:
            return "Passable"
        return "Insuffisant"

    def construire_bulletin_html(el_row, df_b, rang_str, moy_cl_val, moy_gen_val, appr_str, per_nom, annee_nom, bareme_val, is_page_break=False):
        lignes_html = ""
        for _, r_b in df_b.iterrows():
            dev_v = float(r_b["Devoir"]) if pd.notna(r_b["Devoir"]) else 0.0
            comp_v = float(r_b["Composition"]) if pd.notna(r_b["Composition"]) else 0.0
            moy_v = float(r_b["Moyenne"]) if pd.notna(r_b["Moyenne"]) else 0.0
            coef_v = float(r_b["Coefficient"]) if pd.notna(r_b["Coefficient"]) else 1.0
            pts_v = float(r_b["Pts Pondérés"]) if "Pts Pondérés" in df_b.columns and pd.notna(r_b["Pts Pondérés"]) else round(moy_v * coef_v, 2)
            app_m = r_b["Appréciation"] if "Appréciation" in df_b.columns else appr_bulletin(moy_v, el_row["cycle"])
            type_m = r_b["Type"] if "Type" in df_b.columns else get_type_evaluation(el_row["cycle"])
            lignes_html += (
                f"<tr>"
                f"<td>{r_b['Matière']}</td>"
                f"<td style='text-align:center;'>{type_m}</td>"
                f"<td style='text-align:center;'>{coef_v:g}</td>"
                f"<td style='text-align:right;'>{dev_v:.2f}</td>"
                f"<td style='text-align:right;'>{comp_v:.2f}</td>"
                f"<td style='text-align:right;'><strong>{moy_v:.2f}</strong></td>"
                f"<td style='text-align:right;'>{pts_v:.2f}</td>"
                f"<td style='text-align:center;'>{app_m}</td>"
                f"</tr>"
            )
        page_break_css = "page-break-after: always;" if is_page_break else ""
        tuteur_txt = el_row["tuteur"] if "tuteur" in el_row and pd.notna(el_row["tuteur"]) and str(el_row["tuteur"]).strip() else "—"
        sexe_txt = "Masculin" if str(el_row["sexe"]).upper() == "M" else ("Féminin" if str(el_row["sexe"]).upper() == "F" else str(el_row["sexe"]))
        return (
            f"<div class='bulletin-page' style='{page_break_css}'>"
            f"<div class='header-box'>"
            f"<div class='school-name'>ÉCOLE HOMBORI</div>"
            f"<div class='school-sub'>Annexe : <strong>{el_row['annexe']}</strong> • Année Scolaire : <strong>{annee_nom}</strong></div>"
            f"<div class='doc-title'>BULLETIN DE NOTES — {per_nom.upper()} (Barème /{bareme_val:.0f})</div>"
            f"</div>"
            f"<table class='info-table'>"
            f"<tr><td><strong>Élève :</strong> {el_row['prenom']} {el_row['nom']}</td><td><strong>Matricule :</strong> {el_row['matricule']}</td></tr>"
            f"<tr><td><strong>Classe :</strong> {el_row['classe']} ({el_row['cycle']})</td><td><strong>Sexe :</strong> {sexe_txt}</td></tr>"
            f"<tr><td><strong>Parent / Tuteur :</strong> {tuteur_txt}</td><td><strong>Date d'édition :</strong> {datetime.now().strftime('%d/%m/%Y')}</td></tr>"
            f"</table>"
            f"<table class='grades-table'>"
            f"<thead><tr><th>Matière</th><th>Évaluation</th><th>Coef.</th><th>Devoir</th><th>Composition</th><th>Moyenne</th><th>Pts Pond.</th><th>Appréciation</th></tr></thead>"
            f"<tbody>{lignes_html}</tbody>"
            f"</table>"
            f"<div class='summary-grid'>"
            f"<div class='sum-card'><div class='sum-label'>Moyenne Générale</div><div class='sum-val'>{moy_gen_val:.2f} / {bareme_val:.0f}</div></div>"
            f"<div class='sum-card'><div class='sum-label'>Rang</div><div class='sum-val'>{rang_str}</div></div>"
            f"<div class='sum-card'><div class='sum-label'>Moyenne Classe</div><div class='sum-val'>{moy_cl_val:.2f} / {bareme_val:.0f}</div></div>"
            f"<div class='sum-card'><div class='sum-label'>Appréciation Générale</div><div class='sum-val'>{appr_str}</div></div>"
            f"</div>"
            f"<table class='sig-table'><tr>"
            f"<td><div class='sig-title'>Signature des Parents / Tuteur</div><div class='sig-space'></div><div class='sig-caption'>Lu et approuvé</div></td>"
            f"<td><div class='sig-title'>Signature de l'Enseignant(e)</div><div class='sig-space'></div><div class='sig-caption'>Titulaire / Responsable</div></td>"
            f"<td><div class='sig-title'>Signature du Directeur</div><div class='sig-space'></div><div class='sig-caption'>Cachet &amp; Signature — École Hombori</div></td>"
            f"</tr></table>"
            f"</div>"
        )

    def envelopper_document_imprimable(corps_html: str, titre_doc: str) -> str:
        return (
            "<!DOCTYPE html><html lang='fr'><head><meta charset='UTF-8'>"
            f"<title>{titre_doc} — École Hombori</title>"
            "<style>"
            "body{font-family:'Segoe UI',Arial,sans-serif;color:#1e293b;margin:0;padding:16px;background:#f8fafc;}"
            ".print-toolbar{max-width:860px;margin:0 auto 14px auto;display:flex;justify-content:space-between;align-items:center;"
            "background:#ffffff;border:1px solid #cbd5e1;border-radius:8px;padding:10px 16px;}"
            ".btn-print{background:#1e3a8a;color:#ffffff;border:none;padding:8px 18px;font-size:14px;font-weight:600;border-radius:6px;cursor:pointer;}"
            ".btn-print:hover{background:#1d4ed8;}"
            ".bulletin-page{max-width:860px;margin:0 auto 24px auto;background:#ffffff;border:2px solid #1e3a8a;border-radius:8px;padding:22px 26px;box-sizing:border-box;}"
            ".header-box{text-align:center;border-bottom:2px solid #1e3a8a;padding-bottom:10px;margin-bottom:14px;}"
            ".school-name{font-size:24px;font-weight:800;letter-spacing:1px;color:#1e3a8a;}"
            ".school-sub{font-size:13px;color:#475569;margin-top:3px;}"
            ".doc-title{font-size:15px;font-weight:700;color:#0f172a;margin-top:8px;background:#eff6ff;padding:6px 12px;border-radius:4px;display:inline-block;}"
            ".info-table{width:100%;border-collapse:collapse;margin-bottom:14px;font-size:13px;}"
            ".info-table td{padding:5px 8px;border:1px solid #e2e8f0;}"
            ".grades-table{width:100%;border-collapse:collapse;margin-bottom:16px;font-size:12.5px;}"
            ".grades-table th{background:#1e3a8a;color:#ffffff;padding:8px 6px;border:1px solid #1e3a8a;font-weight:600;}"
            ".grades-table td{padding:7px 6px;border:1px solid #cbd5e1;}"
            ".grades-table tbody tr:nth-child(even){background:#f8fafc;}"
            ".summary-grid{display:flex;justify-content:space-between;gap:10px;margin-bottom:18px;}"
            ".sum-card{flex:1;border:1px solid #94a3b8;border-radius:6px;padding:8px 10px;text-align:center;background:#f8fafc;}"
            ".sum-label{font-size:11px;color:#475569;text-transform:uppercase;font-weight:600;}"
            ".sum-val{font-size:15px;font-weight:700;color:#0f172a;margin-top:3px;}"
            ".sig-table{width:100%;border-collapse:separate;border-spacing:12px 0;margin-top:10px;}"
            ".sig-table td{width:33.33%;vertical-align:top;border:1px dashed #64748b;border-radius:6px;padding:10px 12px;background:#fcfcfd;}"
            ".sig-title{font-size:12.5px;font-weight:700;color:#1e293b;text-align:center;}"
            ".sig-space{height:54px;}"
            ".sig-caption{font-size:11px;color:#64748b;text-align:center;border-top:1px solid #e2e8f0;padding-top:4px;}"
            "@media print{body{background:#ffffff;padding:0;}.no-print,.print-toolbar{display:none !important;}"
            ".bulletin-page{border:1.5px solid #000000;box-shadow:none;margin:0;max-width:100%;padding:14px 18px;}}"
            "</style></head><body>"
            "<div class='print-toolbar no-print'>"
            "<span><strong>ÉCOLE HOMBORI</strong> — Aperçu prêt pour impression</span>"
            "<button class='btn-print' onclick='window.print()'>🖨️ Lancer l'impression</button>"
            "</div>"
            f"{corps_html}"
            "</body></html>"
        )

    sql = "SELECT matricule, annexe, nom, prenom, sexe, classe, cycle, tuteur FROM eleves"
    params = {}
    if filtre_annexe_global != "Toutes les annexes":
        sql += " WHERE annexe = :ann"
        params["ann"] = filtre_annexe_global
    sql += " ORDER BY annexe, classe, nom, prenom"
    eleves = run_query(sql, params)

    if eleves.empty:
        st.warning("Aucun élève.")
    else:
        mode_imp = st.radio(
            "Mode d'impression :",
            ["Un seul élève", "Toute une classe"],
            horizontal=True,
            key="mode_imp_bulletin"
        )

        if mode_imp == "Un seul élève":
            opts = {f"{r['matricule']} — {r['prenom']} {r['nom']} ({r['classe']}, {r['annexe']})": r
                    for _, r in eleves.iterrows()}
            c1, c2 = st.columns([2.2, 1])
            choix = c1.selectbox("Élève :", list(opts.keys()))
            el = opts[choix]
            mat_sel = el["matricule"]
            cyc_el = el["cycle"]
            bareme_el = get_bareme_cycle(cyc_el)
            per_bul = c2.selectbox("Période :", get_periodes_par_cycle(cyc_el))

            df_bul = run_query("""
                SELECT n.matiere AS Matière,
                       COALESCE(m.coefficient, 1) AS Coefficient,
                       n.type_note AS Type,
                       n.note_devoir AS Devoir,
                       n.note_composition AS Composition,
                       n.moyenne_matiere AS Moyenne
                FROM notes n LEFT JOIN matieres m ON n.classe = m.classe AND n.matiere = m.nom_matiere
                WHERE TRIM(n.matricule) = TRIM(:mat) AND n.annee_scolaire = :an AND n.periode = :per
                ORDER BY n.matiere""",
                               {"mat": mat_sel, "an": annee_active, "per": per_bul})

            toutes = run_query("""
                SELECT n.matricule, n.moyenne_matiere, COALESCE(m.coefficient, 1) AS coef
                FROM notes n LEFT JOIN matieres m ON n.classe = m.classe AND n.matiere = m.nom_matiere
                WHERE n.classe = :cl AND n.annee_scolaire = :an AND n.periode = :per""",
                               {"cl": el["classe"], "an": annee_active, "per": per_bul})

            rang, moy_cl = "N/A", 0.0
            if not toutes.empty:
                toutes["pts"] = toutes["moyenne_matiere"] * toutes["coef"]
                g = toutes.groupby("matricule").agg(pts=("pts", "sum"), coef=("coef", "sum")).reset_index()
                g["moy"] = g["pts"] / g["coef"]
                g = g.sort_values("moy", ascending=False).reset_index(drop=True)
                moy_cl = round(float(g["moy"].mean()), 2)
                pos = g[g["matricule"] == mat_sel].index
                if len(pos) > 0:
                    n = pos[0] + 1
                    rang = f"{n}{'er' if n == 1 else 'ème'} / {len(g)}"

            if df_bul.empty:
                autres_per = run_query("""SELECT DISTINCT annee_scolaire, periode, matiere, note_devoir, note_composition, moyenne_matiere
                                       FROM notes WHERE TRIM(matricule) = TRIM(:mat)""",
                                       {"mat": mat_sel})
                st.info(f"Aucune note enregistrée pour **{mat_sel}** en **{per_bul}** (`{annee_active}`).")
                if not autres_per.empty:
                    st.caption("Notes trouvées pour cet élève sur d'autres périodes / années :")
                    st.dataframe(autres_per, use_container_width=True, hide_index=True)
            else:
                df_bul["Pts Pondérés"] = (df_bul["Moyenne"] * df_bul["Coefficient"]).round(2)
                tot_coef = df_bul["Coefficient"].sum()
                tot_pts = df_bul["Pts Pondérés"].sum()
                moy_gen = round(tot_pts / tot_coef, 2) if tot_coef > 0 else 0.0
                appr_gen = appr_bulletin(moy_gen, cyc_el)
                df_bul["Appréciation"] = df_bul["Moyenne"].apply(lambda x: appr_bulletin(float(x), cyc_el))

                k1, k2, k3, k4 = st.columns(4)
                k1.metric("Moyenne Générale", f"{moy_gen:.2f} / {bareme_el:.0f}")
                k2.metric("Rang", rang)
                k3.metric("Moyenne Classe", f"{moy_cl:.2f} / {bareme_el:.0f}")
                k4.metric("Appréciation", appr_gen)
                st.dataframe(df_bul, use_container_width=True, hide_index=True)

                frag_html = construire_bulletin_html(
                    el, df_bul, rang, moy_cl, moy_gen, appr_gen, per_bul, annee_active, bareme_el, is_page_break=False
                )
                doc_html_eleve = envelopper_document_imprimable(frag_html, f"Bulletin_{mat_sel}_{per_bul}")

                st.download_button(
                    f"🖨️ Télécharger le bulletin imprimable ({mat_sel})",
                    data=doc_html_eleve.encode("utf-8"),
                    file_name=f"Bulletin_Ecole_Hombori_{mat_sel}_{per_bul.replace(' ', '_')}.html",
                    mime="text/html",
                    key="dl_bul_unique"
                )
                components.html(doc_html_eleve, height=780, scrolling=True)

        else:
            col_c1, col_c2, col_c3 = st.columns(3)
            if is_direction:
                ann_cls = col_c1.selectbox("Annexe :", ANNEXES,
                                         index=ANNEXES.index(filtre_annexe_global) if filtre_annexe_global in ANNEXES else 0,
                                         key="ann_bul_cls")
            else:
                ann_cls = annexe_verrouillee
                col_c1.text_input("Annexe :", value=ann_cls, disabled=True, key="ann_bul_cls_lock")

            cl_bul = col_c2.selectbox("Classe :", TOUTES_CLASSES, key="cl_bul_cls")
            cyc_cls = CLASSE_TO_CYCLE.get(cl_bul, "Primaire")
            bareme_cls = get_bareme_cycle(cyc_cls)
            per_cls = col_c3.selectbox("Période :", get_periodes_par_cycle(cyc_cls), key="per_bul_cls")

            eleves_cls = eleves[(eleves["annexe"] == ann_cls) & (eleves["classe"] == cl_bul)].sort_values(["nom", "prenom"])
            if eleves_cls.empty:
                st.warning(f"Aucun élève trouvé pour {cl_bul} à {ann_cls}.")
            else:
                toutes_cls = run_query("""
                    SELECT n.matricule, n.moyenne_matiere, COALESCE(m.coefficient, 1) AS coef
                    FROM notes n LEFT JOIN matieres m ON n.classe = m.classe AND n.matiere = m.nom_matiere
                    WHERE n.classe = :cl AND n.annee_scolaire = :an AND n.periode = :per""",
                                     {"cl": cl_bul, "an": annee_active, "per": per_cls})

                rang_map = {}
                moy_cl_global = 0.0
                if not toutes_cls.empty:
                    toutes_cls["pts"] = toutes_cls["moyenne_matiere"] * toutes_cls["coef"]
                    g_cls = toutes_cls.groupby("matricule").agg(pts=("pts", "sum"), coef=("coef", "sum")).reset_index()
                    g_cls["moy"] = g_cls["pts"] / g_cls["coef"]
                    g_cls = g_cls.sort_values("moy", ascending=False).reset_index(drop=True)
                    moy_cl_global = round(float(g_cls["moy"].mean()), 2)
                    for idx_r, row_r in g_cls.iterrows():
                        n_pos = idx_r + 1
                        rang_map[row_r["matricule"]] = f"{n_pos}{'er' if n_pos == 1 else 'ème'} / {len(g_cls)}"

                fragments_classe = []
                total_eleves_cls = len(eleves_cls)
                for idx_e, (_, el_item) in enumerate(eleves_cls.iterrows()):
                    mat_i = el_item["matricule"]
                    df_b_i = run_query("""
                        SELECT n.matiere AS Matière,
                               COALESCE(m.coefficient, 1) AS Coefficient,
                               n.type_note AS Type,
                               n.note_devoir AS Devoir,
                               n.note_composition AS Composition,
                               n.moyenne_matiere AS Moyenne
                        FROM notes n LEFT JOIN matieres m ON n.classe = m.classe AND n.matiere = m.nom_matiere
                        WHERE TRIM(n.matricule) = TRIM(:mat) AND n.annee_scolaire = :an AND n.periode = :per
                        ORDER BY n.matiere""",
                                       {"mat": mat_i, "an": annee_active, "per": per_cls})
                    if df_b_i.empty:
                        df_b_i = pd.DataFrame(columns=["Matière", "Type", "Coefficient", "Devoir", "Composition", "Moyenne", "Pts Pondérés", "Appréciation"])
                        moy_gen_i = 0.0
                        appr_i = "Aucune note"
                    else:
                        df_b_i["Pts Pondérés"] = (df_b_i["Moyenne"] * df_b_i["Coefficient"]).round(2)
                        tot_c_i = df_b_i["Coefficient"].sum()
                        tot_p_i = df_b_i["Pts Pondérés"].sum()
                        moy_gen_i = round(tot_p_i / tot_c_i, 2) if tot_c_i > 0 else 0.0
                        appr_i = appr_bulletin(moy_gen_i, cyc_cls)
                        df_b_i["Appréciation"] = df_b_i["Moyenne"].apply(lambda x: appr_bulletin(float(x), cyc_cls))

                    rang_i = rang_map.get(mat_i, "N/A")
                    has_break = (idx_e < total_eleves_cls - 1)
                    fragments_classe.append(
                        construire_bulletin_html(
                            el_item, df_b_i, rang_i, moy_cl_global, moy_gen_i, appr_i,
                            per_cls, annee_active, bareme_cls, is_page_break=has_break
                        )
                    )

                doc_html_classe = envelopper_document_imprimable(
                    "\n".join(fragments_classe),
                    f"Bulletins_{cl_bul}_{per_cls}"
                )
                st.success(f"✅ {total_eleves_cls} bulletin(s) généré(s) pour **{cl_bul}** ({ann_cls} — {per_cls}).")
                st.download_button(
                    f"🖨️ Télécharger tous les bulletins imprimables de la classe ({cl_bul})",
                    data=doc_html_classe.encode("utf-8"),
                    file_name=f"Bulletins_Ecole_Hombori_{ann_cls.replace(' ', '_')}_{cl_bul.replace(' ', '_')}_{per_cls.replace(' ', '_')}.html",
                    mime="text/html",
                    key="dl_bul_classe"
                )
                components.html(doc_html_classe, height=820, scrolling=True)

# ==============================================================================
elif menu == "💳 Paiements & Reçus (Imprimables)":
    st.title("💳 Encaissement & Reçus — École Hombori")

    import streamlit.components.v1 as components

    def construire_recu_html(
        numero_recu: str,
        date_str: str,
        annee_str: str,
        annexe_str: str,
        matricule_str: str,
        eleve_nom_complet: str,
        classe_str: str,
        objet_str: str,
        mode_str: str,
        m_du: float,
        m_paye: float,
        agent_str: str,
    ) -> str:
        reste_val = max(0.0, float(m_du) - float(m_paye))
        return (
            "<!DOCTYPE html><html lang='fr'><head><meta charset='UTF-8'>"
            f"<title>Reçu {numero_recu} — École Hombori</title>"
            "<style>"
            "body{font-family:'Courier New',monospace;background:#f8fafc;color:#0f172a;margin:0;padding:16px;}"
            ".print-bar{max-width:620px;margin:0 auto 12px auto;display:flex;justify-content:space-between;align-items:center;"
            "background:#ffffff;border:1px solid #cbd5e1;border-radius:8px;padding:8px 14px;font-family:'Segoe UI',Arial,sans-serif;}"
            ".btn-print-recu{background:#1e3a8a;color:#ffffff;border:none;padding:7px 16px;font-size:13.5px;font-weight:600;"
            "border-radius:6px;cursor:pointer;}"
            ".btn-print-recu:hover{background:#1d4ed8;}"
            ".recu-box{max-width:620px;margin:0 auto;background:#ffffff;border:2px dashed #334155;padding:20px 24px;box-sizing:border-box;}"
            "h2,h3{text-align:center;margin:4px 0;}"
            ".line{border-top:1px solid #334155;margin:10px 0;}"
            "table{width:100%;border-collapse:collapse;margin:14px 0;font-size:14px;}"
            "td{padding:6px 4px;border-bottom:1px dotted #e2e8f0;}"
            "@media print{body{background:#ffffff;padding:0;}.no-print,.print-bar{display:none !important;}"
            ".recu-box{max-width:100%;margin:0;border:2px solid #000000;}}"
            "</style></head><body>"
            "<div class='print-bar no-print'>"
            f"<span><strong>ÉCOLE HOMBORI</strong> — Reçu N° {numero_recu}</span>"
            "<button class='btn-print-recu' onclick='window.print()'>🖨️ Lancer l'impression</button>"
            "</div>"
            "<div class='recu-box'>"
            f"<h2>ÉCOLE HOMBORI — {str(annexe_str).upper()}</h2>"
            "<h3>REÇU DE PAIEMENT</h3>"
            f"<p style='text-align:center'><strong>N° {numero_recu}</strong></p>"
            "<div class='line'></div>"
            "<table>"
            f"<tr><td><strong>Date :</strong></td><td>{date_str}</td></tr>"
            f"<tr><td><strong>Année :</strong></td><td>{annee_str}</td></tr>"
            f"<tr><td><strong>Matricule :</strong></td><td>{matricule_str}</td></tr>"
            f"<tr><td><strong>Élève :</strong></td><td>{eleve_nom_complet}</td></tr>"
            f"<tr><td><strong>Classe :</strong></td><td>{classe_str}</td></tr>"
            f"<tr><td><strong>Objet :</strong></td><td>{objet_str}</td></tr>"
            f"<tr><td><strong>Mode :</strong></td><td>{mode_str}</td></tr>"
            f"<tr><td><strong>Dû :</strong></td><td>{float(m_du):,.0f} FCFA</td></tr>"
            f"<tr><td><strong>Payé :</strong></td><td><strong>{float(m_paye):,.0f} FCFA</strong></td></tr>"
            f"<tr><td><strong>Reste :</strong></td><td>{reste_val:,.0f} FCFA</td></tr>"
            f"<tr><td><strong>Agent :</strong></td><td>{agent_str}</td></tr>"
            "</table>"
            "<div class='line'></div>"
            "<p style='text-align:right;margin-top:28px'>Cachet &amp; Signature</p>"
            "</div></body></html>"
        )

    sql = "SELECT matricule, annexe, nom, prenom, classe, tuteur FROM eleves"
    params = {}
    if filtre_annexe_global != "Toutes les annexes":
        sql += " WHERE annexe = :ann"
        params["ann"] = filtre_annexe_global
    sql += " ORDER BY annexe, classe, nom"
    eleves = run_query(sql, params)

    if eleves.empty:
        st.warning("Aucun élève.")
    else:
        tab_e, tab_h = st.tabs(["💰 Nouvel Encaissement", "🧾 Historique"])

        with tab_e:
            opts = {f"{r['matricule']} — {r['prenom']} {r['nom']} ({r['classe']}, {r['annexe']})": r
                    for _, r in eleves.iterrows()}
            choix = st.selectbox("Élève :", list(opts.keys()))
            el = opts[choix]
            mat_p, cl_p, ann_p = el["matricule"], el["classe"], el["annexe"]

            c1, c2, c3 = st.columns(3)
            type_f = c1.selectbox("Nature :", ["Mensualité", "Outils scolaires", "Frais de tenue", "Frais de badge"])
            if type_f == "Mensualité":
                periode = c2.selectbox("Mois :", MOIS_SCOLAIRES)
                montant_du = get_tarif(f"MENSUALITE_{cl_p}")
            else:
                periode = "Annuel"
                c2.text_input("Période :", value="Annuel", disabled=True)
                montant_du = get_tarif(f"ANNUEL_{type_f}")
            montant_p = c3.number_input("Montant versé (FCFA) :", min_value=500.0,
                                        value=float(montant_du), step=500.0)
            mode_p = st.selectbox("Mode :", ["Espèces", "Orange Money", "Moov Money", "Virement / Chèque"])

            if st.button("✅ Valider et générer le reçu"):
                from sqlalchemy.exc import IntegrityError
                recu, ok = None, False
                date_paiement_now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                for _ in range(5):
                    try:
                        recu = generer_numero_recu(ann_p)
                        execute_sql("""INSERT INTO paiements
                            (numero_recu, matricule, annexe, annee_scolaire, type_frais, periode,
                             montant_du, montant_paye, mode_paiement, operateur, date_paiement)
                            VALUES (:r, :m, :a, :an, :tf, :p, :du, :paye, :mode, :op, :dp)""",
                                     {"r": recu, "m": mat_p, "a": ann_p, "an": annee_active,
                                      "tf": type_f, "p": periode, "du": montant_du,
                                      "paye": montant_p, "mode": mode_p, "op": poste_agent,
                                      "dp": date_paiement_now})
                        ok = True
                        break
                    except IntegrityError:
                        continue
                if ok:
                    st.session_state["dernier_recu_genere"] = construire_recu_html(
                        numero_recu=recu,
                        date_str=datetime.now().strftime("%Y-%m-%d %H:%M"),
                        annee_str=annee_active,
                        annexe_str=ann_p,
                        matricule_str=mat_p,
                        eleve_nom_complet=f"{el['prenom']} {el['nom']}",
                        classe_str=cl_p,
                        objet_str=f"{type_f} ({periode})",
                        mode_str=mode_p,
                        m_du=montant_du,
                        m_paye=montant_p,
                        agent_str=poste_agent,
                    )
                    st.session_state["dernier_recu_num"] = recu
                else:
                    st.error("Conflit de numéro de reçu. Réessayez.")

            if st.session_state.get("dernier_recu_genere"):
                recu_num_actuel = st.session_state.get("dernier_recu_num", "RECU")
                recu_html_actuel = st.session_state["dernier_recu_genere"]
                st.success(f"✅ Paiement enregistré. Reçu : **{recu_num_actuel}**")
                st.download_button(
                    f"🖨️ Télécharger le reçu {recu_num_actuel}",
                    data=recu_html_actuel.encode("utf-8"),
                    file_name=f"{recu_num_actuel}.html",
                    mime="text/html",
                    key="dl_recu_nouveau"
                )
                components.html(recu_html_actuel, height=540, scrolling=True)

        with tab_h:
            sql_h = """SELECT p.id, p.numero_recu, p.date_paiement, p.annexe, p.matricule, e.nom, e.prenom, e.classe,
                              p.type_frais, p.periode, p.montant_du, p.montant_paye, p.mode_paiement, p.operateur
                       FROM paiements p LEFT JOIN eleves e ON p.matricule = e.matricule
                       WHERE p.annee_scolaire = :an"""
            pr = {"an": annee_active}
            if filtre_annexe_global != "Toutes les annexes":
                sql_h += " AND p.annexe = :ann"
                pr["ann"] = filtre_annexe_global
            sql_h += " ORDER BY p.id DESC"
            df_pay_hist = run_query(sql_h, pr)
            st.dataframe(df_pay_hist.drop(columns=["id"]) if "id" in df_pay_hist.columns else df_pay_hist,
                         use_container_width=True, hide_index=True)

            if not df_pay_hist.empty:
                st.divider()
                st.markdown("**🖨️ Réimprimer un reçu existant**")
                recu_hist_opts = {
                    f"{r['numero_recu']} — {r.get('prenom') or ''} {r.get('nom') or ''} ({r['matricule']}) | {r['type_frais']} ({r['periode']}) : {float(r['montant_paye']):,.0f} FCFA": r
                    for _, r in df_pay_hist.iterrows()
                }
                sel_recu_hist = st.selectbox("Choisir un reçu à imprimer :", list(recu_hist_opts.keys()), key="sel_recu_hist_print")
                r_sel = recu_hist_opts[sel_recu_hist]
                recu_hist_html = construire_recu_html(
                    numero_recu=str(r_sel["numero_recu"]),
                    date_str=str(r_sel["date_paiement"]),
                    annee_str=annee_active,
                    annexe_str=str(r_sel["annexe"]),
                    matricule_str=str(r_sel["matricule"]),
                    eleve_nom_complet=f"{r_sel.get('prenom') or ''} {r_sel.get('nom') or ''}".strip() or str(r_sel["matricule"]),
                    classe_str=str(r_sel.get("classe") or "—"),
                    objet_str=f"{r_sel['type_frais']} ({r_sel['periode']})",
                    mode_str=str(r_sel.get("mode_paiement") or "—"),
                    m_du=float(r_sel["montant_du"] or 0.0),
                    m_paye=float(r_sel["montant_paye"] or 0.0),
                    agent_str=str(r_sel.get("operateur") or poste_agent),
                )
                st.download_button(
                    f"⬇️ Télécharger le reçu {r_sel['numero_recu']}",
                    data=recu_hist_html.encode("utf-8"),
                    file_name=f"{r_sel['numero_recu']}.html",
                    mime="text/html",
                    key="dl_recu_hist"
                )
                components.html(recu_hist_html, height=540, scrolling=True)

                st.divider()
                st.markdown("**🗑️ Supprimer un paiement erroné (pour le refaire)**")
                pay_opts = {
                    f"{r['numero_recu']} — {r.get('prenom') or ''} {r.get('nom') or ''} ({r['matricule']}) | {r['type_frais']} ({r['periode']}) : {float(r['montant_paye']):,.0f} FCFA": int(r["id"])
                    for _, r in df_pay_hist.iterrows()
                }
                col_p1, col_p2 = st.columns([3, 1])
                sel_pay = col_p1.selectbox("Paiement à supprimer :", list(pay_opts.keys()), key="sel_pay_del")
                if col_p2.button("🗑️ Supprimer le paiement", key="btn_del_pay"):
                    execute_sql("DELETE FROM paiements WHERE id = :pid", {"pid": pay_opts[sel_pay]})
                    st.success("Paiement supprimé. Vous pouvez maintenant l'enregistrer à nouveau dans « Nouvel Encaissement ».")
                    st.rerun()

# ==============================================================================
elif menu == "⚙️ Paramètres, Comptes & Sauvegarde":
    if not is_direction:
        st.error("Accès réservé à la Direction Générale.")
        st.stop()

    st.title("⚙️ Paramètres, Comptes & Sauvegarde")
    tab1, tab2, tab3 = st.tabs(["💰 Tarifs", "🔐 Comptes & Mots de passe", "💾 Sauvegarde & Audit"])

    with tab1:
        c1, c2 = st.columns(2)
        with c1:
            st.markdown("**Frais Annuels**")
            for f in ["Outils scolaires", "Frais de tenue", "Frais de badge"]:
                v = get_tarif(f"ANNUEL_{f}")
                nv = st.number_input(f"{f} (FCFA)", min_value=0.0, value=v, step=500.0, key=f"cfg_{f}")
                if st.button(f"Mettre à jour {f}", key=f"btn_{f}"):
                    execute_sql("UPDATE config_tarifs SET valeur = :v WHERE cle = :c",
                                {"v": nv, "c": f"ANNUEL_{f}"})
                    st.success(f"{f} → {nv:,.0f} FCFA")
        with c2:
            st.markdown("**Mensualités**")
            cl_t = st.selectbox("Classe", TOUTES_CLASSES)
            v = get_tarif(f"MENSUALITE_{cl_t}")
            nv = st.number_input(f"Mensualité {cl_t} (FCFA)", min_value=0.0, value=v, step=500.0)
            if st.button("Enregistrer mensualité"):
                execute_sql("UPDATE config_tarifs SET valeur = :v WHERE cle = :c",
                            {"v": nv, "c": f"MENSUALITE_{cl_t}"})
                st.success(f"Mensualité {cl_t} → {nv:,.0f} FCFA")

    with tab2:
        st.subheader("🔑 Modification de mot de passe")
        st.caption(f"L'ancien mot de passe est exigé. Nouveau : {MIN_PASSWORD_LENGTH} caractères minimum.")

        df_c = run_query("SELECT username, nom_affichage, role, annexe_autorisee FROM comptes_utilisateurs ORDER BY id")
        st.dataframe(df_c, use_container_width=True, hide_index=True)

        cpt = st.selectbox("Compte :", [c["username"] for c in COMPTES_CONFIG])
        anc = st.text_input("Mot de passe actuel", type="password", key="pwd_anc")
        nouv = st.text_input(f"Nouveau ({MIN_PASSWORD_LENGTH}+ caractères)", type="password", key="pwd_nouv")
        conf = st.text_input("Confirmation", type="password", key="pwd_conf")

        if st.button("🔑 Enregistrer"):
            if len(nouv.strip()) < MIN_PASSWORD_LENGTH:
                st.error(f"Minimum {MIN_PASSWORD_LENGTH} caractères.")
            elif nouv != conf:
                st.error("Les deux mots de passe ne correspondent pas.")
            elif not verify_with_migration(cpt, anc):
                st.error("Mot de passe actuel incorrect.")
                enregistrer_tentative(f"chg_pwd:{cpt}", False)
            else:
                execute_sql("UPDATE comptes_utilisateurs SET password_hash = :ph WHERE username = :u",
                            {"ph": hash_password(nouv), "u": cpt})
                st.success(f"✅ Mot de passe mis à jour pour `{cpt}`.")

    with tab3:
        st.subheader("💾 Sauvegarde")
        if engine.dialect.name == "sqlite" and os.path.exists("ecole_hombori_multiannexes.db"):
            with open("ecole_hombori_multiannexes.db", "rb") as f:
                st.download_button("💾 Télécharger la base SQLite",
                                   data=f,
                                   file_name=f"hombori_{datetime.now():%Y%m%d}.db",
                                   mime="application/octet-stream")
        else:
            st.success("Base PostgreSQL Cloud : sauvegardes gérées par l'hébergeur (Supabase/Neon).")

        st.divider()
        st.subheader("🕵️ Journal des tentatives de connexion (30 derniers jours)")
        df_log = run_query("""
            SELECT date_attempt AS "Date", username AS "Identifiant",
                   CASE WHEN success = 1 THEN '✅ Succès' ELSE '❌ Échec' END AS "Résultat", ip AS "IP"
            FROM login_attempts ORDER BY id DESC LIMIT 200""")
        if df_log.empty:
            st.info("Aucune tentative enregistrée.")
        else:
            st.dataframe(df_log, use_container_width=True, hide_index=True)

        st.divider()
        st.subheader("🗑️ Purge des données de test")
        confirm = st.checkbox("Je confirme vouloir vider élèves, notes, paiements et historiques.")
        if confirm and st.button("🗑️ Vider les données de test"):
            with engine.begin() as conn:
                for tbl in ("notes", "paiements", "historique_inscriptions", "eleves"):
                    conn.execute(text(f"DELETE FROM {tbl}"))
            st.success("Données de test supprimées. La base est prête pour vos vraies inscriptions.")
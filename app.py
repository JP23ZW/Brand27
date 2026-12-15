from __future__ import annotations

import base64
import hashlib
import json
import time
import uuid
from html import escape
from pathlib import Path

import streamlit as st
from access_control import set_actor, allowed, require, require_object, project_for, ROLES
from admin_ui import render_admin
from PIL import Image, ImageOps

from cost_export import build_cost_estimate
from drawings import annotated_image, drawings_pdf, import_drawing, report_drawings, show_drawing
from report_export import build_report, get_standard_texts
from report_import import parse_report, save_import
from storage import (
    DATA_DIR as USER_DATA_DIR,
    authenticate_user,
    change_password,
    create_complex,
    create_database_backup,
    create_project,
    create_report,
    database_status,
    delete_finding,
    get_user,
    init_db,
    insert_finding,
    list_complexes,
    list_drawings,
    list_findings,
    list_projects,
    list_reports,
    load_complex,
    load_project,
    load_report,
    register_user,
    save_report,
    update_complex,
    update_finding,
    update_project,
)
from unit_prices import load_unit_prices, parse_price_ids, price_label, suggest_price_ids, encode_price_links, resolve_price_links


APP_DIR = Path(__file__).resolve().parent
RESOURCE_DATA_DIR = APP_DIR / "data"
UPLOAD_DIR = USER_DATA_DIR / "uploads"
CHOICES_PATH = RESOURCE_DATA_DIR / "choices.json"
TEMPLATE_PATH = APP_DIR / "templates" / "rapportage_brandveiligheid_template.docx"
COST_TEMPLATE_PATH = APP_DIR / "templates" / "kostenraming_2026_template.xlsx"
UNIT_PRICES_PATH = RESOURCE_DATA_DIR / "eenheidsprijzen_2026.xlsx"
LOGO_PATH = APP_DIR / "assets" / "triacon-logo.png"
SESSION_TIMEOUT_SECONDS = 12 * 60 * 60

BUILDING_FIELDS = [
    ("bouwjaar", "Bouwjaar"),
    ("aantal_bouwlagen", "Aantal bouwlagen"),
    ("aantal_woningen", "Aantal woningen"),
    ("grondgebonden", "Grondgebonden"),
    ("portiek", "Portiek"),
    ("galerij", "Galerij"),
    ("corridor", "Corridor"),
    ("atrium", "Atrium"),
    ("lift", "Lift"),
]

INSTALLATION_FIELDS = [
    ("brandmeldinstallatie", "Brandmeld- en ontruimingsalarminstallatie"),
    ("overige_installaties", "Overige installaties aanwezig"),
    ("bouwjaar_installatie", "Bouwjaar installatie"),
    ("pve", "Programma van eisen (PVE)"),
    ("onderhoud_bmi_oai", "Onderhoudsrapportage BMI/OAI"),
    ("onderhoud_blusmiddelen", "Onderhoud gegevens blusmiddelen"),
    ("onderhoud_noodverlichting", "Onderhoud gegevens noodverlichting"),
    ("drukgeregelde_ventilatie", "Drukgeregelde ventilatie aanwezig"),
    ("zelfregelende_ventielen", "Zelfregelende ventilatieventielen aanwezig"),
]

ORGANISATION_FIELDS = [
    ("type_bezit", "Type bezit"),
    ("woonvorm", "Woonvorm"),
    ("zorgzwaarte", "Zorgzwaarte"),
    ("demarcatie", "Demarcatie"),
    ("melding_brandveilig_gebruik", "Melding brandveilig gebruik"),
    ("bhv", "Bedrijfshulpverlening (BHV)"),
    ("ontruimingsplan", "Bedrijfsnood-/ontruimingsplan"),
    ("ontruimingsplattegronden", "Ontruimingsplattegronden"),
]

MATERIAL_FIELDS = [
    ("bouwconstructie", "Bouwconstructie"),
    ("dakconstructie", "Dakconstructie"),
    ("dakisolatie", "Dakisolatie"),
    ("dakbedekking", "Dakbedekking"),
    ("gevels", "Gevels"),
    ("gevelisolatie", "Gevelisolatie"),
    ("scheidingswanden", "Scheidingswanden"),
    ("vloeren", "Vloeren"),
    ("vloerafwerking", "Vloerafwerking"),
    ("verlaagde_plafonds", "Verlaagde plafonds"),
    ("buitenkozijnen", "Buitenkozijnen"),
    ("binnenkozijnen", "Binnenkozijnen"),
    ("buitentrappen", "Buitentrappen"),
]

# Dropdown options for specific fields
FIELD_OPTIONS = {
    # Building fields - yes/no/n.a.
    "grondgebonden": ["Kies een item.", "Ja", "Nee", "N.v.t."],
    "portiek": ["Kies een item.", "Ja", "Nee", "N.v.t."],
    "galerij": ["Kies een item.", "Ja", "Nee", "N.v.t."],
    "corridor": ["Kies een item.", "Ja", "Nee", "N.v.t."],
    "atrium": ["Kies een item.", "Ja", "Nee", "N.v.t."],
    "lift": ["Kies een item.", "Ja", "Nee", "N.v.t."],

    # Installation fields
    "brandmeldinstallatie": ["Kies een item.", "BMI aanwezig", "OAI aanwezig", "BMI & OAI aanwezig", "Niet aanwezig, niet vereist", "Niet aanwezig, wel vereist", "N.v.t."],
    "pve": ["Kies een item.", "Aanwezig", "Niet aanwezig", "N.v.t."],
    "onderhoud_bmi_oai": ["Kies een item.", "Aanwezig", "Niet aanwezig", "N.v.t."],
    "onderhoud_blusmiddelen": ["Kies een item.", "Ja", "Nee", "N.v.t."],
    "onderhoud_noodverlichting": ["Kies een item.", "Ja", "Nee", "N.v.t."],
    "drukgeregelde_ventilatie": ["Kies een item.", "Ja", "Nee", "N.v.t."],
    "zelfregelende_ventielen": ["Kies een item.", "Ja", "Nee", "N.v.t."],

    # Organisation fields
    "type_bezit": ["Kies een item.", "Wooneenheden", "Maatschappelijk onroerend goed", "Bedrijf onroerend goed", "Gemengd", "N.v.t."],
    "woonvorm": ["Kies een item.", "Zelfstandig", "Zorg", "N.v.t."],
    "zorgzwaarte": ["Kies een item.", "Zorg op afspraak", "Zorg op afroep", "24-uurs zorg", "N.v.t."],
    "demarcatie": ["Kies een item.", "Ja", "Nee", "N.v.t."],
    "melding_brandveilig_gebruik": ["Kies een item.", "Aanwezig", "Niet aanwezig, niet vereist", "Niet aanwezig, wel vereist"],
    "bhv": ["Kies een item.", "Aanwezig", "Niet aanwezig, niet vereist", "Niet aanwezig, wel vereist"],
    "ontruimingsplan": ["Kies een item.", "Aanwezig", "Niet aanwezig, niet vereist", "Niet aanwezig, wel vereist"],
    "ontruimingsplattegronden": ["Kies een item.", "Aanwezig", "Niet aanwezig, niet vereist", "Niet aanwezig, wel vereist"],

    # Report data fields
    "tekeningen_ontvangen": ["Kies een item.", "wel", "geen"],
}


def load_choices() -> list[dict]:
    if not CHOICES_PATH.exists():
        return []
    return json.loads(CHOICES_PATH.read_text(encoding="utf-8"))


@st.cache_data
def unit_price_items() -> list[dict]:
    if not UNIT_PRICES_PATH.exists():
        return []
    return load_unit_prices(UNIT_PRICES_PATH)


@st.cache_data
def standard_report_texts() -> dict[str, str]:
    return get_standard_texts(TEMPLATE_PATH)


@st.cache_data
def logo_data_uri() -> str:
    if not LOGO_PATH.exists():
        return ""
    encoded = base64.b64encode(LOGO_PATH.read_bytes()).decode("ascii")
    return f"data:image/png;base64,{encoded}"


def set_flash(message: str) -> None:
    st.session_state["flash_message"] = message


def show_flash() -> None:
    message = st.session_state.pop("flash_message", None)
    if message:
        st.toast(message, icon="✅")


def save_image(upload, project_id: int, prefix: str) -> str | None:
    require_object('edit_report', 'report', project_id)
    if upload is None:
        return None
    target_dir = UPLOAD_DIR / str(project_id)
    target_dir.mkdir(parents=True, exist_ok=True)
    target = target_dir / f"{prefix}-{uuid.uuid4().hex}.jpg"
    image = Image.open(upload)
    image = ImageOps.exif_transpose(image).convert("RGB")
    image.thumbnail((1800, 1800))
    image.save(target, "JPEG", quality=86, optimize=True)
    return str(target.relative_to(USER_DATA_DIR))


def absolute_photo(relative: str | None) -> str | None:
    if not relative:
        return None
    path = Path(relative)
    if path.is_absolute():
        return str(path) if path.exists() else None
    normalized = Path(*path.parts[1:]) if path.parts and path.parts[0].lower() == "data" else path
    for candidate in (USER_DATA_DIR / normalized, APP_DIR / path, RESOURCE_DATA_DIR / normalized):
        if candidate.exists():
            return str(candidate)
    return None


def input_grid(data: dict, fields: list[tuple[str, str]], prefix: str) -> dict:
    result = {}
    cols = st.columns(2)
    for i, (key, label) in enumerate(fields):
        with cols[i % 2]:
            if key in FIELD_OPTIONS:
                options = FIELD_OPTIONS[key]
                result[key] = editable_select(label, options, data.get(key), key=f"{prefix}_{key}")
            else:
                # Use text input for fields without predefined options
                result[key] = st.text_input(label, value=str(data.get(key, "")), key=f"{prefix}_{key}")
    return result


def session_user_id() -> int:
    return int(st.session_state["user_id"])


def render_auth_page() -> None:
    with st.container(key="auth"):
        intro, entry = st.columns([1, 1], gap="large", vertical_alignment="center")
        with intro:
            st.html(f"""<section class="welcome"><div><h1>Brandveiligheid</h1>
              <p>Inspecties, tekeningen en rapportages voor je vastgoedprojecten.</p></div>
              <img src="{building_uri()}" alt=""></section>""")
        with entry, st.container(key="auth_fields"):
            st.html(f'<img class="brand" src="{logo_data_uri()}" alt="TriaCon">')
            login_tab, register_tab = st.tabs(["Inloggen", "Registreren"])
            with login_tab:
                with st.form("login_form", border=False):
                    email = st.text_input("E-mailadres", autocomplete="email")
                    password = st.text_input("Wachtwoord", type="password", autocomplete="current-password")
                    submitted = st.form_submit_button("Inloggen", type="primary", width="stretch")
                    if submitted:
                        user = authenticate_user(email, password)
                        if user is None:
                            st.error("Inloggen niet gelukt. Controleer je gegevens en accountgoedkeuring. Na meerdere pogingen wordt inloggen tijdelijk geblokkeerd.")
                        else:
                            # A successful login starts a fresh session, even when an
                            # old login page still carries a previous activity time.
                            st.session_state.clear()
                            st.session_state["user_id"] = int(user["id"])
                            st.session_state['auth_session_version'] = user['session_version']
                            st.session_state['auth_last_activity'] = time.time()

                            st.rerun()
            with register_tab:
                with st.form("registration_form", border=False):
                    name = st.text_input("Naam", autocomplete="name")
                    email = st.text_input("E-mailadres", autocomplete="email", key="register_email")
                    password = st.text_input("Wachtwoord", type="password", autocomplete="new-password", key="register_password")
                    confirm = st.text_input("Wachtwoord bevestigen", type="password", autocomplete="new-password")
                    st.caption("Gebruik minimaal 10 tekens. Wachtwoorden worden uitsluitend gehasht opgeslagen.")
                    submitted = st.form_submit_button("Account aanmaken", type="primary", width="stretch")
                    if submitted:
                        if password != confirm:
                            st.error("De wachtwoorden komen niet overeen.")
                        else:
                            try:
                                user_id = register_user(name, email, password)
                            except ValueError as exc:
                                st.error(str(exc))
                            else:
                                st.success("Account aangevraagd. Een beheerder moet je account activeren en koppelen aan projecten voordat je kunt inloggen.")


def authenticated_user() -> dict | None:
    user_id = st.session_state.get("user_id")
    if not user_id:
        return None
    now = time.time()
    last_activity = float(st.session_state.get("auth_last_activity", now))
    if now - last_activity > SESSION_TIMEOUT_SECONDS:
        st.session_state.clear()
        st.warning("Uw sessie is verlopen. Log opnieuw in.")
        return None
    st.session_state["auth_last_activity"] = now
    user = get_user(int(user_id))
    if user is None or st.session_state.get('auth_session_version') != user['session_version']:
        st.session_state.clear()
        set_actor()
        return None
    set_actor(user['id'], user['session_version'])
    return user


def render_account_controls(user: dict) -> None:
    initials = "".join(word[:1] for word in user["name"].split()[:2]).upper()
    st.html(f'<div class="user"><span>{escape(initials)}</span><div><b>{escape(user["name"])}</b><small>{ROLES[user["role"]]}</small></div></div>')
    with st.expander("Mijn account", icon=":material/manage_accounts:", expanded=bool(user["must_change_password"])):
        st.caption(user["email"])
        with st.form("change_password_form", border=False):
            current = st.text_input("Huidig wachtwoord", type="password")
            new = st.text_input("Nieuw wachtwoord", type="password")
            confirm = st.text_input("Nieuw wachtwoord bevestigen", type="password")
            if st.form_submit_button("Wachtwoord wijzigen", width="stretch"):
                if new != confirm:
                    st.error("De nieuwe wachtwoorden komen niet overeen.")
                else:
                    try:
                        change_password(int(user["id"]), current, new)
                    except ValueError as exc:
                        st.error(str(exc))
                    else:
                        st.session_state.clear()
                        set_actor()
                        st.success("Wachtwoord gewijzigd. Log opnieuw in.")
                        st.rerun()
    if allowed('backup'):
        render_backup_controls()
    if st.button("Uitloggen", type="tertiary", icon=":material/logout:", width="stretch"):
        st.session_state.clear()
        set_actor()
        st.rerun()


def render_backup_controls():
    require('backup')
    backup = st.expander("Back-up", icon=":material/database:", key="backups", on_change="rerun")
    if not backup.open:
        return
    with backup:
        status = database_status()
        st.caption("Vaste database")
        st.code(status["path"], language=None)
        st.caption(
            f"{status['projects']} projecten · {status['complexes']} complexen · "
            f"{status['reports']} rapporten · databasecontrole: {status['integrity']}"
        )
        if st.button("Nieuwe databaseback-up maken", width="stretch"):
            backup_path = create_database_backup()
            st.session_state["database_backup_bytes"] = backup_path.read_bytes()
            st.session_state["database_backup_name"] = backup_path.name
            st.success("Veilige databaseback-up aangemaakt.")
        if st.session_state.get("database_backup_bytes"):
            st.download_button(
                "Databaseback-up downloaden",
                data=st.session_state["database_backup_bytes"],
                file_name=st.session_state.get("database_backup_name", "brandveiligheid-backup.db"),
                mime="application/vnd.sqlite3",
                width="stretch",
            )


def editable_select(label, options, current=None, **kwargs):
    """Search, select or type; retain previously saved custom values."""
    options = list(options)
    if current and current not in options:
        options.append(current)
    return st.selectbox(label, options, index=options.index(current) if current in options else 0,
                        accept_new_options=True, **kwargs)


def render_word_import(complex_id, user):
    if not allowed('create_report', project_for('complex', complex_id)):
        return
    st.caption(f"Complex · {load_complex(complex_id)['name']}")
    st.caption("Importeer een TriaCon DOCX als nieuw, bewerkbaar rapport. Bestaande rapporten blijven ongewijzigd.")
    upload = st.file_uploader("Word-rapport", type=["docx"], key=f"word_import_{complex_id}")
    if upload is None:
        return
    content = upload.getvalue()
    try:
        parsed = parse_report(content)
    except Exception as exc:
        st.error(f"Rapport niet ingelezen: {exc}")
        return
    source = parsed['data']
    st.write(f"Broncomplex: {source.get('complexnummer', '')} · {source.get('complexnaam', '')}")
    st.write(f"{len(parsed['findings'])} bevindingen · {len(parsed['assets'])} afbeeldingen · {len(parsed['drawings'])} tekeningen")
    st.warning("Het rapport wordt gekoppeld aan het geselecteerde complex. Project-, opdrachtgever- en complexgegevens van dat complex zijn leidend bij volgende exports.")
    for warning in parsed['warnings']:
        st.caption(warning)
    if parsed['findings']:
        st.dataframe([{'Code': f"{f['code_group']}.{f['code_number']:02d}", 'Gebrek': f.get('gebrek', ''), 'Maatregel': f.get('maatregel', '')} for f in parsed['findings']], hide_index=True)
    title = st.text_input("Naam ingelezen rapport", value=Path(upload.name).stem, key=f"import_title_{complex_id}")
    confirmed = st.checkbox("Ik heb de gegevens en het gekozen complex gecontroleerd", key=f"confirm_import_{complex_id}_{hashlib.sha256(content).hexdigest()}")
    if st.button("Rapport inlezen", type="primary", disabled=not confirmed, key=f"save_import_{complex_id}"):
        try:
            rid = save_import(parsed, content, int(complex_id), title, int(user['id']))
        except Exception as exc:
            st.error(f"Opslaan mislukt; er is geen rapport toegevoegd: {exc}")
            return
        choose_context(project_for('complex', complex_id), complex_id, rid)
        set_flash("Word-rapport ingelezen. Je kunt het nu wijzigen.")
        st.rerun()


INSPECTION_IDS = ("selected_project_id", "selected_complex_id", "selected_report_id")
LEVELS = (
    ("Projecten", "project", "folder", "Zoek project, nummer of opdrachtgever"),
    ("Complexen", "complex", "apartment", "Zoek op complex, adres of plaats"),
    ("Rapporten", "rapport", "description", "Zoek op rapportnaam, status of datum"),
)


def choose_context(project_id=None, complex_id=None, report_id=None):
    """Move exactly to the requested layer. Never infer a selection from the first row."""
    state = st.session_state
    for key, value in zip(INSPECTION_IDS, (project_id, complex_id, report_id)):
        if value is None:
            state.pop(key, None)
        else:
            state[key] = value
    for key in ("create_mode", "drawing_location", "drawing_report_id", "detail_id",
                "report_bytes", "cost_estimate_bytes", "export_signature", "last_data_page",
                "report_navigation", "navigate_to"):
        state.pop(key, None)


def trail(context, mode):
    """Every ancestor is a separate screen; no editable selectors in a report."""
    steps = [("Projecten", ())]
    path = ()
    for level, field in (("project", "name"), ("complex", "name"), ("report", "title")):
        if level not in context:
            break
        item = context[level]
        path += (item["id"],)
        steps.append((item[field], path))
    if mode:
        steps.append(("Word-import" if mode == "import" else "Nieuw " + mode, None))
    if len(steps) < 2:
        return
    with st.container(horizontal=True, vertical_alignment="center", gap="xxsmall", key="trail"):
        for i, (name, args) in enumerate(steps[:-1]):
            st.button(name, icon=":material/arrow_back:" if i == 0 else None,
                      key=f"back_level_{i}", type="tertiary", on_click=choose_context, args=args)
            st.html('<span class="divider" aria-hidden="true">›</span>')
        st.html(f'<strong class="here">{escape(steps[-1][0])}</strong>')


def start_creation(mode):
    st.session_state["create_mode"] = mode


def creation_page(user, context, mode):
    pid = context.get("project", {}).get("id")
    cid = context.get("complex", {}).get("id")
    uid = user["id"]
    with st.container(width=780, key="new_item"):
        if mode == "import":
            st.html("<h1>Word-rapport inlezen</h1>")
            render_word_import(cid, user)
        else:
            st.html(f"<h1>Nieuw {mode}</h1>")
            with st.form(f"new_{mode}_{pid}_{cid}", enter_to_submit=False):
                if mode == "project":
                    name = st.text_input("Projectnaam")
                    a, b = st.columns(2)
                    number = a.text_input("Projectnummer")
                    client = b.text_input("Opdrachtgever")
                    description = st.text_area("Omschrijving", height=110)
                elif mode == "complex":
                    a, b = st.columns([2, 1])
                    name = a.text_input("Complexnaam")
                    number = b.text_input("Complexnummer")
                    address = st.text_input("Adres")
                    a, b = st.columns([1, 2])
                    postal_code = a.text_input("Postcode")
                    city = b.text_input("Plaats")
                else:
                    name = st.text_input("Rapportnaam", value="Rapportage brandveiligheid")
                if st.form_submit_button(f"{mode.capitalize()} aanmaken", type="primary"):
                    try:
                        if mode == "project":
                            choose_context(create_project(name, client, number, description, uid))
                        elif mode == "complex":
                            choose_context(pid, create_complex(pid, name, number, address, postal_code, city, uid))
                        else:
                            choose_context(pid, cid, create_report(cid, name, uid))
                    except ValueError as exc:
                        st.error(str(exc))
                    else:
                        set_flash(f"{mode.capitalize()} aangemaakt.")
                        st.rerun()
        st.button("Annuleren", type="tertiary", on_click=start_creation, args=(None,))


def counted(value, singular, plural):
    return f"{value} {singular if value == 1 else plural}"


def list_heading(context, level, rows):
    title = LEVELS[level][0]
    if level == 0:
        subtitle = " · ".join([
            counted(len(rows), "project", "projecten"),
            counted(sum(p["complex_count"] for p in rows), "complex", "complexen"),
            counted(sum(p["report_count"] for p in rows), "rapport", "rapporten"),
        ])
        st.html(f'<header class="blueprint start"><img src="{building_uri()}" alt="">'
                f'<div class="intro"><span class="overline">Brandveiligheidsinspectie</span>'
                f'<h1>Projecten</h1><div class="reportline">{subtitle}</div></div></header>')
    else:
        item = context["project"] if level == 1 else context["complex"]
        keys = ("project_number", "client") if level == 1 else ("complex_number", "address", "city")
        details = " · ".join(escape(str(item[k])) for k in keys if item[k])
        st.html(f'<header class="directory"><h1>{title} <span>{len(rows)}</span></h1>'
                f'<p>{details}</p></header>')


def row_info(level, row):
    if level == 0:
        meta = (row["project_number"], row["client"])
        count = counted(row["complex_count"], "complex", "complexen")
    elif level == 1:
        meta = (row["complex_number"], row["address"], row["postal_code"], row["city"])
        count = counted(row["report_count"], "rapport", "rapporten")
    else:
        updated = "-".join(row["updated_at"][:10].split("-")[::-1])
        meta = (f"Bijgewerkt op {updated}",)
        count = row["status"] or "Concept"
    return row["title" if level == 2 else "name"], " · ".join(v for v in meta if v), count


def directory_rows(context, level, rows, query):
    icon = LEVELS[level][2]
    kind = ("project", "complex", "report")[level]
    prefix = tuple(context[k]["id"] for k in ("project", "complex") if k in context)
    matches = [(r, *row_info(level, r)) for r in rows]
    if query:
        matches = [m for m in matches if query in " ".join(m[1:]).casefold()]
    if not matches:
        st.caption("Geen resultaten. Probeer een andere zoekterm.")
        return
    with st.container(key="directory_rows", gap=None):
        for row, name, meta, info in matches:
            with st.container(horizontal=True, vertical_alignment="center", key=f"row_{kind}_{row['id']}", gap="small"):
                st.markdown(f":material/{icon}:", width="content")
                badge = "status" if level == 2 else "total"
                st.html(f'<div class="directory-line"><div><strong>{escape(name)}</strong>'
                        f'<span>{escape(meta)}</span></div><b class="{badge}">{escape(info)}</b></div>')
                st.button(f"Open {name}", key=f"open_{kind}_{row['id']}", icon=":material/chevron_right:",
                          icon_position="right", type="tertiary", on_click=choose_context, args=prefix + (row["id"],))


def directory(user):
    """Resolve the path from authorized lists, stopping at the first unselected level."""
    state = st.session_state
    context = {}
    rows = list_projects()
    for level, kind in enumerate(("project", "complex", "report")):
        selected = state.get(INSPECTION_IDS[level])
        if selected is None or not any(r["id"] == selected for r in rows):
            if any(state.get(key) is not None for key in INSPECTION_IDS[level:]):
                choose_context(*(context[k]["id"] for k in ("project", "complex") if k in context))
            break
        if kind == "project":
            context[kind] = load_project(selected)
            rows = list_complexes(selected)
        elif kind == "complex":
            context[kind] = load_complex(selected)
            rows = list_reports(selected)
        else:
            context[kind] = load_report(selected)
            trail(context, None)
            return context

    title, item, _, placeholder = LEVELS[level]
    pid = context.get("project", {}).get("id")
    rights = ("create_project", "create_complex", "create_report")
    can_add = allowed(rights[level], pid)
    mode = state.get("create_mode")
    if not can_add or not (mode == item or (mode == "import" and level == 2)):
        mode = None
        state.pop("create_mode", None)
    trail(context, mode)
    if mode:
        creation_page(user, context, mode)
        return None

    list_heading(context, level, rows)
    parent_id = context.get("complex", context.get("project", {})).get("id", "all")
    with st.container(key="list_tools", horizontal=True, vertical_alignment="center", gap="small"):
        query = ""
        if rows:
            query = st.text_input(f"{title} doorzoeken", key=f"filter_{item}_{parent_id}",
                                  icon=":material/search:", label_visibility="collapsed",
                                  placeholder=placeholder).strip().casefold()
        if level == 2 and can_add:
            st.button("Word inlezen", icon=":material/upload_file:", on_click=start_creation, args=("import",))
        st.button(f"Nieuw {item}", type="primary", icon=":material/add:", disabled=not can_add,
                  on_click=start_creation, args=(item,))
    if rows:
        directory_rows(context, level, rows, query)
    else:
        hint = f"Kies ‘Nieuw {item}’ om te beginnen." if can_add else "Vraag je beheerder om toegang."
        st.html(f'<div class="empty"><strong>Nog geen {title.lower()}</strong><p>{hint}</p></div>')
    return None


DATA_PAGES = {
    "Project & complex": "Project en complex", "Rapportgegevens": "Rapportgegevens",
    "Algemene gegevens": "Gebouw en gebruik", "Situatie": "Situatiefoto’s",
}
AREAS = {
    "Dashboard": ("Overzicht", "space_dashboard"),
    "Project & complex": ("Gegevens", "apartment"),
    "Tekeningen": ("Tekeningen", "map"),
    "Bevindingen": ("Bevindingen", "fact_check"),
    "Rapport": ("Rapport", "description"),
}


def open_section(section, finding_id=None):
    st.session_state["navigate_to"] = section
    st.session_state["detail_id"] = finding_id


def change_area():
    section = st.session_state["workspace_area"]
    if section == "Project & complex":
        section = st.session_state.get("last_data_page", section)
    open_section(section)


def report_navigation(report):
    state = st.session_state
    if state.get("drawing_report_id") != report["id"]:
        for key in ("drawing_location", "detail_id", "report_bytes", "cost_estimate_bytes", "export_signature"):
            state.pop(key, None)
        state["drawing_report_id"] = report["id"]
    page = state.pop("navigate_to", state.get("report_navigation", "Dashboard"))
    if page not in {*DATA_PAGES, *AREAS, "Inspectie"}:
        page = "Dashboard"
    if page != "Inspectie" and state.pop("drawing_location", None):
        state["drawing_view_generation"] = state.get("drawing_view_generation", 0) + 1
    area = "Project & complex" if page in DATA_PAGES else "Bevindingen" if page == "Inspectie" else page
    if state.get("workspace_area") != area:
        state["workspace_area"] = area
    st.radio("Rapportonderdelen", list(AREAS), key="workspace_area", horizontal=True, width="stretch",
             format_func=lambda k: f":material/{AREAS[k][1]}: {AREAS[k][0]}",
             label_visibility="collapsed", on_change=change_area)
    if page in DATA_PAGES:
        if state.get("data_page") != page:
            state["data_page"] = page
        st.radio("Gegevens bewerken", list(DATA_PAGES), format_func=DATA_PAGES.get,
                 horizontal=True, label_visibility="collapsed", key="data_page", on_change=change_data_page)
        state["last_data_page"] = page
    state["report_navigation"] = page
    return page


def change_data_page():
    open_section(st.session_state["data_page"])


def render_hierarchy_data(context: dict) -> None:
    project = context["project"]
    complex_data = context["complex"]
    can_project = allowed('edit_project', project['id'])
    can_complex = allowed('edit_complex', project['id'])
    with st.form(f"project_data_{complex_data['id']}"):
        st.markdown("#### Project")
        p1, p2 = st.columns([2,1])
        project_name = p1.text_input("Projectnaam", project.get("name", ""), disabled=not can_project)
        project_number = p2.text_input("Projectnummer", project.get("project_number", ""), disabled=not can_project)
        client = st.text_input("Opdrachtgever", project.get("client", ""), disabled=not can_project)
        description = st.text_area("Omschrijving", project.get("description", ""), disabled=not can_project)
        st.markdown("#### Complex")
        c1, c2 = st.columns(2)
        complex_name = c1.text_input("Complexnaam", complex_data.get("name", ""), disabled=not can_complex)
        complex_number = c2.text_input("Complexnummer", complex_data.get("complex_number", ""), disabled=not can_complex)
        address = st.text_input("Adres", complex_data.get("address", ""), disabled=not can_complex)
        c1, c2 = st.columns(2)
        postal_code = c1.text_input("Postcode", complex_data.get("postal_code", ""), disabled=not can_complex)
        city = c2.text_input("Plaats", complex_data.get("city", ""), disabled=not can_complex)
        if st.form_submit_button("Project en complex opslaan", type="primary", disabled=not (can_project or can_complex)):
            if can_project:
                update_project(int(project["id"]), {
                "name": project_name, "client": client, "project_number": project_number, "description": description,
                })
            if can_complex:
                update_complex(int(complex_data["id"]), {
                "name": complex_name, "complex_number": complex_number, "address": address,
                "postal_code": postal_code, "city": city,
                })
            set_flash("Project- en complexgegevens opgeslagen.")
            st.rerun()


def render_report_data(project: dict) -> None:
    with st.form(f"report_data_{project['id']}"):
        c1, c2 = st.columns(2)
        title = c1.text_input("Rapportnaam", project.get("title", ""))
        kenmerk = c2.text_input("Kenmerk", project.get("kenmerk", ""))
        c3, c4, c5 = st.columns(3)
        report_date = c3.text_input("Rapportdatum", project.get("report_date", ""))
        version = c4.text_input("Versie", project.get("version", "0.1"))
        with c5:
            status = editable_select("Status", ["Concept", "Ter controle", "Definitief"], project.get("status", "Concept"))
        st.markdown("#### Inspectie en controle")
        c1, c2 = st.columns(2)
        inspecteur = c1.text_input("Inspecteur(s)", project.get("inspecteur", ""))
        gecontroleerd = c2.text_input("Gecontroleerd door", project.get("gecontroleerd", ""))
        with st.expander("Contactgegevens", icon=":material/contacts:"):
            c1, c2 = st.columns(2)
            opdrachtgever_contact = c1.text_input("Contactpersoon opdrachtgever", project.get("opdrachtgever_contact", ""))
            opdrachtgever_adres = c1.text_area("Adres opdrachtgever", project.get("opdrachtgever_adres", ""), height=90)
            triacon_contact = c2.text_input("Contactpersoon TriaCon", project.get("triacon_contact", ""))
            triacon_email = c2.text_input("E-mail TriaCon", project.get("triacon_email", ""))
        if st.form_submit_button("Rapportgegevens opslaan", type="primary"):
            project.update({
                "title": title, "kenmerk": kenmerk,
                "opdrachtgever_adres": opdrachtgever_adres,
                "opdrachtgever_contact": opdrachtgever_contact, "inspecteur": inspecteur,
                "gecontroleerd": gecontroleerd, "triacon_contact": triacon_contact,
                "triacon_email": triacon_email, "report_date": report_date,
                "version": version, "status": status,
            })
            save_report(project["id"], project, session_user_id())
            set_flash("Rapportgegevens opgeslagen.")
            st.rerun()


def render_general_data(project: dict) -> None:
    rid = project["id"]
    with st.form(f"general_data_{rid}"):
        algemene_omschrijving = st.text_area("Algemene omschrijving complex", project.get("algemene_omschrijving", ""), height=100)
        fields = {}
        for title, items, icon in [
            ("Gebouwgegevens", BUILDING_FIELDS, "apartment"),
            ("Installaties", INSTALLATION_FIELDS, "electrical_services"),
            ("Organisatie", ORGANISATION_FIELDS, "groups"),
            ("Materialen", MATERIAL_FIELDS, "layers"),
        ]:
            with st.expander(title, icon=f":material/{icon}:"):
                fields.update(input_grid(project, items, f"general_{rid}"))
        with st.expander("Onderzoek en uitgangspunten", icon=":material/description:"):
            tekeningen_ontvangen = editable_select("Tekeningen ontvangen", FIELD_OPTIONS["tekeningen_ontvangen"],
                                                   project.get("tekeningen_ontvangen", "geen"), key=f"received_{rid}")
            bezochte_woningen = st.text_area("Bezochte woningen", project.get("bezochte_woningen", ""), height=80)
            beperkingen = st.text_area("Beperkingen", project.get("beperkingen", ""), height=80)
            texts = standard_report_texts()
            st.caption("De vaste teksten uit het Word-sjabloon worden bijgewerkt na opslaan.")
            st.text_area("3.6 Doelstelling van het onderzoek", texts["doelstelling"], height=100, disabled=True)
            preview = texts["uitgangspunten"]
            if tekeningen_ontvangen in {"wel", "geen"}:
                preview = preview.replace("zijn geen tekeningen", f"zijn {tekeningen_ontvangen} tekeningen", 1)
            st.text_area("3.7 Uitgangspunten", preview, height=150, disabled=True)
        if st.form_submit_button("Algemene gegevens opslaan", type="primary"):
            project.update({"algemene_omschrijving": algemene_omschrijving, "bezochte_woningen": bezochte_woningen,
                            "beperkingen": beperkingen, "tekeningen_ontvangen": tekeningen_ontvangen})
            project.update(fields)
            save_report(project["id"], project, session_user_id())
            st.success("Algemene gegevens opgeslagen.")


def render_situation(project: dict) -> None:
    st.caption("Op een iPad kan ‘Maak foto’ de camera openen. Bestaande JPG- of PNG-bestanden kunnen ook worden gekozen.")
    slots = [("voorgevel", "Voorgevel"), ("kopgevel", "Kopgevel"), ("achtergevel", "Achtergevel"), ("luchtfoto", "Luchtfoto / situatietekening")]
    with st.form(f"situation_photos_{project['id']}"):
        uploads = {}
        cols = st.columns(2)
        for i, (key, label) in enumerate(slots):
            with cols[i % 2]:
                current = absolute_photo(project.get(f"photo_{key}"))
                if current:
                    st.image(current, caption=label, width="stretch")
                uploads[key] = st.file_uploader(label, type=["jpg", "jpeg", "png"], key=f"situation_{project['id']}_{key}")
        if st.form_submit_button("Situatiefoto’s opslaan", type="primary"):
            for key, upload in uploads.items():
                path = save_image(upload, project["id"], key)
                if path:
                    project[f"photo_{key}"] = path
            save_report(project["id"], project, session_user_id())
            set_flash("Situatiefoto’s opgeslagen.")
            st.rerun()


def merge_defects(selected_choices: list[dict]) -> dict:
    """Merge multiple defects, consolidating identical requirements/measures."""
    if not selected_choices:
        return {}

    if len(selected_choices) == 1:
        return selected_choices[0]

    # Collect unique subjects
    subjects = list(dict.fromkeys(c.get("onderwerp", "") for c in selected_choices if c.get("onderwerp")))

    # Merge requirements (artikelen)
    artikelen = [c.get("artikel", "") for c in selected_choices if c.get("artikel")]
    unique_artikelen = list(dict.fromkeys(artikelen))

    # Merge measures (maatregelen)
    maatregelen = [c.get("maatregel", "") for c in selected_choices if c.get("maatregel")]
    unique_maatregelen = list(dict.fromkeys(maatregelen))

    # Merge remarks and guidelines (keep all unique)
    remarks = [c.get("opmerking", "") for c in selected_choices if c.get("opmerking")]
    unique_remarks = list(dict.fromkeys(remarks))
    guidelines = [c.get("richtlijn", "") for c in selected_choices if c.get("richtlijn")]
    unique_guidelines = list(dict.fromkeys(guidelines))

    # Collect all defect descriptions
    defects = [c.get("gebrek", "") for c in selected_choices if c.get("gebrek")]

    # Build merged result
    merged = {
        "onderwerp": " / ".join(subjects),
        "gebrek": "\n\n".join(defects),
        "artikel": "\n\n".join(unique_artikelen) if len(unique_artikelen) > 1 else (unique_artikelen[0] if unique_artikelen else ""),
        "maatregel": "\n\n".join(unique_maatregelen) if len(unique_maatregelen) > 1 else (unique_maatregelen[0] if unique_maatregelen else ""),
        "opmerking": "\n\n".join(unique_remarks) if unique_remarks else "",
        "richtlijn": "\n\n".join(unique_guidelines) if unique_guidelines else "",
    }

    return merged


def render_add_finding(project: dict, choices: list[dict]) -> None:
    if not st.session_state.get("drawing_location"):
        st.button("Alle bevindingen", type="tertiary", icon=":material/arrow_back:", on_click=open_section, args=("Bevindingen",))
    st.subheader("Nieuwe bevinding")
    location = st.session_state.get("drawing_location")
    if location and location.get("report_id") != project["id"]:
        location = None
    if location:
        st.info(f"Nieuwe bevinding op tekening {location['number']} · pagina {location['page']}.")
        if st.button("Annuleren en terug naar tekening"):
            st.session_state.pop("drawing_location", None)
            st.session_state["navigate_to"] = "Tekeningen"
            st.rerun()
    finding_type = st.radio("Soort registratie", ["Maatregel", "Overige bevinding"], horizontal=True, key=f"registration_{project['id']}", label_visibility="collapsed")

    # st.multiselect is deliberately used as a searchable combobox. Streamlit
    # renders the search input inside the opened dropdown, which keeps the long
    # standard-defect list out of the page and works well with iPad touch input.
    entry_key = location["event_id"] if location else str(st.session_state.get("finding_entry_generation", 0))
    select_key = f"standard_defects_{project['id']}_{entry_key}"
    labels = ["Vrij invoeren"]
    label_to_choice = {}
    duplicate_count = {}
    for choice in choices:
        base_label = f"{choice.get('onderwerp', 'Onbekend onderwerp')} — {choice.get('gebrek', '')}"
        duplicate_count[base_label] = duplicate_count.get(base_label, 0) + 1
        label = base_label
        if duplicate_count[base_label] > 1:
            label = f"{base_label} ({duplicate_count[base_label]})"
        labels.append(label)
        label_to_choice[label] = choice

    selected_labels = st.multiselect(
        "Standaard gebreken zoeken en selecteren",
        labels,
        accept_new_options=True,
        key=select_key,
        placeholder="Zoek een standaardgebrek of typ een eigen omschrijving…",
        help="Typ om te zoeken of voer een eigen gebrek in en druk op Enter. Meerdere gebreken selecteren blijft mogelijk.",
    )
    selected_choices = [label_to_choice.get(label, {"gebrek": label, "onderwerp": "", "artikel": "", "maatregel": ""}) for label in selected_labels if label != "Vrij invoeren"]

    # Merge selected defects
    merged_choice = merge_defects(selected_choices)

    choice_key = uuid.uuid5(uuid.NAMESPACE_URL, f"{project['id']}:{entry_key}:" + "\x1f".join(selected_labels)).hex[:12]
    prices = unit_price_items()
    prices_by_id = {int(item["id"]): item for item in prices}
    suggested_cost_items = []
    for selected_choice in selected_choices:
        for price_id in suggest_price_ids(selected_choice.get("maatregel", ""), prices):
            if price_id not in suggested_cost_items:
                suggested_cost_items.append(price_id)
    with st.form(f"add_finding_{project['id']}_{entry_key}", clear_on_submit=False):
        st.markdown("#### Indeling en locatie")
        c1, c2, c3 = st.columns([1.25,2,2])
        with c1:
            code_group = editable_select("Codegroep", ["G", "W"], help="G = gemeenschappelijke ruimte, W = woning")
        with c2:
            discipline = editable_select("Werksoort", ["Bouwkundig", "Installatietechnisch", "Organisatorisch"])
        onderwerp = c3.text_input("Onderwerp", value=merged_choice.get("onderwerp", ""), key=f"new_subject_{choice_key}")
        c4, c5, c6 = st.columns(3)
        tekeningnummer = c4.text_input("Tekeningnummer", location["number"] if location else "N.v.t.")
        bouwlaag = c5.text_input("Bouwlaag", location["floor"] if location else "")
        ruimte = c6.text_input("Ruimte(nummer)")
        st.markdown("#### Bevinding en advies")
        gebrek = st.text_area("Gebrek / bevinding", value=merged_choice.get("gebrek", ""), height=100, key=f"new_defect_{choice_key}")
        c7, c8 = st.columns(2)
        aantal = c7.text_input("Aantal")
        afmeting = c8.text_input("Afmeting")
        maatregel_label = "Conclusie / advies" if finding_type == "Overige bevinding" else "Maatregel"
        maatregel = st.text_area(maatregel_label, value=merged_choice.get("maatregel", ""), height=110, key=f"new_measure_{choice_key}")
        with st.expander("Foto’s toevoegen", icon=":material/photo_camera:"):
            p1, p2 = st.columns(2)

            with p1:
                st.write("**Inspectiefoto (voor)**")
                photo_camera = st.camera_input("Maak inspectiefoto met camera", key=f"camera_{project['id']}_{entry_key}")
                photo_upload = st.file_uploader(
                    "Of kies een bestaande inspectiefoto",
                    type=["jpg", "jpeg", "png"],
                    key=f"before_{project['id']}_{entry_key}",
                )

            with p2:
                st.write("**Herstel foto (optioneel)**")
                photo_after = st.file_uploader("Foto na herstel", type=["jpg", "jpeg", "png"], key=f"after_{project['id']}_{entry_key}")
        with st.expander("BBL, richtlijn en opmerking", icon=":material/menu_book:"):
            eis = st.text_area("Eis / artikel BBL", value=merged_choice.get("artikel", ""), height=90, key=f"new_requirement_{choice_key}")
            opmerking = st.text_area("Opmerking", value=merged_choice.get("opmerking", ""), height=80, key=f"new_note_{choice_key}")
            richtlijn = st.text_area("Richtlijn", value=merged_choice.get("richtlijn", ""), height=70, key=f"new_guideline_{choice_key}")
        with st.expander("Kostenraming", icon=":material/euro:"):
            cost_items = st.multiselect(
                "Gekoppelde eenheidsprijzen",
                options=list(prices_by_id),
                default=[price_id for price_id in suggested_cost_items if price_id in prices_by_id],
                format_func=lambda price_id: price_label(prices_by_id[price_id]),
                key=f"new_cost_items_{choice_key}",
                help="De app stelt prijsregels voor op basis van de standaardmaatregel. Controleer of pas de selectie aan.",
            )
            st.caption("De hoeveelheid komt uit Aantal. Wijzig je de maatregel zonder de prijsselectie aan te passen, dan wordt de koppeling opnieuw bepaald bij opslaan. Onzekere koppelingen moet je handmatig aanvullen; ze worden niet als € 0 meegerekend.")
        submitted = st.form_submit_button("Bevinding toevoegen", type="primary")
        if submitted:
            if not gebrek.strip():
                st.error("Vul een gebrek of bevinding in.")
            else:
                before_path = save_image(photo_camera or photo_upload, project["id"], "inspectie")
                after_path = save_image(photo_after, project["id"], "herstel")
                insert_finding(project["id"], {
                    "finding_type": finding_type,
                    "code_group": code_group,
                    "discipline": discipline,
                    "onderwerp": onderwerp,
                    "tekeningnummer": tekeningnummer,
                    "bouwlaag": bouwlaag,
                    "ruimte": ruimte,
                    "eis": eis,
                    "gebrek": gebrek,
                    "aantal": aantal,
                    "afmeting": afmeting,
                    "maatregel": maatregel,
                    "opmerking": opmerking,
                    "richtlijn": richtlijn,
                    "cost_items": encode_price_links(cost_items, maatregel, prices, merged_choice.get('maatregel', ''), suggested_cost_items),
                    "photo_before": before_path or "",
                    "photo_after": after_path or "",
                    "drawing_location": location,
                }, session_user_id())
                st.session_state.pop("drawing_location", None)
                st.session_state["finding_entry_generation"] = st.session_state.get("finding_entry_generation", 0) + 1
                st.session_state.pop("report_bytes", None)
                st.session_state.pop("cost_estimate_bytes", None)
                if location:
                    st.session_state["navigate_to"] = "Tekeningen"
                    st.session_state["drawing_view_generation"] = st.session_state.get("drawing_view_generation", 0) + 1
                else:
                    open_section("Bevindingen")
                    st.session_state.pop(f"query_{project['id']}", None)
                    st.session_state.pop(f"kind_{project['id']}", None)
                set_flash("Bevinding succesvol toegevoegd.")
                st.rerun()


def render_drawings(project: dict) -> None:
    st.subheader("Tekeningen")
    drawings = list_drawings(project["id"])
    if allowed("edit_report", project["project_id"]):
        with st.expander("Tekening inladen", expanded=not drawings, icon=":material/upload_file:"):
            generation = st.session_state.get("drawing_upload_generation", 0)
            with st.form(f"drawing_upload_{project['id']}_{generation}"):
                upload = st.file_uploader("Tekening (PDF, PNG of JPG)", type=["pdf", "png", "jpg", "jpeg"], max_upload_size=40)
                number = st.text_input("Tekeningnummer / naam")
                floor = st.text_input("Bouwlaag van de tekening")
                if st.form_submit_button("Tekening opslaan", type="primary", disabled=not allowed('edit_report', project['project_id'])):
                    if upload is None:
                        st.error("Kies eerst een tekening.")
                    else:
                        try:
                            with st.spinner("Tekening wordt verwerkt…"):
                                ids = import_drawing(upload.getvalue(), upload.name, project["id"], number, floor)
                        except Exception as exc:
                            st.error(f"De tekening kon niet worden ingeladen: {exc}")
                        else:
                            st.session_state[f"selected_drawing_{project['id']}"] = ids[0]
                            st.session_state["drawing_upload_generation"] = generation + 1
                            st.session_state.pop("report_bytes", None)
                            set_flash(f"Tekening opgeslagen ({len(ids)} pagina’s).")
                            st.rerun()
    if not drawings:
        if not allowed("edit_report", project["project_id"]):
            st.info("Dit rapport bevat nog geen tekeningen.")
        return
    by_id = {item["id"]: item for item in drawings}
    drawing_id = st.selectbox("Tekening / pagina", list(by_id), key=f"selected_drawing_{project['id']}",
                             format_func=lambda key: f"{by_id[key]['drawing_number']} · pagina {by_id[key]['page_number']} · {by_id[key]['floor']}")
    drawing = by_id[drawing_id]
    if allowed('export', project['project_id']):
        render_drawing_downloads(drawings, drawing, project)
    generation = st.session_state.get("drawing_view_generation", 0)
    event = show_drawing(drawing, key=f"drawing_view_{project['id']}_{drawing_id}_{generation}")
    if allowed('edit_report', project['project_id']) and event and event.get("event_id") != st.session_state.get("last_drawing_event"):
        st.session_state["last_drawing_event"] = event.get("event_id")
        try:
            x, y = float(event["x"]), float(event["y"])
            if event.get("drawing_id") != drawing_id or not (0 <= x <= 1 and 0 <= y <= 1):
                raise ValueError("Ongeldige plek op de tekening.")
        except (KeyError, TypeError, ValueError):
            st.error("Tik opnieuw op een plek binnen de tekening.")
            return
        st.session_state["drawing_location"] = dict(
            report_id=project["id"], drawing_id=drawing_id, x=x, y=y, event_id=event["event_id"],
            number=drawing["drawing_number"], floor=drawing["floor"], page=drawing["page_number"],
        )
        st.session_state["navigate_to"] = "Inspectie"
        st.rerun()


def render_drawing_downloads(drawings, drawing, project):
    require('export', project['project_id'])
    drawing_id = drawing['id']
    downloads = st.expander("Tekeningen downloaden", icon=":material/download:", key=f"drawing_files_{drawing_id}", on_change="rerun")
    if not downloads.open:
        return
    with downloads:
        st.caption("Inclusief alle opgeslagen rode gebrekscodes. De originele bestanden blijven bewaard. PDF-downloads zijn gerasteriseerd.")
        c1, c2 = st.columns(2)
        c1.download_button("Deze pagina downloaden (PNG)", annotated_image(drawing).getvalue(),
                           file_name=f"tekening-{drawing_id}-bijgewerkt.png", mime="image/png",
                           on_click="ignore", width="stretch")
        c2.download_button("Deze pagina downloaden (PDF)", drawings_pdf([drawing]),
                           file_name=f"tekening-{drawing_id}-bijgewerkt.pdf", mime="application/pdf",
                           on_click="ignore", width="stretch")
        if st.button("Alle tekeningen klaarzetten als PDF", key=f"prepare_drawings_{project['id']}"):
            with st.spinner("Tekeningen met actuele gebrekscodes samenvoegen…"):
                pdf = drawings_pdf(drawings)
            st.download_button("Alle tekeningen downloaden (PDF)", pdf,
                               file_name=f"rapport-{project['id']}-tekeningen-bijgewerkt.pdf",
                               mime="application/pdf", on_click="ignore", width="stretch")


def render_report(project: dict) -> None:
    st.subheader("Rapport en kostenraming", anchor=False)
    with st.expander("Rapportteksten", icon=":material/edit_note:", expanded=not allowed("export", project['project_id'])):
        with st.form(f"report_texts_{project['id']}", border=False):
            samenvatting = st.text_area("Samenvatting", project.get("samenvatting", ""), height=190, disabled=not allowed("edit_report", project["project_id"]))
            conclusie = st.text_area("Conclusie", project.get("conclusie", ""), height=190, disabled=not allowed("edit_report", project["project_id"]))
            gelijkwaardigheid = st.text_area("Gelijkwaardigheidsoplossing", project.get("gelijkwaardigheid", ""), height=100, disabled=not allowed("edit_report", project["project_id"]))
            if st.form_submit_button("Rapportteksten opslaan", type="primary", disabled=not allowed('edit_report', project['project_id'])):
                project.update({"samenvatting": samenvatting, "conclusie": conclusie, "gelijkwaardigheid": gelijkwaardigheid})
                save_report(project["id"], project, session_user_id())
                st.success("Rapportteksten opgeslagen.")
    if not allowed('export', project['project_id']):
        st.info('Je hebt voor dit project geen exportrechten.')
        return
    findings = list_findings(project["id"])
    export_signature = hashlib.sha256(json.dumps(["export-20260924", project, findings], sort_keys=True, default=str).encode()).hexdigest()
    if st.session_state.get('export_signature') != export_signature:
        st.session_state.pop('report_bytes', None)
        st.session_state.pop('cost_estimate_bytes', None)
        st.session_state['export_signature'] = export_signature
    missing = []
    for key, label in [("complexnummer", "complexnummer"), ("complexnaam", "complexnaam"), ("projectadres", "projectadres"), ("inspecteur", "inspecteur")]:
        if not project.get(key):
            missing.append(label)
    if missing:
        st.warning("Nog niet ingevuld: " + ", ".join(missing))
    st.caption(f"{len(findings)} bevindingen in dit rapport. Sla wijzigingen in de rapportteksten op voordat je een bestand maakt.")
    word_column, cost_column = st.columns(2)
    with word_column, st.container(border=True, key="word_panel"):
        st.markdown("#### :material/description: Word-rapport")
        if not TEMPLATE_PATH.exists():
            st.error("De Word-template ontbreekt in de appmap.")
        else:
            if st.button("Word-rapport voorbereiden", width="stretch"):
                with st.spinner("Rapport wordt opgebouwd…"):
                    payload = dict(project)
                    for key in ["photo_voorgevel", "photo_kopgevel", "photo_achtergevel", "photo_luchtfoto"]:
                        payload[key] = absolute_photo(project.get(key))
                    for finding in findings:
                        finding["photo_before"] = absolute_photo(finding.get("photo_before"))
                        finding["photo_after"] = absolute_photo(finding.get("photo_after"))
                    st.session_state.pop("report_bytes", None)
                    try:
                        content = build_report(TEMPLATE_PATH, payload, findings, drawings=report_drawings(project["id"]))
                    except Exception as exc:
                        st.error(f"Het Word-rapport kon niet veilig worden gemaakt: {exc}. De opgeslagen inspectiegegevens blijven behouden.")
                    else:
                        st.session_state.report_bytes = content
                        st.session_state.report_name = f"{project.get('kenmerk') or 'concept'} Rapportage brandveiligheid {project.get('complexnaam') or ''}.docx".strip()
            if st.session_state.get("report_bytes"):
                st.download_button(
                    "Download Word-rapport",
                    data=st.session_state.report_bytes,
                    file_name=st.session_state.get("report_name", "rapportage_brandveiligheid.docx"),
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    type="primary",
                    width="stretch",
                )
                st.caption("Open het document in Microsoft Word en werk de inhoudsopgave bij met Ctrl+A en F9.")

    with cost_column, st.container(border=True, key="excel_panel"):
        st.markdown("#### :material/table_chart: Kostenraming Excel")
        if not COST_TEMPLATE_PATH.exists() or not UNIT_PRICES_PATH.exists():
            st.error("De kostenraming-template of eenheidsprijzenlijst ontbreekt in de appmap.")
        else:
            if st.button("Kostenraming voorbereiden", width="stretch"):
                with st.spinner("Kostenraming wordt opgebouwd…"):
                    content, unresolved = build_cost_estimate(COST_TEMPLATE_PATH, UNIT_PRICES_PATH, dict(project), findings)
                    st.session_state.cost_estimate_bytes = content
                    st.session_state.cost_estimate_unresolved = unresolved
                    st.session_state.cost_estimate_name = f"{project.get('kenmerk') or 'concept'} Kostenraming brandveiligheid {project.get('complexnaam') or ''}.xlsx".strip()
            if st.session_state.get("cost_estimate_bytes"):
                st.download_button(
                    "Download kostenraming Excel",
                    data=st.session_state.cost_estimate_bytes,
                    file_name=st.session_state.get("cost_estimate_name", "kostenraming_brandveiligheid.xlsx"),
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    width="stretch",
                )
                unresolved = int(st.session_state.get("cost_estimate_unresolved") or 0)
                if unresolved:
                    st.warning(f"{unresolved} kostenregel(s) vereisen controle: een ontbrekende koppeling geeft #N/B in Excel; een bronprijs van € 0 blijft € 0. Vul deze regels aan voordat je het totaal gebruikt.")
                else:
                    st.caption("Alle kostenregels zijn gekoppeld aan de eenheidsprijzenlijst 2026.")


@st.cache_data
def building_uri():
    return "data:image/svg+xml;base64," + base64.b64encode((APP_DIR / "assets" / "gebouw.svg").read_bytes()).decode("ascii")


def summary_banner(project, findings):
    image_count = sum(bool(f.get(k)) for f in findings for k in ("photo_before", "photo_after"))
    measures = sum(f["finding_type"] == "Maatregel" for f in findings)
    stats = [
        ("Bevindingen", len(findings), "M8 5H5v16h14V5h-3 M9 3h6v4H9z M9 12h6 M9 16h4"),
        ("Maatregelen", measures, "m3 7 2 2 4-5 M12 7h9 M3 16l2 2 4-5 M12 16h9"),
        ("Overige", len(findings)-measures, "M4 3h16v13H9l-5 5z M8 8h8 M8 12h5"),
        ("Inspectiefoto’s", image_count, "M2 7h5l2-3h6l2 3h5v13H2z M16 13a4 4 0 1 1-8 0 4 4 0 1 1 8 0"),
    ]
    def icon_uri(path):
        icon = ('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="#262362" '
                f'stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"><path d="{path}"/></svg>')
        return "data:image/svg+xml;base64," + base64.b64encode(icon.encode()).decode("ascii")

    blocks = "".join(
        f'<div><img src="{icon_uri(path)}" alt="">'
        f'<div><strong>{count}</strong><span>{label}</span></div></div>' for label, count, path in stats
    )
    site = escape(str(project["complexnaam"]))
    label = " &nbsp;·&nbsp; ".join(escape(str(s)) for s in (project["projectnaam"], project.get("complexnummer")) if s)
    title = escape(str(project["title"]))
    status = escape(str(project.get("status") or "Concept"))
    st.html(f"""<section class="summary">
      <div class="blueprint"><img src="{building_uri()}" alt="">
        <div class="intro"><span class="overline">{label}</span><h2>{site}</h2>
          <div class="reportline"><span>{title}</span><b class="status">{status}</b></div>
        </div>
      </div>
      <div class="stats">{blocks}</div></section>""")


def finding_heading(project, title):
    with st.container(horizontal=True, vertical_alignment="center", key="finding_heading"):
        st.html(f"<h2>{escape(title)}</h2>")
        if allowed("edit_report", project["project_id"]):
            st.button("Nieuwe bevinding", icon=":material/add:", type="primary", on_click=open_section, args=("Inspectie",))


def finding_code(finding):
    return f"{finding['code_group']}.{int(finding['code_number']):02d}"


def finding_rows(findings, prefix):
    with st.container(key=f"{prefix}_rows", gap=None):
        for f in findings:
            code = escape(finding_code(f))
            text = escape(f["gebrek"].strip() or f["onderwerp"] or "Zonder omschrijving")
            location = " · ".join(escape(str(v)) for v in (f["bouwlaag"], f["ruimte"]) if v)
            kind = escape(f["discipline"] or "Overig")
            kind_class = {"Bouwkundig":"build", "Installatietechnisch":"install", "Organisatorisch":"org"}.get(kind, "")
            with st.container(horizontal=True, vertical_alignment="center", key=f"row_{prefix}_{f['id']}", gap="small"):
                st.html(f'<div class="finding-line"><b>{code}</b><div><strong>{text}</strong>'
                        f'<span>{location or "Geen locatie ingevuld"}</span></div>'
                        f'<small class="{kind_class}">{kind}</small></div>')
                st.button(f"Open {finding_code(f)}", icon=":material/chevron_right:", icon_position="right",
                          key=f"open_{prefix}_{f['id']}", type="tertiary",
                          on_click=open_section, args=("Bevindingen", f["id"]))


def empty_findings(project):
    if allowed("edit_report", project["project_id"]):
        message = "Kies ‘Nieuwe bevinding’ of tik een locatie aan op een tekening."
    else:
        message = "De inspecteur heeft nog geen bevindingen opgeslagen."
    st.html(f'<div class="empty"><strong>Nog geen bevindingen</strong><p>{message}</p></div>')


def render_dashboard(context):
    report = context["report"]
    findings = list_findings(report["id"])
    summary_banner(report, findings)
    finding_heading(report, "Recente bevindingen")
    if findings:
        latest = sorted(findings, key=lambda x: (x["updated_at"], x["id"]), reverse=True)[:4]
        finding_rows(latest, "recent")
        st.button("Alle bevindingen", type="tertiary", icon=":material/arrow_forward:", icon_position="right",
                  on_click=open_section, args=("Bevindingen",))
    else:
        empty_findings(report)


def render_findings(project):
    findings = list_findings(project["id"])
    selected = next((f for f in findings if f["id"] == st.session_state.get("detail_id")), None)
    if selected:
        # Keep the previous filters while the user is reading an individual record.
        for key in (f"query_{project['id']}", f"kind_{project['id']}"):
            if key in st.session_state:
                st.session_state[key] = st.session_state[key]
        st.button("Alle bevindingen", icon=":material/arrow_back:", type="tertiary", on_click=open_section, args=("Bevindingen",))
        render_detail(project, selected)
        return
    finding_heading(project, f"Bevindingen ({len(findings)})")
    if not findings:
        empty_findings(project)
        return
    rid = project["id"]
    c1,c2 = st.columns([2,1])
    search = c1.text_input("Zoek bevindingen", label_visibility="collapsed", icon=":material/search:", key=f"query_{rid}",
                           placeholder="Zoek op code, locatie, gebrek of maatregel…").strip().casefold()
    kinds = list(dict.fromkeys(f["discipline"] for f in findings if f["discipline"]))
    kind = c2.selectbox("Filter op werksoort", kinds, index=None, placeholder="Alle werksoorten",
                        label_visibility="collapsed", key=f"kind_{rid}")
    filtered = [f for f in findings if (not kind or f["discipline"] == kind)
                and search in " ".join([finding_code(f)] + [str(f[k] or "") for k in
                ("bouwlaag","ruimte","onderwerp","gebrek","maatregel","tekeningnummer","discipline")]).casefold()]
    if filtered:
        finding_rows(filtered, "result")
    else:
        st.caption("Geen bevindingen gevonden. Pas je zoekterm of werksoort aan.")


def render_detail(project, finding):
    prices = unit_price_items()
    prices_by_id = {int(item["id"]): item for item in prices}
    resolved_prices, missing_links = resolve_price_links(finding, prices)
    stored_cost_items = [int(p['id']) for p in resolved_prices]
    suggested_cost_items = stored_cost_items if finding.get("cost_items") not in (None, '', '[]') else suggest_price_ids(finding.get("maatregel", ""), prices)
    st.subheader(f"{finding_code(finding)} · {finding['onderwerp'] or finding['discipline'] or 'Bevinding'}")
    with st.container(border=True, key="finding_detail"):
        st.write(finding["gebrek"])
        st.caption(" · ".join(x for x in (finding["discipline"],finding["bouwlaag"],finding["ruimte"]) if x))
        for label, key in [("Eis", "eis"), ("Maatregel / advies", "maatregel"), ("Aantal", "aantal"), ("Afmeting", "afmeting"), ("Opmerking", "opmerking"), ("Richtlijn", "richtlijn")]:
            if finding.get(key):
                st.write(f"**{label}**  \n{finding[key]}")
        if suggested_cost_items:
            st.write("**Kostenregels**  \n" + ", ".join(prices_by_id[i]["description"] for i in suggested_cost_items if i in prices_by_id))
        if missing_links and finding.get("finding_type") == "Maatregel":
            st.warning("Controleer de prijskoppeling: " + "; ".join(missing_links))
        if finding.get("photo_before") or finding.get("photo_after"):
            for col, field, caption in zip(st.columns(2), ("photo_before", "photo_after"), ("Inspectie", "Na herstel")):
                path = absolute_photo(finding.get(field))
                if path:
                    col.image(path, caption=caption, width="stretch")
    if allowed("edit_report", project["project_id"]):
        with st.expander("Bevinding bewerken", icon=":material/edit:"):

            with st.form(f"edit_finding_{finding['id']}"):
                e1, e2, e3 = st.columns(3)
                finding_type = e1.selectbox(
                    "Soort registratie", ["Maatregel", "Overige bevinding"],
                    index=["Maatregel", "Overige bevinding"].index(finding.get("finding_type", "Maatregel")),
                    key=f"edit_type_{finding['id']}",
                )
                with e2:
                    code_group = editable_select("Codegroep", ["G", "W"], finding.get("code_group", "G"), key=f"edit_group_{finding['id']}")
                code_number = e3.number_input("Volgnummer", min_value=1, value=int(finding.get("code_number") or 1), step=1, key=f"edit_number_{finding['id']}")
                discipline = editable_select(
                    "Werksoort", ["Bouwkundig", "Installatietechnisch", "Organisatorisch"],
                    current=finding.get("discipline", "Bouwkundig"),
                    key=f"edit_discipline_{finding['id']}",
                )
                onderwerp = st.text_input("Onderwerp", finding.get("onderwerp", ""), key=f"edit_subject_{finding['id']}")
                e4, e5, e6 = st.columns(3)
                tekeningnummer = e4.text_input("Tekeningnummer", finding.get("tekeningnummer", ""), key=f"edit_drawing_{finding['id']}")
                bouwlaag = e5.text_input("Bouwlaag", finding.get("bouwlaag", ""), key=f"edit_floor_{finding['id']}")
                ruimte = e6.text_input("Ruimte(nummer)", finding.get("ruimte", ""), key=f"edit_room_{finding['id']}")
                eis = st.text_area("Eis / artikel BBL", finding.get("eis", ""), key=f"edit_req_{finding['id']}")
                gebrek = st.text_area("Gebrek / bevinding", finding.get("gebrek", ""), key=f"edit_defect_{finding['id']}")
                e7, e8 = st.columns(2)
                aantal = e7.text_input("Aantal", finding.get("aantal", ""), key=f"edit_count_{finding['id']}")
                afmeting = e8.text_input("Afmeting", finding.get("afmeting", ""), key=f"edit_size_{finding['id']}")
                maatregel = st.text_area("Maatregel / advies", finding.get("maatregel", ""), key=f"edit_measure_{finding['id']}")
                cost_items = st.multiselect(
                    "Gekoppelde eenheidsprijzen",
                    options=list(prices_by_id),
                    default=[price_id for price_id in suggested_cost_items if price_id in prices_by_id],
                    format_func=lambda price_id: price_label(prices_by_id[price_id]),
                    key=f"edit_cost_items_{finding['id']}",
                    help="Controleer de koppeling of kies handmatig prijsregels. Wijzig je alleen de maatregel, dan wordt de koppeling bij opslaan opnieuw bepaald.",
                )
                opmerking = st.text_area("Opmerking", finding.get("opmerking", ""), key=f"edit_note_{finding['id']}")
                richtlijn = st.text_area("Richtlijn", finding.get("richtlijn", ""), key=f"edit_guide_{finding['id']}")
                u1, u2 = st.columns(2)
                new_before = u1.file_uploader("Inspectiefoto vervangen", type=["jpg", "jpeg", "png"], key=f"edit_before_{finding['id']}")
                new_after = u2.file_uploader("Herstelfoto vervangen", type=["jpg", "jpeg", "png"], key=f"edit_after_{finding['id']}")
                save_edit = st.form_submit_button("Wijzigingen opslaan", type="primary")
                if save_edit:
                    before_path = save_image(new_before, project["id"], "inspectie") or finding.get("photo_before", "")
                    after_path = save_image(new_after, project["id"], "herstel") or finding.get("photo_after", "")
                    update_finding(finding["id"], {
                        "finding_type": finding_type, "code_group": code_group, "code_number": code_number,
                        "discipline": discipline, "onderwerp": onderwerp, "tekeningnummer": tekeningnummer,
                        "bouwlaag": bouwlaag, "ruimte": ruimte, "eis": eis, "gebrek": gebrek,
                        "aantal": aantal, "afmeting": afmeting, "maatregel": maatregel,
                        "opmerking": opmerking, "richtlijn": richtlijn, "cost_items": encode_price_links(cost_items, maatregel, prices, finding.get('maatregel', ''), suggested_cost_items),
                        "photo_before": before_path, "photo_after": after_path,
                    }, session_user_id())
                    st.session_state.pop("report_bytes", None)
                    st.session_state.pop("cost_estimate_bytes", None)
                    set_flash("Bevinding bijgewerkt.")
                    st.rerun()

    if allowed("delete_finding", project["project_id"]):
        with st.popover("Bevinding verwijderen", icon=":material/delete_outline:"):
            st.write(f"Bevinding {finding_code(finding)} definitief verwijderen?")
            if st.button("Definitief verwijderen", type="primary", key=f"delete_{finding['id']}"):
                delete_finding(finding["id"])
                st.session_state.pop("report_bytes", None)
                st.session_state.pop("cost_estimate_bytes", None)
                open_section("Bevindingen")
                set_flash("Bevinding verwijderd.")
                st.rerun()


def render_readonly_report(project, section):
    require('view', project['project_id'])
    st.info('Je hebt voor dit project alleen leesrechten voor dit onderdeel.')
    if section == 'Inspectie':
        render_findings(project)
    elif section == 'Situatie':
        for key in ('voorgevel', 'kopgevel', 'achtergevel', 'luchtfoto'):
            path = absolute_photo(project.get(f'photo_{key}'))
            if path:
                st.image(path, caption=key, width="stretch")
    else:
        fields = BUILDING_FIELDS + INSTALLATION_FIELDS + ORGANISATION_FIELDS + MATERIAL_FIELDS if section == 'Algemene gegevens' else [(k, k.replace('_', ' ').capitalize()) for k in ('title', 'kenmerk', 'report_date', 'version', 'status', 'inspecteur', 'gecontroleerd', 'opdrachtgever_contact')]
        st.dataframe([{'Gegeven': label, 'Waarde': str(project.get(key, ''))} for key, label in fields], hide_index=True)
        if section == 'Algemene gegevens':
            for key in ('algemene_omschrijving', 'bezochte_woningen', 'beperkingen'):
                st.markdown(f"**{key.replace('_', ' ').capitalize()}**")
                st.write(project.get(key, ''))


def main() -> None:
    set_actor()
    st.set_page_config(page_title="TriaCon · Brandveiligheidsinspectie", page_icon=str(LOGO_PATH), layout="wide")
    st.html(APP_DIR / "assets" / "app.css")
    init_db()
    user = authenticated_user()
    if user is None:
        render_auth_page()
        return
    if user["must_change_password"]:
        with st.container(width=520, key="password_gate"):
            st.warning("Wijzig eerst je tijdelijke wachtwoord. Daarna kun je opnieuw inloggen en de app gebruiken.")
            render_account_controls(user)
        return
    with st.sidebar:
        st.html(f'<img class="brand" src="{logo_data_uri()}" alt="TriaCon">')
        st.html('<div class="side-label">Werkruimte</div>')
        modules = ["Inspecties", "Kwaliteitscontroles", "Quickscan"] + (["Beheer"] if allowed("manage_users") else [])
        if st.session_state.get("active_module") not in modules:
            st.session_state["active_module"] = "Inspecties"
        module = st.radio("Modules", modules, key="active_module", width="stretch", label_visibility="collapsed")
        with st.container(key="account"):
            render_account_controls(user)
    st.html(f'<style>.stApp:has(.st-key-active_module) [data-testid="stHeader"]:after{{background-image:url({logo_data_uri()})}}</style>')
    show_flash()
    if module == "Beheer":
        st.html("<h1>Beheer</h1>")
        render_admin()
        return
    if module != "Inspecties":
        st.html(f'<div class="setup"><span class="overline">In voorbereiding</span><h2>{module}</h2><p>Deze module is nog niet beschikbaar.</p></div>')
        st.button("Naar inspecties", icon=":material/arrow_back:", on_click=lambda: st.session_state.update(active_module="Inspecties"))
        return
    context = directory(user)
    if not context:
        return
    project = context["report"]
    page = report_navigation(project)
    if page in ("Rapportgegevens", "Algemene gegevens", "Situatie", "Inspectie") and not allowed("edit_report", project["project_id"]):
        render_readonly_report(project, page)
        return
    handlers = {
        "Dashboard": lambda: render_dashboard(context),
        "Project & complex": lambda: render_hierarchy_data(context),
        "Rapportgegevens": lambda: render_report_data(project),
        "Algemene gegevens": lambda: render_general_data(project),
        "Situatie": lambda: render_situation(project),
        "Tekeningen": lambda: render_drawings(project),
        "Inspectie": lambda: render_add_finding(project, load_choices()),
        "Bevindingen": lambda: render_findings(project),
        "Rapport": lambda: render_report(project),
    }
    handlers[page]()


if __name__ == "__main__":
    try:
        main()
    except PermissionError as exc:
        st.session_state.pop('report_bytes', None)
        st.session_state.pop('cost_estimate_bytes', None)
        st.error(str(exc))

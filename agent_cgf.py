import os
import re
import requests
import pandas as pd
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from playwright.sync_api import sync_playwright

# Configurazioni e Secrets
EXCEL_FILE = 'COND_CLIENTI.xlsx'
EMAIL_MITTENTE = os.environ.get("EMAIL_MITTENTE")
EMAIL_PASSWORD = os.environ.get("EMAIL_PASSWORD")
EMAIL_DESTINATARIO = os.environ.get("EMAIL_DESTINATARIO")

# Credenziali portale Ansaldo Energia (da impostare come Secrets, MAI nel codice)
AEN_USERNAME = os.environ.get("AEN_USERNAME")
AEN_PASSWORD = os.environ.get("AEN_PASSWORD")
AEN_LOGIN_URL = "https://vendorhub.ansaldoenergia.com/web/index.html"
AEN_HOME_URL = "https://vendorhub.ansaldoenergia.com/esop/guest/home.do"

MESI_IT = ["Gennaio", "Febbraio", "Marzo", "Aprile", "Maggio", "Giugno",
           "Luglio", "Agosto", "Settembre", "Ottobre", "Novembre", "Dicembre"]


def get_session():
    """Crea una sessione HTTP con Header da reale browser per evitare blocchi anti-bot."""
    session = requests.Session()
    session.headers.update({
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
        'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
        'Accept-Language': 'it-IT,it;q=0.9,en-US;q=0.8,en;q=0.7'
    })
    return session


def check_link_status(url, session):
    """Verifica se il link esiste e restituisce codice HTTP 200."""
    try:
        response = session.get(url, timeout=15, verify=False, stream=True)
        return response.status_code == 200
    except Exception:
        return False


def format_date_eur(val):
    """Formatta la data nel formato europeo GG/MM/AAAA."""
    if pd.isna(val) or str(val).strip() == "":
        return ""
    val_str = str(val).strip()
    try:
        dt = pd.to_datetime(val_str, dayfirst=True)
        return dt.strftime('%d/%m/%Y')
    except Exception:
        return val_str


# ---------------------------------------------------------------------------
# ANSALDO ENERGIA (AEN): verifica presenza allegato sul portale VendorHub
# ---------------------------------------------------------------------------
def titolo_atteso_aen(data_val):
    """Ricava es. 'Condizioni Generali e Allegati Ottobre 2026' dalla data in Excel."""
    dt = pd.to_datetime(data_val, dayfirst=True)
    return f"Condizioni Generali e Allegati {MESI_IT[dt.month - 1]} {dt.year}"


def _norm(s):
    return re.sub(r"\s+", " ", s).strip().lower()


def check_aen(titolo_atteso):
    """
    Ritorna (esito, dettaglio):
      esito True   -> allegato atteso presente (INVARIATO)
      esito False  -> allegato atteso assente (VARIAZIONE); dettaglio = documenti trovati
      esito None   -> errore tecnico (login/pagina); dettaglio = messaggio
    """
    if not all([AEN_USERNAME, AEN_PASSWORD]):
        return None, "Credenziali AEN non configurate nei Secrets"

    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            ctx = browser.new_context(ignore_https_errors=True, locale="it-IT")
            page = ctx.new_page()
            page.goto(AEN_LOGIN_URL, timeout=60000, wait_until="networkidle")

            # --- LOGIN (selettori generici: da verificare sul portale reale) ---
            if page.locator("input[type='password']").count() == 0:
                # eventuale link/bottone "Login / Accedi" che apre il form
                for txt in ["Login", "Accedi", "Sign in", "Vendor"]:
                    btn = page.get_by_text(txt, exact=False).first
                    if btn.count():
                        btn.click()
                        page.wait_for_load_state("networkidle")
                        break

            page.locator("input[type='password']").first.wait_for(timeout=20000)
            user_field = page.locator(
                "input[type='text']:visible, input[type='email']:visible, input:not([type]):visible"
            ).first
            user_field.fill(AEN_USERNAME)
            page.locator("input[type='password']").first.fill(AEN_PASSWORD)
            page.keyboard.press("Enter")
            page.wait_for_load_state("networkidle", timeout=60000)

            # --- pagina con gli allegati ---
            page.goto(AEN_HOME_URL, timeout=60000, wait_until="networkidle")

            # testo di pagina + eventuali frame
            testo = page.inner_text("body")
            for fr in page.frames:
                try:
                    testo += "\n" + fr.inner_text("body")
                except Exception:
                    pass

            browser.close()

        testo_n = _norm(testo)

        if _norm(titolo_atteso) in testo_n:
            return True, titolo_atteso

        # allegato atteso assente: cerco quali "Condizioni Generali e Allegati ..." ci sono
        trovati = re.findall(r"condizioni generali e allegati[^\n\r]{0,40}", testo, flags=re.I)
        trovati = sorted(set(t.strip() for t in trovati))
        if trovati:
            return False, " | ".join(trovati)

        # nessun documento simile: probabile login fallito / pagina diversa
        if "password" in testo_n and "login" in testo_n:
            return None, "Login probabilmente non riuscito"
        return False, "Nessun documento 'Condizioni Generali e Allegati' trovato"

    except Exception as e:
        return None, f"Errore verifica AEN: {e}"


# ---------------------------------------------------------------------------
# EMAIL
# ---------------------------------------------------------------------------
def send_email_report(results):
    """Invia il report email riassuntivo in formato tabella HTML."""
    if not all([EMAIL_MITTENTE, EMAIL_PASSWORD, EMAIL_DESTINATARIO]):
        print("[-] Credenziali email non configurate nei Secrets. Invio saltato.")
        return

    aggiornamenti_count = sum(1 for r in results if r['aggiornamento'] and not r.get('errore'))
    errori_count = sum(1 for r in results if r.get('errore'))

    msg = MIMEMultipart()
    msg['From'] = EMAIL_MITTENTE
    msg['To'] = EMAIL_DESTINATARIO

    if aggiornamenti_count > 0:
        msg['Subject'] = f"⚠️ [ALERT] CGF Clienti - {aggiornamenti_count} Possibili Aggiornamenti Rilevati"
    elif errori_count > 0:
        msg['Subject'] = f"❓ [ERRORE] Monitoraggio CGF Clienti - {errori_count} verifiche non riuscite"
    else:
        msg['Subject'] = "✅ [OK] Monitoraggio CGF Clienti - Tutti i link sono Verificati e Invariati"

    body = f"""
    <h2>Report Monitoraggio Condizioni Generali di Fornitura</h2>
    <p>Di seguito l'esito della verifica delle condizioni generali di fornitura:</p>

    <table border="1" cellpadding="8" cellspacing="0" style="border-collapse: collapse; width: 100%; font-family: Arial, sans-serif; font-size: 13px;">
        <thead>
            <tr style="background-color: #2c3e50; color: #ffffff; text-align: left;">
                <th>CLIENTE</th>
                <th>REVISIONE</th>
                <th>DATA CONDIZIONI</th>
                <th>LINK VERIFICATO</th>
                <th>STATO</th>
            </tr>
        </thead>
        <tbody>
    """

    for r in results:
        if r.get('errore'):
            bg_color = "#fff8e5"
            status_label = "❓ ERRORE VERIFICA"
        elif r['aggiornamento']:
            bg_color = "#fdf2f2"
            status_label = "⚠️ RILEVATO AGGIORNAMENTO"
        else:
            bg_color = "#f2f9f2"
            status_label = "✅ INVARIATO"

        if r.get('nota'):
            status_label += f"<br><small>{r['nota']}</small>"

        body += f"""
        <tr style="background-color: {bg_color};">
            <td><b>{r['cliente']}</b></td>
            <td>{r['revisione']}</td>
            <td>{r['data']}</td>
            <td><a href="{r['link']}" target="_blank">Apri Link Documento</a></td>
            <td><b>{status_label}</b></td>
        </tr>
        """

    body += """
        </tbody>
    </table>
    <br>
    <p><i>Nota: per i clienti verificati via link, 'RILEVATO AGGIORNAMENTO' indica che il vecchio link non risponde più (es. 404),
    quindi il cliente potrebbe aver pubblicato una nuova revisione con un URL diverso.
    Per ANSALDO la verifica controlla sul portale VendorHub (previo login) che sia presente l'allegato atteso;
    se è presente un documento diverso, viene indicato nel dettaglio.</i></p>
    """

    msg.attach(MIMEText(body, 'html'))

    try:
        print("[+] Inizio invio email SMTP...")
        server = smtplib.SMTP('smtp.gmail.com', 587)
        server.starttls()
        server.login(EMAIL_MITTENTE, EMAIL_PASSWORD)
        server.send_message(msg)
        server.quit()
        print(f"[OK] Email inviata con successo a: {EMAIL_DESTINATARIO}")
    except Exception as e:
        print(f"[-] Errore invio email SMTP: {str(e)}")


def main():
    requests.packages.urllib3.disable_warnings()

    df = pd.read_excel(EXCEL_FILE)
    results = []
    session = get_session()

    for index, row in df.iterrows():
        cliente = str(row['CLIENTE']).strip()
        revisione = str(row['REVISIONE']).strip()
        data_doc = format_date_eur(row['DATA'])
        link = str(row['LINK']).strip()
        errore = False
        nota = ""

        print(f"[+] Verifica per {cliente}...")

        if "ANSALDO" in cliente.upper():
            # AEN: verifica sul portale che l'allegato atteso sia presente
            titolo = titolo_atteso_aen(row['DATA'])
            esito, dettaglio = check_aen(titolo)
            if esito is None:
                errore = True
                aggiornamento_rilevato = True
                nota = dettaglio
                print(f"    [-] {dettaglio}")
            else:
                aggiornamento_rilevato = not esito
                nota = "" if esito else f"Trovato: {dettaglio}"
        else:
            # Altri clienti: verifica semplice che il link risponda 200
            is_ok = check_link_status(link, session)
            # Se il link NON esiste (is_ok == False) -> c'è stato un aggiornamento
            aggiornamento_rilevato = not is_ok

        results.append({
            'cliente': cliente,
            'revisione': revisione,
            'data': data_doc,
            'link': link,
            'aggiornamento': aggiornamento_rilevato,
            'errore': errore,
            'nota': nota
        })

    send_email_report(results)


if __name__ == "__main__":
    main()

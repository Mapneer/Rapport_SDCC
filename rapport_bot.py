"""Agent Telegram : notes de la semaine -> rapport hebdomadaire Word (modèle SODECOTON)."""
import base64, copy, datetime as dt, hashlib, io, json, logging, os
from pathlib import Path
import docx, httpx
from dotenv import load_dotenv
from telegram import Update
from telegram.ext import Application, CommandHandler, MessageHandler, ContextTypes, filters

ICI = Path(__file__).parent
load_dotenv(ICI / ".env")
MOIS = "Janvier Février Mars Avril Mai Juin Juillet Août Septembre Octobre Novembre Décembre".split()

S = {"type": "string"}
LIGNE = {"type": "object", "properties": {
    "programme": S, "jour": S, "titre": S,
    "realisations": {"type": "array", "items": S},
    "niveau": S, "reste": S, "semaine_suivante": S},
    "required": ["programme", "jour", "titre", "realisations", "niveau", "reste", "semaine_suivante"]}
SCHEMA = {"type": "object", "properties": {
        "lundi": {"type": "string", "description": "Lundi de la semaine du rapport, AAAA-MM-JJ"},
        "lignes": {"type": "array", "items": LIGNE},
        "non_realisees": {"type": "array", "items": S}},
        "required": ["lundi", "lignes", "non_realisees"]}

CONSIGNES = """Tu rédiges le rapport hebdomadaire d'un agent de la SODECOTON.
Tu reçois le brouillon actuel (JSON) et un nouveau message (notes ou correction).
Renvoie le rapport COMPLET mis à jour en JSON.
- Français professionnel et concis, style nominal.
- N'invente rien : pas d'activité, de pourcentage, d'échéance ni de prévision absents des notes. Laisse vide ("") si inconnu.
- Une ligne par projet ou activité (par jour pour une formation).
- programme : nom en MAJUSCULES pour une formation, sinon nom du projet ; jour : ex. "Jour 1 – Lundi 14/12/2026" ou "".
- titre : intitulé facultatif ; realisations : une puce par élément, sans tiret.
- niveau : ex. "100 %" ou "En cours".
Si le brouillon est vide, choisis la semaine : lundi au mercredi = semaine précédente, sinon semaine en cours."""

def periode(debut, fin):
    a = f"{debut.day}" + ("" if debut.month == fin.month else f" {MOIS[debut.month-1]}")
    if debut.year != fin.year: a += f" {debut.year}"
    return f"{a} au {fin.day} {MOIS[fin.month-1]} {fin.year}"

def ecrire(conteneur_p, textes):
    """Remplace le texte de paragraphes en gardant leur mise en forme."""
    modeles = [copy.deepcopy(p._p) for p in conteneur_p.paragraphs]
    tc = conteneur_p._tc
    for p in conteneur_p.paragraphs: tc.remove(p._p)
    for i, (texte, style) in enumerate(textes or [("", 0)]):
        tc.append(copy.deepcopy(modeles[min(style, len(modeles) - 1)]))
        p = conteneur_p.paragraphs[i]
        runs = p.runs
        if runs:
            runs[0].text = texte
            for r in runs[1:]: r._r.getparent().remove(r._r)
            for h in p._p.findall("{*}hyperlink"): p._p.remove(h)
        else:
            p.add_run(texte)

def texte_paragraphe(p, texte):
    if p.runs:
        p.runs[0].text = texte
        for r in p.runs[1:]: r.text = ""

def generer(data):
    lundi = dt.date.fromisoformat(data["lundi"])
    dim = lundi + dt.timedelta(6)
    semaine = periode(lundi, dim)
    d = docx.Document(ICI / "modele.docx")
    t = d.tables[0]
    rows = list(t.rows)
    proto = copy.deepcopy(rows[1]._tr)
    fin = rows[7]._tr                      # "Activités non réalisées"
    ecrire(rows[0].cells[1], [(f"Activités réalisées du {semaine}", 0)])
    ecrire(rows[0].cells[4], [(f"Activités semaine {periode(lundi+dt.timedelta(7), lundi+dt.timedelta(11))}", 0)])
    ecrire(rows[8].cells[0], [(x, 0) for x in data["non_realisees"]])
    for r in rows[1:7]: t._tbl.remove(r._tr)
    for l in data["lignes"]:
        fin.addprevious(copy.deepcopy(proto))
        row = next(r for r in t.rows if r._tr is fin.getprevious())
        c = row.cells
        ecrire(c[0], [(x, i) for i, x in enumerate([l["programme"], l["jour"]]) if x])
        corps = [(l["titre"], 0)] if l["titre"] else []
        corps += [(f"– {x}", 1) for x in l["realisations"]]
        ecrire(c[1], corps)
        for i, k in ((2, "niveau"), (3, "reste"), (4, "semaine_suivante")):
            ecrire(c[i], [(l[k], 0)])
    for p in d.paragraphs:
        if p.text.startswith("Le présent rapport"):
            texte_paragraphe(p, f"Le présent rapport fait état des activités réalisées la semaine du {semaine}")
        elif p.text.startswith("Fait à"):
            texte_paragraphe(p, f"Fait à Garoua, le {dim.day} {MOIS[dim.month-1]} {dim.year}")
    f = io.BytesIO(); d.save(f); f.seek(0)
    f.name = f"RAPPORT_HEBDO_{lundi:%d-%m}_au_{dim:%d-%m-%Y}.docx"
    return f

async def lire_brouillon(bot, chat_id):
    """Le brouillon est le fichier épinglé dans Telegram (le disque de Render s'efface)."""
    epingle = (await bot.get_chat(chat_id)).pinned_message
    if not (epingle and epingle.document and epingle.document.file_name == "brouillon.json"):
        return "vide"
    fichier = await epingle.document.get_file()
    return (await fichier.download_as_bytearray()).decode("utf-8")

async def rediger(notes, ancien, image=None):
    url = ("https://generativelanguage.googleapis.com/v1beta/models/"
           f"{os.getenv('MODELE', 'gemini-3.8-flash')}:generateContent")
    corps = {
        "systemInstruction": {"parts": [{"text": CONSIGNES}]},
        "contents": [{"role": "user", "parts": [{"text":
            f"Date du jour : {dt.date.today()}\nBrouillon : {ancien}\nMessage : {notes}"}]}],
        "generationConfig": {"responseMimeType": "application/json",
                             "responseJsonSchema": SCHEMA}}
    if image:
        donnees, mime = image
        corps["contents"][0]["parts"].append({"inlineData": {
            "mimeType": mime, "data": base64.b64encode(donnees).decode()}})
    async with httpx.AsyncClient(timeout=120) as client:
        rep = await client.post(url, json=corps,
                                headers={"x-goog-api-key": os.environ["GEMINI_API_KEY"]})
    if rep.is_error:
        print(rep.text)
        cause = {400: "demande ou clé invalide", 403: "clé refusée", 404: "modèle introuvable",
                 429: "limite gratuite atteinte, réessayez plus tard",
                 503: "service surchargé, réessayez"}.get(rep.status_code, "erreur du service")
        raise RuntimeError(f"Gemini {rep.status_code} : {cause}")
    parts = rep.json()["candidates"][0]["content"]["parts"]
    return json.loads("".join(p.get("text", "") for p in parts if not p.get("thought")))

def autorise(u): return str(u.effective_user.id) == os.getenv("MON_ID")

async def start(u: Update, c: ContextTypes.DEFAULT_TYPE):
    await u.message.reply_text(f"Votre ID : {u.effective_user.id}\nEnvoyez vos notes. /nouveau = nouvelle semaine.")

async def nouveau(u: Update, c):
    if autorise(u):
        await c.bot.unpin_all_chat_messages(u.effective_chat.id)
        await u.message.reply_text("Brouillon effacé.")

async def message(u: Update, c):
    m = u.message
    if not m: return
    if not autorise(u):
        await m.reply_text(f"Accès refusé. Votre ID : {u.effective_user.id} (à mettre dans MON_ID sur Render).")
        return
    fichier, mime = None, None
    if m.photo:
        fichier, mime = m.photo[-1], "image/jpeg"
    elif m.document and (m.document.mime_type or "") in ("image/jpeg", "image/png", "image/webp", "application/pdf"):
        fichier, mime = m.document, m.document.mime_type
    elif not m.text:
        await m.reply_text("Format non pris en charge. Envoyez du texte, une photo ou un PDF.")
        return
    await u.message.reply_text("Rédaction en cours…")
    try:
        image = None
        if fichier:
            f = await fichier.get_file()
            image = (bytes(await f.download_as_bytearray()), mime)
        notes = m.text or m.caption or "Lis les notes de l'image jointe. N'invente rien si c'est illisible."
        data = await rediger(notes, await lire_brouillon(c.bot, u.effective_chat.id), image)
        fichier = generer(data)
        await u.message.reply_document(fichier, filename=fichier.name, caption="Vérifiez avant envoi.")
        brouillon = io.BytesIO(json.dumps(data, ensure_ascii=False).encode("utf-8"))
        m = await u.message.reply_document(brouillon, filename="brouillon.json",
            caption="Mémoire du bot : ne pas désépingler.", disable_notification=True)
        await c.bot.unpin_all_chat_messages(u.effective_chat.id)
        await m.pin(disable_notification=True)
    except Exception as e:
        logging.exception("Erreur")
        detail = str(e) if isinstance(e, RuntimeError) else type(e).__name__
        await u.message.reply_text(f"Erreur : rapport non généré.\n{detail}\nDétails dans les Logs de Render.")

if __name__ == "__main__":
    logging.basicConfig(level=logging.WARNING)
    app = Application.builder().token(os.environ["TELEGRAM_TOKEN"]).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("nouveau", nouveau))
    app.add_handler(MessageHandler(filters.UpdateType.MESSAGE & ~filters.COMMAND & ~filters.StatusUpdate.ALL, message))
    url = os.getenv("RENDER_EXTERNAL_URL")
    if url:  # sur Render
        secret = hashlib.sha256(os.environ["TELEGRAM_TOKEN"].encode()).hexdigest()
        app.run_webhook(listen="0.0.0.0", port=int(os.getenv("PORT", "10000")),
                        url_path="telegram", webhook_url=f"{url}/telegram", secret_token=secret)
    else:    # sur votre PC
        app.run_polling()

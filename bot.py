import logging
import os
import sys
from datetime import datetime, time

import pandas
import pytz
from openpyxl.worksheet.page import PageMargins
from telegram import InlineKeyboardButton, InlineKeyboardMarkup, Update
from telegram.ext import (
    ApplicationBuilder,
    CallbackQueryHandler,
    CommandHandler,
    ContextTypes,
    MessageHandler,
    filters,
)

# --- Varibile di controllo se la lista è vuota o meno
isEmpty:bool = 1

# --- Logging ---
fileDiLog = os.path.expanduser("~/desktop/bot/bot.log")

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[logging.FileHandler(fileDiLog), logging.StreamHandler(sys.stdout)],
)

logging.info("BOT AVVIATO")


try:
    TOKEN_BOT = "token"

    fuso = pytz.timezone("Europe/Rome")
    ID_ADMIN = [ID_ADMIN]
    codici = ["1", "2", "3", "4"]

    gelaterie = ["Gelateria1", "Gelateria2", "Gelateria3", "Gelateria4"]

    selezioneTemporanea = {}

    # --- Lista gusti ---
    gusti = [
        "GUSTO1", "gusto1",
        "GUSTO2", "gusto2",
    ]

    # --- Gusti stretto (solo i piccoli, indice dispari) ---
    gustiStretto = [f"{gusti[i]} stretto" for i in range(1, len(gusti), 2)]
    tuttiIGusti = gusti + gustiStretto

    # --- Dati condivisi ---
    gruppiUtenti = {}       # userId -> gelateria
    datiGruppo = {g: [0] * len(tuttiIGusti) for g in gelaterie}
    ultimaSelezione = {}    # userId -> ultimo indice gusto selezionato
    cronologiaSelezione = {g: [] for g in gelaterie}

    # --- Tastiere inline ---
    tastiereGelaterie = [
        [
            InlineKeyboardButton(gelaterie[0], callback_data="press_Gelateria1"),
            InlineKeyboardButton(gelaterie[1], callback_data="press_Gelateria2"),
        ],
        [
            InlineKeyboardButton(gelaterie[2], callback_data="press_Gelateria3"),
            InlineKeyboardButton(gelaterie[3], callback_data="press_Gelateria4"),
        ],
    ]

    tastiereGusti = []
    for i in range(0, len(gusti), 2):
        riga = [InlineKeyboardButton(gusti[i], callback_data=f"gusto_{i}")]
        if i + 1 < len(gusti):
            riga.append(InlineKeyboardButton(gusti[i + 1], callback_data=f"gusto_{i + 1}"))
        tastiereGusti.append(riga)
    tastiereGusti.append([InlineKeyboardButton("Togli l'ultimo", callback_data="annulla")])

    # --- Helper: nome del gusto dato l'indice ---
    def nomeGusto(indice: int) -> str:
        if indice >= len(gusti):
            return gustiStretto[indice - len(gusti)]
        return gusti[indice]

    # --- Comandi ---
    async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
        await update.message.reply_text(
            "*ALLA FINE DELL'ORDINE APRI IL RIASSUNTO PER CONFERMARLO*\nPer che gelateria vuoi ordinare?",
            reply_markup=InlineKeyboardMarkup(tastiereGelaterie),
        )

    async def riepilogo(update: Update, context: ContextTypes.DEFAULT_TYPE):
        userId = update.effective_user.id
        gruppo = gruppiUtenti.get(userId)

        if not gruppo:
            await update.message.reply_text("Per favore usa /start per selezionare la gelateria.")
            return

        conteggioGusti = selezioneTemporanea.get(userId, [0] * len(tuttiIGusti))
        righeRiepilogo = []
        aggiunti = set()
        tastiera = []

        # Gusti normali
        for i, quantita in enumerate(conteggioGusti[: len(gusti)]):
            if quantita > 0:
                righeRiepilogo.append(f"🍨 {gusti[i]}: {quantita}")
                if i not in aggiunti:
                    riga = [InlineKeyboardButton(f"❌ {gusti[i]}", callback_data=f"elimina_{i}")]
                    if i % 2 == 1:
                        riga.append(InlineKeyboardButton("Rendi 1 stretto", callback_data=f"stretto_{i}"))
                    tastiera.append(riga)
                    aggiunti.add(i)

        # Gusti stretto
        for j, quantita in enumerate(conteggioGusti[len(gusti) :]):
            if quantita > 0:
                righeRiepilogo.append(f"🍨 {gustiStretto[j]}: {quantita}")
                idx = len(gusti) + j
                if idx not in aggiunti:
                    tastiera.append([
                        InlineKeyboardButton(f"❌ {gustiStretto[j]}", callback_data=f"elimina_{idx}")
                    ])
                    aggiunti.add(idx)

        if not righeRiepilogo:
            await update.message.reply_text("Non hai ancora selezionato nessun gusto!")
            return

        tastiera.append([InlineKeyboardButton("✅ Conferma", callback_data="conferma")])

        testoRiepilogo = f"📋 Selezione TEMPORANEA per {gruppo.upper()}:\n" + "\n".join(righeRiepilogo)
        await update.message.reply_text(testoRiepilogo, reply_markup=InlineKeyboardMarkup(tastiera))

    # --- Gestore bottoni ---
    async def gestoreBottoni(update: Update, context: ContextTypes.DEFAULT_TYPE):
        query = update.callback_query
        await query.answer()
        userId = query.from_user.id
        dati = query.data

        if dati.startswith("press_"):
            gruppo = dati.split("_", 1)[1]
            indiceGruppo = gelaterie.index(gruppo)
            context.user_data["gruppoPendente"] = gruppo
            context.user_data["indiceGruppoPendente"] = indiceGruppo
            tastiIndietro = InlineKeyboardMarkup([[InlineKeyboardButton("🔙 Indietro", callback_data="torna_selezione")]])
            await query.message.reply_text(f"Inserisci il codice per accedere a {gruppo.upper()}:", reply_markup=tastiIndietro)
            return

        if dati == "torna_selezione":
            context.user_data.pop("gruppoPendente", None)
            context.user_data.pop("indiceGruppoPendente", None)
            await query.message.reply_text("Per che gelateria vuoi ordinare?", reply_markup=InlineKeyboardMarkup(tastiereGelaterie))
            return

        if dati.startswith("gusto_"):
            indiceGusto = int(dati.split("_")[1])
            if userId not in selezioneTemporanea:
                selezioneTemporanea[userId] = [0] * len(tuttiIGusti)
            selezioneTemporanea[userId][indiceGusto] += 1
            ultimaSelezione[userId] = indiceGusto
            await query.message.reply_text(f"Aggiunto 1 a {gusti[indiceGusto]} (temporaneo)")
            return

        if dati == "annulla":
            if userId not in selezioneTemporanea or userId not in ultimaSelezione:
                await query.message.reply_text("Nessuna selezione precedente da annullare.")
                return
            ultimoGusto = ultimaSelezione[userId]
            if selezioneTemporanea[userId][ultimoGusto] > 0:
                selezioneTemporanea[userId][ultimoGusto] -= 1
                await query.message.reply_text(f"Rimosso 1 da {gusti[ultimoGusto]} (temporaneo)")
            else:
                await query.message.reply_text(f"Nessuna quantità rimanente di {gusti[ultimoGusto]}")
            return

        if dati.startswith("elimina_"):
            indiceGusto = int(dati.split("_")[1])
            gruppo = gruppiUtenti.get(userId)
            if not gruppo:
                await query.message.reply_text("Per favore usa /start per selezionare chi sei.")
                return
            if selezioneTemporanea[userId][indiceGusto] > 0:
                selezioneTemporanea[userId][indiceGusto] -= 1
                await query.message.reply_text(
                    f"Rimosso 1 da {nomeGusto(indiceGusto)}! Ora: {selezioneTemporanea[userId][indiceGusto]}"
                )
            else:
                await query.message.reply_text("Nessun gusto da rimuovere.")
            return

        if dati.startswith("stretto_"):
            indicePiccolo = int(dati.split("_")[1])
            gruppo = gruppiUtenti.get(userId)
            if not gruppo:
                await query.message.reply_text("Per favore usa /start per selezionare chi sei.")
                return
            indiceStretto = len(gusti) + (indicePiccolo // 2)
            if selezioneTemporanea[userId][indicePiccolo] > 0:
                selezioneTemporanea[userId][indicePiccolo] -= 1
                selezioneTemporanea[userId][indiceStretto] += 1
                await query.message.reply_text(
                    f"1 {gusti[indicePiccolo]} trasformato in {gustiStretto[indicePiccolo // 2]}!"
                )
            else:
                await query.message.reply_text("Non ci sono gusti piccolo da rendere stretto.")
            return

        if dati == "conferma":
            gruppo = gruppiUtenti.get(userId)
            if not gruppo or userId not in selezioneTemporanea:
                await query.message.reply_text("Nessuna selezione da confermare.")
                return
            for i in range(len(tuttiIGusti)):
                datiGruppo[gruppo][i] += selezioneTemporanea[userId][i]
            cronologiaSelezione[gruppo].extend([
                i for i, quantita in enumerate(selezioneTemporanea[userId]) for _ in range(quantita)
            ])
            await query.bot.send_message(chat_id=ID_ADMIN[0], text=f"{gruppo} ha confermato l'ordine")
            selezioneTemporanea[userId] = [0] * len(tuttiIGusti)
            await query.message.reply_text("✅ Ordine confermato!")
            isEmpty = 1
            return

    # --- Stampa giornaliera ---
    async def stampa(context: ContextTypes.DEFAULT_TYPE):
        cartellaExcel = os.path.join(os.getcwd(), "excel")
        cartellaPdf = os.path.join(os.getcwd(), "pdf")
        os.makedirs(cartellaExcel, exist_ok=True)
        os.makedirs(cartellaPdf, exist_ok=True)

        gruppiStampa = ["Gelateria1", "Gelateria2", "Gelateria3"]
        colonne = []
        for gruppo in gruppiStampa:
            colonne.extend([(gruppo, "G"), (gruppo, "P"), (gruppo, "S")])
        multiColonne = pandas.MultiIndex.from_tuples(colonne)

        numGusti = len(gusti) // 2
        dati = []
        for i in range(numGusti):
            riga = []
            for gruppo in gruppiStampa:
                grande = datiGruppo[gruppo][i * 2]
                piccolo = datiGruppo[gruppo][i * 2 + 1]
                stretto = datiGruppo[gruppo][len(gusti) + i]
                riga.extend([grande, piccolo, stretto])
            dati.append(riga)

        nomiGusti = [gusti[i * 2] for i in range(numGusti)]
        df = pandas.DataFrame(dati, columns=multiColonne, index=nomiGusti)
        df.replace(0, "", inplace=True)

        oggi = datetime.now()
        nomeFile = f"lista_{oggi.day}_{oggi.month}_{oggi.year}.xlsx"
        percorsoExcel = os.path.join(cartellaExcel, nomeFile)
        df.to_excel(percorsoExcel, index=True)

        # Formattazione Excel
        from openpyxl import load_workbook
        from openpyxl.styles import Alignment, Border, Font, Side
        from openpyxl.utils import get_column_letter

        wb = load_workbook(percorsoExcel)
        ws = wb.active

        bordo = Border(
            left=Side(style="thin", color="000000"),
            right=Side(style="thin", color="000000"),
            top=Side(style="thin", color="000000"),
            bottom=Side(style="thin", color="000000"),
        )

        for riga in ws.iter_rows():
            for cella in riga:
                cella.border = bordo

        lunghezzaMax = max((len(str(c.value)) for c in ws["A"] if c.value), default=0)
        ws.column_dimensions["A"].width = lunghezzaMax + 2

        for col in range(2, ws.max_column + 1):
            ws.column_dimensions[get_column_letter(col)].width = 6

        for riga in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=2, max_col=ws.max_column):
            for cella in riga:
                if isinstance(cella.value, (int, float)) and cella.value != "":
                    cella.font = Font(bold=True)
                    cella.alignment = Alignment(horizontal="center", vertical="center")

        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 1
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.orientation = "portrait"
        ws.page_margins = PageMargins(left=0.5, right=0.5, top=0.5, bottom=0.5)
        wb.save(percorsoExcel)

        # Conversione PDF tramite LibreOffice
        nomePdf = nomeFile.replace(".xlsx", ".pdf")
        percorsoPdf = os.path.join(cartellaPdf, nomePdf)
        os.system(
            f'/Applications/LibreOffice.app/Contents/MacOS/soffice --headless --convert-to pdf --outdir "{cartellaPdf}" "{percorsoExcel}"'
        )

        await context.bot.send_message(
            chat_id=ID_ADMIN[0],
            text=f"Lista salvata come {percorsoExcel}!\nPDF creato come {percorsoPdf}!",
        )
        os.system(f'lp "{percorsoPdf}"')
        print("Stampa PDF richiesta...")

        # Reset dati
        for gruppo in datiGruppo:
            datiGruppo[gruppo] = [0] * len(datiGruppo[gruppo])
        ultimaSelezione.clear()
        for gruppo in cronologiaSelezione:
            cronologiaSelezione[gruppo].clear()
        
        isEmpty = 0

    # --- Gestore messaggi testuali ---
    async def gestoreMessaggi(update: Update, context: ContextTypes.DEFAULT_TYPE):
        userId = update.effective_user.id
        datiUtente = context.user_data

        if "gruppoPendente" in datiUtente:
            gruppo = datiUtente["gruppoPendente"]
            indiceGruppo = datiUtente["indiceGruppoPendente"]
            codice = update.message.text.strip()

            if codice == codici[indiceGruppo]:
                gruppiUtenti[userId] = gruppo
                ultimaSelezione.pop(userId, None)
                selezioneTemporanea[userId] = [0] * len(tuttiIGusti)
                await update.message.reply_text(
                    f"Codice corretto! Benvenuto in {gruppo.upper()}! Ora scegli i gusti:",
                    reply_markup=InlineKeyboardMarkup(tastiereGusti),
                )
                datiUtente.pop("gruppoPendente")
                datiUtente.pop("indiceGruppoPendente")
            else:
                tastiIndietro = InlineKeyboardMarkup([[InlineKeyboardButton("🔙 Indietro", callback_data="torna_selezione")]])
                await update.message.reply_text("Codice errato. Riprova oppure torna indietro.", reply_markup=tastiIndietro)
            return

        await update.message.reply_text("Usa i pulsanti per selezionare i gusti.")

    # --- Avvio bot ---
    app = ApplicationBuilder().token(TOKEN_BOT).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("riepilogo", riepilogo))
    app.add_handler(CallbackQueryHandler(gestoreBottoni))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, gestoreMessaggi))
    app.job_queue.run_daily(stampa, time=time(hour=22, minute=0, tzinfo=fuso))

    print("✅ Bot in esecuzione...")
    app.run_polling()

except KeyboardInterrupt:
    logging.info("Bot spento manualmente")
except Exception:
    logging.exception("ERRORE, il bot si e' spento")

print("Bot spento")

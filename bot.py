import os
from telegram import Update
from telegram.ext import ApplicationBuilder, CommandHandler, MessageHandler, ContextTypes, filters
from pptx import Presentation
from pptx.util import Inches, Pt

TOKEN = os.environ.get("BOT_TOKEN", "")

def make_slides(text, out="slayt.pptx"):
    prs = Presentation()
    prs.slide_width = Inches(13.33)
    prs.slide_height = Inches(7.5)
    lines = [l.strip() for l in text.split("\n") if l.strip()]
    title = lines[0] if lines else "Slayt"
    # Title slide
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = title
    if len(slide.placeholders) > 1:
        slide.placeholders[1].text = "Telegram Slayt Bot orqali yaratildi"
    # Content slides - 3 lines per slide
    rest = lines[1:] if len(lines) > 1 else ["Matn yuboring, men slayt qilib beraman."]
    for i in range(0, len(rest), 3):
        chunk = rest[i:i+3]
        s = prs.slides.add_slide(prs.slide_layouts[1])
        s.shapes.title.text = f"{title} - {i//3+1}"
        body = s.placeholders[1].text_frame
        body.clear()
        for j, line in enumerate(chunk):
            p = body.paragraphs[0] if j == 0 else body.add_paragraph()
            p.text = "• " + line
            p.font.size = Pt(24)
    prs.save(out)
    return out

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("Salom! Slayt uchun matn yuboring.\nBirinchi qator - sarlavha, keyingilari - matn bo'ladi.")

async def handle_text(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = update.message.text
    await update.message.reply_text("Slayt tayyorlanyapti...")
    path = make_slides(text)
    await update.message.reply_document(document=open(path, "rb"), filename="slayt.pptx")

def main():
    app = ApplicationBuilder().token(TOKEN).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_text))
    app.run_polling()

if __name__ == "__main__":
    main()

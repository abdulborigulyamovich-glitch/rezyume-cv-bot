import telebot
from telebot import types
import json, os, re
from threading import Thread
from flask import Flask
from PIL import Image, ImageDraw
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

TOKEN = os.environ.get("8722009358:AAE-RnQnqtYanxRlWfVT4KaZ5LfiTmayf2I")
ADMIN_ID = 1525759125

bot = telebot.TeleBot(TOKEN)
DATA_FILE = "users_data.json"
app = Flask('')

@app.route('/')
def home():
    return "Rezyume Bot 24/7 faol!"

def keep_alive():
    t = Thread(target=lambda: app.run(host='0.0.0.0', port=int(os.environ.get('PORT', 8080))))
    t.daemon = True
    t.start()

def load_data():
    if os.path.exists(DATA_FILE):
        with open(DATA_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}

def save_data(data):
    with open(DATA_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=4)

PROFESSION_TASKS = {
    "hr": ["Xodimlar bilan ishlash, nomzodlarni saralash va suhbatlar o'tkazish;", "Kadrlar hujjatlarini yuritish, mehnat shartnomalarini rasmiylashtirish;", "Jamoada sog'lom ish muhitini shakllantirish va xodimlar motivatsiyasini oshirish."],
    "buxgalter": ["Buxgalteriya hisobini yuritish, soliq va moliyaviy hisobotlarni o'z vaqtida topshirish;", "Ish haqi, soliqlar va boshqa to'lovlarni aniq hisob-kitob qilish;", "1C dasturi va bank-mijoz tizimlarida professional ishlash."],
    "muhandis": ["Loyiha va texnik hujjatlarni (PTO, chizmalar, smetalar) me'yoriy talablar asosida yuritish;", "Qurilish-montaj ishlarining sifati va belgilangan muddatlarda bajarilishini nazorat qilish;", "Bajarilgan ishlar hajmini (metraj) hisoblash va ijro hujjatlarini topshirish."],
    "pto": ["Texnik ofis (PTO) hujjatlarini tayyorlash, ijro sxemalari va aktlarni rasmiylashtirish;", "Loyiha smeta hujjatlarini tahlil qilish va bajarilgan ishlar hajmini nazorat qilish;", "Buyurtmachi va pudratchi tashkilotlar o'rtasida texnik hujjatlar almashinuvini yuritish."],
    "dasturchi": ["Zamonaviy dasturiy ta'minot va veb-ilovalarni ishlab chiqish hamda qo'llab-quvvatlash;", "Ma'lumotlar bazasi bilan ishlash va tizim xavfsizligini ta'minlash;", "Kod sifatini optimallashtirish va texnik topshiriqlar asosida yangi funksiyalar qo'shish."],
    "sotuvchi": ["Mijozlar bilan professional muloqot o'rnatish va mahsulot/xizmatlarni taqdim etish;", "Savdo rejasini bajarish va yangi mijozlar bazasini kengaytirish;", "Mijozlar ehtiyojlarini tahlil qilish va uzoq muddatli hamkorlikni yo'lga qo'yish."],
    "menejer": ["Ish jarayonlarini samarali rejalashtirish, tashkil etish va jamoani boshqarish;", "Mijozlar va hamkorlar bilan muzokaralar olib borish;", "Belgilangan KPI ko'rsatkichlariga erishish va hisobotlarni tahlil qilish."],
    "haydovchi": ["Transport vositasini xavfsiz va yo'l harakati qoidalariga qat'iy rioya qilgan holda boshqarish;", "Avtomobilning texnik sozligini doimiy nazorat qilish va o'z vaqtida texnik ko'rikdan o'tkazish;", "Yuk yoki yo'lovchilarni belgilangan manzilga aniq va o'z vaqtida yetkazib berish."],
    "oqituvchi": ["Zamonaviy pedagogik texnologiyalar asosida dars mashg'ulotlarini o'tish;", "O'quvchilarning bilim darajasini baholash va individual yondashuvni qo'llash;", "O'quv dasturlari va metodik qo'llanmalarni ishlab chiqish."]
}

def get_auto_duties(prof):
    pl = prof.lower()
    for k, tasks in PROFESSION_TASKS.items():
        if k in pl:
            return "\n".join([f"• {t}" for t in tasks])
    return f"• {prof} yo'nalishi bo'yicha belgilangan vazifalarni sifatli va o'z vaqtida bajarish;\n• Hujjatlar bilan ishlash, ichki tartib-qoidalarga rioya qilish va jamoa bilan samarali hamkorlik;\n• Sohaga oid zamonaviy talablar asosida ish unumdorligini oshirish."

QUESTIONS = [
    "1️⃣ Xush kelibsiz! O'z CV yingizni yaratish uchun lotin alifbosida <b>Ism, Familiya va sharifingizni</b> diqqat bilan xatolarsiz yozing:\n<i>(Masalan: Mamadumarov Abdulbori Gulomjon o'g'li)</i>",
    "2️⃣ Aniq va tiniq tushilgan <b>rasmingizni</b> yuboring (oddiy rasm qilib yuboring):",
    "3️⃣ <b>Mutaxassisligingiz / Kasbingizni</b> yozing:\n<i>(Masalan: HR specialist, Buxgalter, Muhandis PTO, Menejer, Haydovchi)</i>",
    "4️⃣ Qaysi <b>tillarni</b> bilasiz? Har birini yangi qatordan yozing.\n<i>Masalan:\nRus tili - O'rta daraja\nIngliz tili - Oliy darajada</i>",
    "5️⃣ <b>Ma'lumotingizni</b> kiriting (O'rta, O'rta-maxsus yoki Oliy):",
    "6️⃣ Tamomlangan <b>o'quv dargohini</b> kiriting:",
    "7️⃣ <b>Tug'ilgan sanangizni</b> kiriting (<code>14.08.1994</code> formatida):",
    "8️⃣ <b>Oilaviy ahvolingiz</b>:\n<i>(Turmush qurgan, 3 nafar farzandim bor / Turmush qurmagan)</i>",
    "9️⃣ <b>Ish faoliyatingizni</b> ushbu formatda kiriting (Tashkilot nomlari to'liq yozilsin):\n<i>- 2017 - Namangan viloyati Mingbuloq tumani MIB inspektori\n- 2020 - Buxoro viloyati Buxoro shahar \"KOC\" construction loyihachi</i>",
    "🔟 <b>Tug'ilgan manzilingizni</b> ushbu formatda kiriting:\n<i>Namangan viloyati Mingbuloq tumani Dovduq qishlog'i To'psada MFY</i>",
    "1️⃣1️⃣ <b>Telefon raqamingizni</b> kiriting:\n<i>(Masalan: +998901234567 yoki +79990449094)</i>",
    "1️⃣2️⃣ Bog'lanish uchun <b>qo'shimcha ma'lumotlarni</b> kiriting:\n<i>Masalan: Telegram: @ilhaq_11 | E-mail: Abdulborigulyamovich@gmail.com</i>",
    "1️⃣3️⃣ <b>Haydovchilik guvohnomangiz</b> toifasini kiriting:\n<i>Masalan: B, C, D yoki Yo'q</i>"
]

KEYS = ["fullname", "photo", "profession", "languages", "education_level", "institution", "birth_date", "family", "experience", "address", "phone", "contacts", "driver_license"]
TOTAL_STEPS = len(QUESTIONS)

def get_kb(step):
    kb = types.ReplyKeyboardMarkup(resize_keyboard=True)
    if step > 0:
        kb.add("⬅️ Oxirgi ma'lumotni tuzatish")
    kb.add("🔄 Boshidan boshlash")
    return kb
def make_circle_image(img_path, out_path):
    img = Image.open(img_path).convert("RGBA")
    size = min(img.size)
    left, top = (img.width - size) // 2, (img.height - size) // 2
    img = img.crop((left, top, left + size, top + size)).resize((300, 300), Image.LANCZOS)
    mask = Image.new("L", (300, 300), 0)
    ImageDraw.Draw(mask).ellipse((0, 0, 300, 300), fill=255)
    res = Image.new("RGBA", (300, 300), (235, 241, 246, 255))
    res.paste(img, (0, 0), mask=mask)
    res.convert("RGB").save(out_path, "JPEG", quality=95)

def set_bg(cell, color):
    cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color}"/>'))

def set_margins(cell, t=150, b=150, l=150, r=150):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', t), ('bottom', b), ('left', l), ('right', r)]:
        n = OxmlElement(f'w:{m}')
        n.set(qn('w:w'), str(val))
        n.set(qn('w:type'), 'dxa')
        tcMar.append(n)
    tcPr.append(tcMar)

def build_modern_cv(uid, ans):
    doc = Document()
    for sec in doc.sections:
        sec.top_margin = sec.bottom_margin = sec.left_margin = sec.right_margin = Inches(0.4)

    banner = doc.add_table(rows=1, cols=1)
    banner.autofit = False
    banner.columns[0].width = Inches(7.7)
    bc = banner.cell(0, 0)
    set_bg(bc, "2B7BB9")
    set_margins(bc, 180, 180, 200, 200)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = bp.add_run(ans["fullname"].upper())
    r1.bold = True
    r1.font.size = Pt(19)
    r1.font.color.rgb = RGBColor(255, 255, 255)

    bp2 = bc.add_paragraph()
    bp2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r2 = bp2.add_run(ans["profession"].upper())
    r2.font.size = Pt(11)
    r2.font.color.rgb = RGBColor(220, 238, 255)

    mt = doc.add_table(rows=1, cols=2)
    mt.autofit = False
    mt._tbl.tblPr.append(parse_xml(f'<w:tblBorders {nsdecls("w")}><w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/></w:tblBorders>'))
    lc, rc = mt.cell(0, 0), mt.cell(0, 1)
    lc.width, rc.width = Inches(2.5), Inches(5.2)
    set_bg(lc, "EBF1F6")
    set_margins(lc, 180, 180, 160, 160)
    set_margins(rc, 180, 180, 220, 150)

    lp = lc.paragraphs[0]
    lp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    c_path = f"circle_{uid}.jpg"
    if os.path.exists(ans["photo"]):
        make_circle_image(ans["photo"], c_path)
        lp.add_run().add_picture(c_path, width=Inches(1.6))

    for title, val in [("📍 MANZIL:", ans["address"]), ("📞 TELEFON:", ans["phone"]), ("✉️ ALOQA:", ans["contacts"]), ("🎓 MA'LUMOTI:", f"{ans['education_level']}\n({ans['institution']})"), ("🚗 HAYDOVCHILIK GUVOHNOMASI:", ans["driver_license"].upper())]:
        p = lc.add_paragraph()
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(2)
        rt = p.add_run(title)
        rt.bold = True
        rt.font.size = Pt(9.5)
        rt.font.color.rgb = RGBColor(43, 123, 185)
        pv = lc.add_paragraph()
        pv.paragraph_format.space_after = Pt(4)
        pv.add_run(val).font.size = Pt(9.5)

    rpt = rc.paragraphs[0]
    rpt.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ri = rpt.add_run(f"Tug'ilgan sana: {ans['birth_date']}  |  {ans['family']}")
    ri.italic = True
    ri.font.size = Pt(10)

    langs_fmt = "\n".join([f"• {x.strip()}" for x in ans["languages"].split("\n") if x.strip()])
    for head, body in [("TILLAR", langs_fmt), (f"KASBIY YO'NALISH VA VAZIFALAR ({ans['profession'].upper()})", get_auto_duties(ans["profession"])), ("ISH FAOLIYATI", ans["experience"])]:
        h = rc.add_paragraph()
        h.paragraph_format.space_before = Pt(12)
        h.paragraph_format.space_after = Pt(4)
        rh = h.add_run(head)
        rh.bold = True
        rh.font.size = Pt(11.5)
        rh.font.color.rgb = RGBColor(43, 123, 185)
        rc.add_paragraph().add_run(body).font.size = Pt(10)

    safe_name = re.sub(r'[^a-zA-Z0-9_]', '_', ans["fullname"].strip())[:30]
    fname = f"CV_{safe_name}.docx"
    doc.save(fname)
    if os.path.exists(c_path):
        os.remove(c_path)
    return fname

@bot.message_handler(commands=['start'])
def start(m):
    uid = str(m.from_user.id)
    data = load_data()
    if uid in data and 0 < data[uid].get("step", 0) < TOTAL_STEPS:
        s = data[uid]["step"]
        bot.send_message(m.chat.id, f"👋 Qaytganingiz bilan! Kelgan joyimizdan davom etamiz:\n\n{QUESTIONS[s]}", parse_mode="HTML", reply_markup=get_kb(s))
    else:
        data[uid] = {"step": 0, "answers": {}, "waiting_feedback": False}
        save_data(data)
        bot.send_message(m.chat.id, QUESTIONS[0], parse_mode="HTML", reply_markup=get_kb(0))

@bot.message_handler(func=lambda m: m.text == "🔄 Boshidan boshlash")
def restart(m):
    uid = str(m.from_user.id)
    data = load_data()
    data[uid] = {"step": 0, "answers": {}, "waiting_feedback": False}
    save_data(data)
    bot.send_message(m.chat.id, QUESTIONS[0], parse_mode="HTML", reply_markup=get_kb(0))

@bot.message_handler(func=lambda m: m.text == "⬅️ Oxirgi ma'lumotni tuzatish")
def back(m):
    uid = str(m.from_user.id)
    data = load_data()
    if uid in data and data[uid]["step"] > 0:
        data[uid]["step"] -= 1
        s = data[uid]["step"]
        save_data(data)
        bot.send_message(m.chat.id, f"✏️ Qaytadan kiriting:\n\n{QUESTIONS[s]}", parse_mode="HTML", reply_markup=get_kb(s))

@bot.message_handler(content_types=['text', 'photo'])
def handle(m):
    uid = str(m.from_user.id)
    data = load_data()
    if uid not in data:
        return start(m)

    if data[uid].get("waiting_feedback"):
        if m.content_type == 'text':
            u_info = f"👤 {m.from_user.full_name} (@{m.from_user.username or 'yoq'}, ID: {uid})"
            try:
                bot.send_message(ADMIN_ID, f"📩 <b>Yangi taklif/kamchilik!</b>\n\n{u_info}\n\n💬 Xabar:\n{m.text}", parse_mode="HTML")
            except Exception as e:
                print("Admin xato:", e)
            data[uid]["waiting_feedback"] = False
            save_data(data)
            bot.send_message(m.chat.id, "✅ Fikringiz adminga yuborildi! Rahmat!\n\n⏳ <b>Iltimos biroz kuting, sizning CV yingiz tayyorlanmoqda...</b>", parse_mode="HTML")
            return send_final_cv(m.chat.id, uid, data)

    s = data[uid]["step"]
    if s >= TOTAL_STEPS:
        return bot.send_message(m.chat.id, "Yangi CV uchun /start bosing.")

    if s == 1:
        if m.content_type != 'photo':
            return bot.send_message(m.chat.id, "⚠️ Bu formatda kiriting: Oddiy rasm yuboring!")
        f_info = bot.get_file(m.photo[-1].file_id)
        p_path = f"photo_{uid}.jpg"
        with open(p_path, 'wb') as f:
            f.write(bot.download_file(f_info.file_path))
        data[uid]["answers"][KEYS[s]] = p_path
    else:
        if m.content_type != 'text':
            return bot.send_message(m.chat.id, "⚠️ Ma'lumotni matn ko'rinishida yozing!")
        txt = m.text.strip()
        if s == 0 and (re.search(r'[а-яА-ЯёЁ]', txt) or len(txt.split()) < 2):
            return bot.send_message(m.chat.id, "⚠️ Bu formatda kiriting: Faqat lotin harflarida Ism va Familiya yozing!")
        if s == 6 and not re.match(r'^\d{2}\.\d{2}\.\d{4}$', txt):
            return bot.send_message(m.chat.id, "⚠️ Bu formatda kiriting: <code>14.08.1994</code>", parse_mode="HTML")
        if s == 10 and not re.match(r'^\+\d{9,15}$', txt.replace(" ", "")):
            return bot.send_message(m.chat.id, "⚠️ Bu formatda kiriting: <code>+998901234567</code> yoki <code>+79990449094</code>", parse_mode="HTML")
        data[uid]["answers"][KEYS[s]] = txt

    data[uid]["step"] += 1
    ns = data[uid]["step"]
    save_data(data)

    if ns < TOTAL_STEPS:
        bot.send_message(m.chat.id, QUESTIONS[ns], parse_mode="HTML", reply_markup=get_kb(ns))
    else:
        ikb = types.InlineKeyboardMarkup(row_width=1)
        ikb.add(
            types.InlineKeyboardButton("📤 Botni do'stlarga ulashish", switch_inline_query="Oson va tez zamonaviy CV yaratuvchi bot!"),
            types.InlineKeyboardButton("✍️ Kamchilik va takliflarni Adminga yozish", callback_data="write_feedback"),
            types.InlineKeyboardButton("📄 Tayyor CV ni yuklab olish", callback_data="get_cv")
        )
        bot.send_message(m.chat.id, "✅ Barcha ma'lumotlar qabul qilindi!\n\n💡 <b>Bot bo'yicha kamchiliklar va takliflaringizni Adminlarga yozing</b> yoki botni do'stlaringiz bilan ulashing, so'ngra tayyor CV ni yuklab oling:", parse_mode="HTML", reply_markup=ikb)

@bot.callback_query_handler(func=lambda c: c.data == "write_feedback")
def ask_feedback(c):
    uid = str(c.from_user.id)
    data = load_data()
    data[uid]["waiting_feedback"] = True
    save_data(data)
    bot.send_message(c.message.chat.id, "✍️ Bot ishlashi bo'yicha kamchilik yoki takliflaringizni yozib yuboring (xabaringiz to'g'ridan-to'g'ri adminga boradi va darhol CV yingiz yuklanadi):")

@bot.callback_query_handler(func=lambda c: c.data == "get_cv")
def make_cv_btn(c):
    uid = str(c.from_user.id)
    data = load_data()
    if len(data.get(uid, {}).get("answers", {})) < TOTAL_STEPS:
        return bot.answer_callback_query(c.id, "Ma'lumotlar to'liq emas!")
    bot.edit_message_text("⏳ <b>Iltimos biroz kuting, sizning CV yingiz tayyorlanmoqda...</b>", c.message.chat.id, c.message.message_id, parse_mode="HTML")
    send_final_cv(c.message.chat.id, uid, data)

def send_final_cv(chat_id, uid, data):
    ans = data[uid]["answers"]
    fname = build_modern_cv(uid, ans)
    with open(fname, "rb") as f:
        bot.send_document(chat_id, f, caption="🎉 Sizning zamonaviy Rezyumengiz (CV) tayyor! Yangi CV yaratish uchun /start bosing.", reply_markup=types.ReplyKeyboardRemove())
    for p_del in [fname, ans.get("photo", "")]:
        if p_del and os.path.exists(p_del):
            os.remove(p_del)
    data[uid]["step"] = 0
    data[uid]["waiting_feedback"] = False
    save_data(data)
keep_alive()
print("ZAMONAVIY REZYUME BOT 24/7 REJIMIDA ISHGA TUSHDI!")
bot.infinity_polling()


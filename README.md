# RIO va RIATM Samarqand filiali — Pullik xizmat Buxgalteriya tizimi

**RIO va RIATM Samarqand filiali** pullik tibbiy xizmatlar, ko‘riklar va operatsiyalar bo‘yicha kassa hisobotlarini avtomatik tahlil qiluvchi, tozalovchi va uzoq muddatli lokal arxiv yurituvchi desktop ilova.

## Asosiy imkoniyatlar

* **Avtomatik filtrlash va tozalash:**
  * Apteka va sarflov materiallarini (`Xizmat guruhi` va `Xizmat toifasi` bo‘sh bo‘lgan qatorlar: *shprits, vata, spirt, perchatki, dori-darmonlar* va h.k.) avtomatik chiqarib tashlaydi.
  * Koyka fondi / servis xizmatlarini (*"da qolish"*, *"Ovqat bilan"*, *"Сервис"*, *"Беременным"*) hisobotga aralashtirmaydi.
* **Nomlarni birxillashtirish:**
  * Xizmat nomlaridagi krillcha va lotincha yozuv farqlarini (*masalan: `Гистологик текширув` → `Gistologik tekshiruv`, `A L T` → `ALT`, `A S T` → `AST`*) yagona standartga keltirib jamlaydi.
  * Mutaxassisligi ko‘rsatilmagan xodimlarni boshqa qatorlaridagi ma’lumot asosida aniqlaydi yoki tegishli guruhga (`Laborant`) biriktiradi.
* **Aniq hisob-kitob:**
  * Bajarilgan ko‘rik/operatsiya sonini **Z ustun (`Miqdori`)** bo‘yicha, tushum summasini esa **AB ustun (`Toʻlangan`)** bo‘yicha hisoblaydi.
  * Hisobotlarni **Mutaxassislik → Shifokor FIOsi → Ko‘rik/Xizmat nomi** iyerarxiyasida ko‘rsatadi.
* **Davriy jamlanma hisobotlar va eksport:**
  * Oylik hisobotlar (Yanvar–Dekabr).
  * **6 oylik** (Yanvar–Iyun), **9 oylik** (Yanvar–Sentabr) va **Yillik (12 oylik)** jamlanma hisobotlar.
  * Tanlangan hisobotni tayyor **`.xlsx`** formatida eksport qilish.
* **10 yillik lokal arxiv va zaxira nusxa:**
  * Ma’lumotlar kompyuterda lokal **`SQLite` (`kassa_arxiv.db`)** bazasida saqlanadi, internet talab qilmaydi.
  * Har safar yangi oy fayli yuklanganda `Zaxira_nusxalar/` papkasiga avtomatik zaxira nusxa yaratiladi.

## Loyiha tuzilmasi

```text
RIO_va_RIATMSF_Bugalteriya_Pullik/
├── main.py              # Dasturning asosiy kodi
├── logo.png             # Muassasa logotipi
├── README.md            # Loyiha yo'riqnomasi
├── .gitignore           # Git'ga yuklanmaydigan fayllar ro'yxati
├── kassa_arxiv.db       # Lokal baza (ishga tushganda avtomatik yaratiladi)
└── Zaxira_nusxalar/     # Avtomatik zaxira nusxalar papkasi
```

## O‘rnatish va ishga tushirish

1. Kerakli kutubxonalarni o‘rnating:

```bash
pip install pyside6 pandas openpyxl pyinstaller
```

2. Dasturni Python orqali ishga tushirish:

```bash
python main.py
```

3. Mustaqil `.exe` fayl yig‘ish:

```bash
pyinstaller --noconsole --onefile --name="RIO_RIATMSF_Bugalteriya_Pullik_Kassa" main.py
```

Yaratilgan `.exe` fayl `dist/` papkasida paydo bo‘ladi. Uni ishlatishda yonida `logo.png` turishi tavsiya etiladi.

## Tizimga kirish (Lokal)

Kirish oynasida tizim uchun belgilangan lokal login va parol orqali kiriladi. Boshqa kompyuterga ko‘chirishda `RIO_RIATMSF_Bugalteriya_Pullik_Kassa.exe`, `logo.png`, `kassa_arxiv.db` va `Zaxira_nusxalar/` fayllarini birga ko‘chiring.

## Eslatma

* Repozitoriyaga **haqiqiy kassa Excel fayllari**, **`kassa_arxiv.db`** va **shaxsiy/maxfiy ma’lumotlar** yuklanmasligi kerak.
* Hisobotlarni tasdiqlashdan oldin har bir oyning kirish va chiqish raqamlarini kassa hujjati bilan solishtirib boring.

# O‘zbek alifbosi Google Docs va Sheets | Uzbek alphabet converter Google Apps Script

Google Docs hujjati yoki Google Sheets jadvalidagi o‘zbek matnini Oʻ/Gʻ/Sh/Ch ↔ Ö/Ğ/Ş/Ç harflariga o‘girish uchun bog‘langan Google Apps Script moduli. Alohida server, kengaytma do‘koni yoki API kaliti kerak emas.

[Faylni yuklab olish / Download google-office.gs](https://github.com/ja7eg/uz-alifbo-google-office/raw/refs/heads/main/google-office.gs) · [ZIP](https://github.com/ja7eg/uz-alifbo-google-office/archive/refs/heads/main.zip)

## 2027-yildagi alifbo o‘zgarishi / 2027 Uzbek alphabet reform

O‘zbekistonning [2026-yil 21-oktabrdagi O‘RQ–1184-son Qonuni](https://lex.uz/uz/docs/8548754) lotin alifbosiga o‘zgartirish kiritadi. [My.gov.uz rasmiy izohi](https://my.gov.uz/uz/news/772fd9f1-3bfc-4be3-9b1b-049445379b87) bo‘yicha kuchga kirish sanasi 2027-yil 22-aprel. Bu mustaqil dasturiy vosita, rasmiy davlat xizmati emas; eski rasmiy hujjatlar avtomatik ravishda kuchini yo‘qotmaydi.

| Eski / Old | Yangi / New | Misol |
| --- | --- | --- |
| Oʻ / oʻ | Ö / ö | Oʻzbekiston → Özbekiston |
| Gʻ / gʻ | Ğ / ğ | Gʻolib → Ğolib |
| Sh / sh | Ş / ş | Shahar → Şahar |
| Ch / ch | Ç / ç | Chiroyli → Çiroyli |

## Imkoniyatlari

- Google Docs: hujjat body, header/footer va ichki matn elementlarini ko‘rib chiqadi.
- Google Sheets: tanlangan diapazonda matn qiymatlarini o‘giradi.
- `onOpen` orqali “O‘zbek alifbosi” menyusi, ikki yo‘nalish belgilanadi.
- Eski→yangi sof matn funksiyasida URL va email uchun token himoyasi mavjud.

> **Muhim: Google Sheets'ning joriy kodi formula kataklarini aylantirish siklida o‘tkazadi, lekin oxirida butun diapazonga `setValues(values)` yozadi. Natijada formula qiymatga aylanib qolishi mumkin. Formulali diapazonlarda ishlatmang; nusxa va faqat matnli diapazondan foydalaning.** Docs'dagi bevosita replaceText ham barcha URL/registr holatlarini himoya qilishiga kafolat yo‘q.

## O‘rnatish / Quick start

1. Google Docs yoki Sheets hujjat nusxasini yarating.
2. Extensions → Apps Script ochib, `google-office.gs` mazmunini qo‘ying va Save bosing.
3. Hujjatni yangilang; “O‘zbek alifbosi” menyusidan kerakli yo‘nalishni tanlang.
4. Natijani tekshiring va Apps Script so‘raydigan ruxsatlarni ko‘rib chiqing.

## FAQ

**Google Docs uchun o‘zbekcha transliteratsiya scripti bormi?** Ushbu bog‘langan Apps Script lotin alifbosining ikki variantini harf darajasida almashtiradi; kirill → lotin tarjimoni emas.

**Google Sheets formulalarini saqlaydimi?** Hozir bunga kafolat yo‘q. Yuqoridagi kod ogohlantirishini o‘qing. Desktop Excel uchun [VBA variant](https://github.com/ja7eg/uz-alifbo-excel) formula kataklarini alohida o‘tkazib yuboradi.

**Tekshirildimi?** JavaScript sof matn konvertorining eski→yangi 3 va yangi→eski 1 namunasi manba asosida Node.js'da o‘tdi; haqiqiy Google Docs/Sheets integratsiyasi tekshirilmagan.

## Boshqa variantlar / Related projects

- [Microsoft Word VBA](https://github.com/ja7eg/uz-alifbo-word)
- [Microsoft Excel VBA](https://github.com/ja7eg/uz-alifbo-excel)
- [Google Docs / Sheets Apps Script](https://github.com/ja7eg/uz-alifbo-google-office)
- [Brauzer konverteri / Web converter](https://github.com/ja7eg/uz-alifbo-web)
- [Barcha vositalar / Office toolkit](https://github.com/ja7eg/uz-alifbo-office)

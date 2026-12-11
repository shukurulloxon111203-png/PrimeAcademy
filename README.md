# PrimeAcademy CRM

PrimeAcademy — o'quv markazini boshqarish tizimi. Railway uchun Node.js 22 va o'rnatilgan SQLite (`node:sqlite`) asosida ishlaydi. Tashqi npm kutubxonalarini o'rnatish talab qilinmaydi.

## Mavjud modullar

- Bosh sahifa va asosiy ko'rsatkichlar
- O'quvchilar, guruhlar, kurslar va o'qituvchilar
- Davomatni belgilash va ota-onalarga Telegram xabarlari
- Oylik to'lovlar, qarzdorlar va eslatmalar
- Hisobotlar, Excel/CSV import va JSON zaxira nusxasi
- Administrator login/paroli va filial sozlamalari

## Mahalliy ishga tushirish

Talab: Node.js **22.13 yoki undan yuqori**.

```bash
npm start
```

Dastur odatda `http://localhost:8080` manzilida ochiladi. Portni `PORT` muhit o'zgaruvchisi bilan almashtirish mumkin.

## Railway deploy

1. Ushbu arxivni oching va loyiha fayllarini GitHub repository ildiziga (root) yuklang.
2. Railway’da shu GitHub repository bilan bog'langan Node.js servisidan foydalaning.
3. Servisga Railway Volume biriktiring va **Mount Path** qiymatini `/data` qilib belgilang.
4. Railway deploy jarayonini bajaring. Start komandasi `npm start` (`node --disable-warning=ExperimentalWarning server.js`).

Ilova ma'lumotlar bazasini `RAILWAY_VOLUME_MOUNT_PATH` orqali aniqlangan papkada, Railway Volume `/data` ga ulangan bo'lsa `/data/prime.db` faylida saqlaydi. Railway Volume bo'lmasa, ma'lumotlar doimiy saqlanishi kafolatlanmaydi.

## Muhim texnik izohlar

- Ishlayotgan production interfeysi `server.js` ichidagi ichki `ASSETS` obyektidan uzatiladi. Dizayn yangilanishi shu frontend uslublariga qo'shilgan; API, SQLite jadvallari va biznes mantiqi o'zgartirilmagan.
- Node.js `node:sqlite` moduli ishlatiladi; shu sababli Node.js 22.13+ talab qilinadi.
- Telegram bot tokeni administrator Sozlamalari orqali kiritiladi va SQLite bazasida saqlanadi. Tokenni GitHub'ga yoki ochiq fayllarga yozmang.
- Zaxira nusxasini muntazam ravishda Sozlamalar bo'limidan JSON formatida yuklab oling. Volume doimiy disk bo'lsa ham, alohida backup zarur.
- `.db`, `.env`, `node_modules` va mahalliy ma'lumotlar GitHub'ga yuklanmasligi kerak.

## Dizayn yangilanishi

PrimeAcademy Pro Design: to'q ko'k navigatsiya paneli, och fon, ko'k-indigo aksentlar, yaxshilangan kartalar, jadvallar, formalar va mobil navigatsiya. Barcha interfeys matnlari o'zbek lotin yozuvida qoladi.


### Dizayn yangilanishi — Blue Dark v3

- Chap navigatsiya paneli o‘rtacha to‘q ko‘k gradientga o‘tkazildi.
- Faol menyu yorqin ko‘k gradient bilan ajratildi.
- Asosiy ish maydoni och ko‘kimtir fon va oq kartalarda saqlandi.
- Mavjud CRM funksiyalari, API va SQLite ma’lumotlar bazasi mantiqi o‘zgartirilmadi.

### Dizayn yangilanishi — Bordo-Oltin (Prime brend)

- Chap panel to'q bordo gradientga o'tkazildi, menyu yozuvlari va ikonkalar oltin rangda.
- Panel tepasida PrimeAcademy gerbi (`/crest.png`), "PRIME ACADEMY" yozuvi va "Bilim kelajakka yo'l ochadi!" shiori.
- Faol menyu oltin gradient bilan ajratiladi; asosiy tugmalar va "Tezkor amallar" kartasi bordo rangda.
- API, SQLite bazasi va biznes mantiqi o'zgartirilmadi.

### O'qituvchi kabineti

- Administrator **O'qituvchilar** bo'limida o'qituvchiga login va parol beradi. Loginni o'chirsa yoki "Faol" belgisini olib tashlasa, o'qituvchi tizimga kira olmaydi.
- O'qituvchi o'sha kirish sahifasidan o'z logini bilan kiradi va faqat o'ziga biriktirilgan guruhlarni ko'radi:
  - **Guruhlarim** — guruhlar, bugungi davomat holati va shu oy to'lamaganlar soni;
  - **Davomat** — bugungi va oxirgi 7 kun davomatini belgilash (ota-onaga Telegram xabari bugungi sana uchun avvalgidek ketadi);
  - **To'lov holati** — har bir o'quvchi uchun "To'lagan", "Qisman" yoki "To'lamagan" belgisi.
- O'qituvchiga summalar, oylik daromad, qarzdorlik miqdori, hisobotlar, sozlamalar va boshqa guruhlar ko'rinmaydi. Cheklovlar serverda ham tekshiriladi.
- Parol o'zgartirilsa, o'qituvchining eski sessiyasi avtomatik yopiladi.
- Mavjud baza avtomatik yangilanadi (`teachers` jadvaliga `username`, `pass_hash` ustunlari qo'shiladi), eski ma'lumotlar saqlanadi.
- Login urinishlari endi IP bilan birga login bo'yicha ham cheklanadi.

### Telefon ilovasi (Android va iPhone)

Sayt endi telefonga ilova sifatida o'rnatiladi (PWA). App Store yoki Google Play kerak emas.

- **Android (Chrome):** saytga kirilganda pastda "PrimeAcademy ilovasi — O'rnatish" oynasi chiqadi. "O'rnatish" bosilsa, telefon tasdiq so'raydi va ikonka ekranga qo'shiladi.
- **iPhone/iPad (Safari):** Apple o'rnatish tugmasiga ruxsat bermaydi, shuning uchun yo'riqnoma chiqadi:
  - iOS 26 va yangi: **⋯ (uch nuqta) → Ulashish → pastga suring → Ekranga qo'shish → Qo'shish**;
  - eski iOS: **Ulashish → pastga suring → Ekranga qo'shish → Qo'shish**;
  - Telegram, Instagram ichida yoki iPhone'dagi Chrome'da ochilsa — "Safari'da oching" degan ogohlantirish va "Havolani nusxalash" tugmasi chiqadi.
- Yo'riqnomani yopib qo'ygan foydalanuvchiga `https://SAYT/#install` havolasini yuborsangiz, u qayta chiqadi.
- "Keyinroq" yoki ✕ bosilsa, taklif 7 kun chiqmaydi. Ilova ichidan ochilganda umuman chiqmaydi.
- O'rnatilgan ilova brauzer satrisiz, to'liq ekranda ochiladi. Ikonka — bordo fondagi PrimeAcademy gerbi.
- Internet yo'q bo'lsa, yuqorida qizil ogohlantirish chiqadi. Ma'lumotlar hech qachon keshlanmaydi, har doim serverdan olinadi.
- Kod yangilanganda (Railway deploy) ilova keyingi ochilishda yangi versiyani o'zi oladi.

**Muhim:** o'rnatish faqat **HTTPS** manzilda ishlaydi. Railway manzili (`https://...up.railway.app`) bunga mos.

### SMS xabarnoma (Eskiz.uz) va o'qituvchi o'quvchi qo'shishi

**Sozlash (admin → Sozlamalar → "SMS xabarnoma"):**
1. eskiz.uz'da hisob oching va balansni to'ldiring.
2. Eskiz email va parolini kiriting, "Saqlash" ni bosing — yuqorida "Ulangan · balans" chiqadi.
3. Ikkala shablonni (admin va o'qituvchi) my.eskiz.uz → "SMS shablonlar" bo'limida moderatsiyaga yuboring. Eskiz faqat tasdiqlangan matnni yuboradi. Test rejimida faqat "Bu Eskiz dan test" matni ketadi ("Test SMS yuborish" tugmasi shuni yuboradi).
4. Shablon o'zgaruvchilari: `{ism}` — o'quvchi ismi, `{oy}` — oy(lar), `{summa}` — qarz summasi (faqat admin shablonida), `{markaz}` — markaz nomi.

**Kim nima qila oladi:**
- **Admin:** Qarzdorlar oynasida "SMS yuborish" — barcha qarzdorlarning ota-onasiga, qarz summasi bilan. "SMS tarixi" — oxirgi 100 ta SMS.
- **O'qituvchi:** "To'lov holati" sahifasida o'z guruhidagi to'lamagan/qisman to'laganlarni belgilab SMS yuboradi (summasiz shablon). Kunlik limit Sozlamalarda (standart 30 ta).
  "Guruhlarim" kartasidagi **✉️ Qarzdorlarga SMS** tugmasi shu guruhning to'lamaganlarini darhol ochadi. SMS ulanmagan bo'lsa ham bu bo'lim ko'rinadi va sababi yoziladi.
- **O'qituvchi:** "Guruhlarim" sahifasida o'z guruhiga o'quvchi qo'shadi, "O'quvchilar" tugmasi orqali ism, telefon, ota-ona va izohni tahrirlaydi. Chegirma, to'lov va o'chirishni faqat admin qiladi. O'qituvchi qo'shgan o'quvchi admin ro'yxatida "O'qituvchi qo'shgan" belgisi bilan ko'rinadi.
- Ikkala ruxsatni admin Sozlamalarda o'chirib qo'yishi mumkin.

**Himoya:** bitta o'quvchiga kuniga faqat 1 ta SMS ketadi (admin yoki o'qituvchidan qat'i nazar). SMS ota-ona telefoniga, u bo'lmasa o'quvchi telefoniga yuboriladi. Eskiz paroli va tokeni zaxira nusxaga tushmaydi.

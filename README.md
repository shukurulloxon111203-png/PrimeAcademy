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

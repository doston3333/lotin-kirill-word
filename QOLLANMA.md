# Word uchun «Lotin ↔ Кирилл»

Word ichida oʻzbekcha matnni kirill, lotin (oʻ, sh) va yangi lotin (ö, ş) alifbolari oʻrtasida oʻgiradi.
Qalin, qiya harflar, rang va shriftlar oʻz joyida qoladi.

## Oʻrnatish (bir marta)

### 1-yoʻl: Word brauzerda (office.com) — bepul, litsenziya kerak emas

1. **office.com** saytiga kiring. Microsoft hisobingiz boʻlmasa, bepul oching (Outlook/Hotmail pochtasi ham boʻladi).
2. **Word** ni oching va hujjatingizni yuklang (**Upload** / **Yuklash**).
3. Ushbu faylni yuklab oling: **https://doston3333.github.io/lotin-kirill-word/manifest.xml**
4. Word'da **Home (Bosh sahifa)** → **Add-ins (Qoʻshimchalar)** → **More Settings** ni bosing.
5. Ochilgan oynada **Upload My Add-in** → **Browse** → yuklab olingan `manifest.xml` ni tanlang → **Upload**.

Bu bir marta qilinadi. Brauzer tarixi (kesh) tozalansa yoki boshqa brauzer ochilsa, 3–5-qadamlarni qayta bajaring.

Tayyor hujjatni kompyuterga olish: **File (Fayl)** → **Save As (Saqlash)** → **Download a copy (Nusxasini yuklab olish)**.
Bu `.docx` faylni oddiy Word'da ochish mumkin.

### 2-yoʻl: kompyuterdagi Word (Microsoft 365 yoki Office 2021 va undan yangi)

Word 2016 va 2019 bu qoʻshimchani ishlata olmaydi.

#### Windows

1. Ushbu faylni yuklab oling: **https://doston3333.github.io/lotin-kirill-word/install-windows.cmd**
2. Yuklangan faylni ikki marta bosing. Windows «Windows protected your PC» deb ogohlantirsa,
   **More info** → **Run anyway** ni bosing.
3. «Tayyor!» yozuvi chiqqach, istalgan tugmani bosing.
4. Word'ni toʻliq yopib, qayta oching.

#### Mac

1. **Terminal** dasturini oching (Launchpad → «Terminal» deb qidiring).
2. Quyidagi qatorni nusxalab, Terminal'ga qoʻying va **Enter** ni bosing:

   ```
   mkdir -p ~/Library/Containers/com.microsoft.Word/Data/Documents/wef && curl -fsSL -o ~/Library/Containers/com.microsoft.Word/Data/Documents/wef/lotin-kirill.xml https://doston3333.github.io/lotin-kirill-word/manifest.xml
   ```

3. Word'ni toʻliq yopib (⌘Q), qayta oching.

## Ishlatish

1. **Bosh sahifa (Home)** boʻlimining oʻng tomonidagi **Lotin ↔ Кирилл** tugmasini bosing.
   Tugma koʻrinmasa: **Qoʻyish (Insert)** → **Mening qoʻshimchalarim (My Add-ins)** → **Lotin ↔ Кирилл**.
2. Oʻng tomonda oyna ochiladi. Qaysi alifboga oʻgirishni tanlang: **Кирилл**, **Lotin** yoki **Lotin 2026**.
3. **Butun hujjatni** yoki **Faqat belgilangan matnni** tanlang.
4. **Oʻgirish** tugmasini bosing.

Natija yoqmasa, **Ctrl+Z** (Mac: **⌘Z**) bilan qaytaring. Katta hujjatdan oldin nusxasini saqlab qoʻying.

## Bilish foydali

- Matn qaysi alifboda yozilganini dastur oʻzi aniqlaydi. Aralash matn ham boʻladi.
- «Ishoq» kabi soʻzlar yangi lotinda ikki xil oʻqilishi mumkin. Bunday holda **Qoʻshimcha sozlamalar**dan
  matn qaysi alifboda ekanini qoʻlda tanlang.
- Matn qutilari (text box) ichidagi yozuvlar oʻgirilmaydi.
- Matn internetga yuborilmaydi: hammasi kompyuteringizda, Word ichida oʻgiriladi.

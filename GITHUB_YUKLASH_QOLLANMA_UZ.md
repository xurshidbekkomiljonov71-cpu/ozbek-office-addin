# GitHub Pages'ga joylash — ÖZBEK Office Online

GitHub username: **xurshidbekkomiljonov71-cpu**  
Repository nomi: **ozbek-office-addin**  
Kutilayotgan sayt manzili: **https://xurshidbekkomiljonov71-cpu.github.io/ozbek-office-addin**

## 1. Repository yarating

GitHub hisobingizda yangi **Public** repository yarating. Nomi aynan `ozbek-office-addin` bo‘lsin. README, .gitignore yoki license qo‘shmasdan bo‘sh repo yaratish eng oson.

## 2. Fayllarni yuklang

Ushbu arxiv ichidagi fayl va papkalarning hammasini repository'ning ildiziga yuklang. `manifest.xml` oldindan sizning username/repository manzilingizga sozlangan.

## 3. Pages'ni ishga tushiring

Repository → Settings → Pages bo‘limiga kiring. Source sifatida **GitHub Actions** tanlanganini tekshiring. So‘ng Actions bo‘limida `Deploy ÖZBEK Office Add-in to GitHub Pages` jarayonini kuzating.

## 4. Saytni tekshiring

Deploy muvaffaqiyatli tugagach, quyidagilar ochilishi kerak:
- `https://xurshidbekkomiljonov71-cpu.github.io/ozbek-office-addin/`
- `https://xurshidbekkomiljonov71-cpu.github.io/ozbek-office-addin/taskpane.html`

`manifest.xml` dagi taskpane manzili: `https://xurshidbekkomiljonov71-cpu.github.io/ozbek-office-addin/taskpane.html`.

## 5. Office'ga ulash

Microsoft Word/Excel/PowerPoint'da Insert → Get Add-ins / My Add-ins → Upload My Add-in (mavjud bo‘lsa) orqali `manifest.xml` faylini tanlang. Ayrim Office buildlarida bu imkoniyat administrator siyosati bilan cheklanishi mumkin; bunday holatda Microsoft 365 admin markazidagi Centralized Deployment yoki Trusted Catalog usuli kerak bo‘ladi.

## Eslatma

GitHub Pages sayti HTTPS orqali xizmat qiladi. Add-in taskpane'ni yuklash uchun internet kerak. Matn konvertatsiyasi `taskpane.js` ichida lokal brauzer/Office runtime'da bajariladi; hujjat matni serverga jo‘natilmaydi. WPS Office Office.js mosligi kafolatlanmagan va alohida tekshiruv talab qiladi.

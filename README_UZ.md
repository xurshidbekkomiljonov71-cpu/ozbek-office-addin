# ÖZBEK Office Add-in — Online 1.0.0

**Muallif:** Xurşidbek Komiljonov  
**Maqsad:** Microsoft Word, Excel va PowerPoint ichida eski o‘zbek kirill/lotin matnini yangi alifboga o‘tkazish.

## Muhim farq

Bu loyiha avvalgi COM DLL yechimidan farqli ravishda Microsoft Office JavaScript Add-ins (Office.js) platformasidan foydalanadi. Add-in oynasi HTTPS saytidan yuklanadi. Konvertatsiyaning o‘zi Office hujjati ichidagi matn bilan foydalanuvchi kompyuterida bajariladi; hujjat matni serverga yuborilmaydi.

WPS Office Office.js add-in bilan mosligi kafolatlanmaydi. WPS uchun alohida WPS makro/plug-in yo‘li yoki brauzerdagi `index.html` konvertoridan foydalanish kerak.

## 1. GitHub Pages uchun sozlash

1. GitHub'da `ozbek-office-addin` nomli **Public** repository yarating.
2. Ushbu ZIP ichidagi fayllarni repository ildiziga yuklang (papkaning o‘zini emas, ichidagi fayllarni).
3. `set-pages-url.bat` faylini Windows kompyuteringizda ishga tushiring. GitHub username va repository nomini kiriting. U `manifest.xml` faylini haqiqiy HTTPS manzilingizga moslab yaratadi.
4. Yangilangan `manifest.xml` ni ham repository'ga yuklab, commit qiling.
5. GitHub repository → Settings → Pages bo‘limida Source `GitHub Actions` ekanini tekshiring.
6. Actions bo‘limidagi Pages deploy jarayoni muvaffaqiyatli tugashini kuting.
7. `https://USERNAME.github.io/ozbek-office-addin/taskpane.html` manzili brauzerda ochilishini tekshiring.

GitHub Pages avtomatik ravishda HTTPS bilan joylashtiradi. Office add-in uchun hosted HTML sahifalar HTTPS serverda bo‘lishi kerak.

## 2. Microsoft Word / Excel / PowerPoint'ga qo‘shish

Windows desktop Office'da test uchun Shared Folder catalog ishlatish mumkin:

1. Masalan `C:\OfficeAddins\Ozbek` nomli papka yarating.
2. `manifest.xml` faylini shu papkaga nusxalang.
3. Word'da File → Options → Trust Center → Trust Center Settings → Trusted Add-in Catalogs bo‘limiga kiring.
4. Catalog URL maydoniga `C:\OfficeAddins` yoki administrator sozlagan umumiy papka yo‘lini kiriting, Add catalog bosing va Show in Menu ni belgilang.
5. Word'ni qayta ishga tushiring.
6. Insert → My Add-ins → Shared Folder bo‘limidan ÖZBEK add-in'ni tanlang. Excel va PowerPoint'da ham tegishli My Add-ins/Shared Folder joyidan qo‘shing.

Menyu nomlari Office versiyasiga qarab biroz farq qilishi mumkin. Office 2019/2021/Microsoft 365 versiyalari va API darajalari bo‘yicha moslikni alohida tekshirish lozim.

## 3. Tugmalar qanday ishlaydi

- **Tanlangan matnni olish:** Word'da tanlangan matnni, Excel'da tanlangan kataklarni, PowerPoint'da matn diapazonini task pane'ga oladi.
- **Konvertatsiya qilish:** eski kirill yoki eski lotinni yangi yozuvga aylantiradi.
- **Natijani tanlangan joyga qo‘yish:** natijani hujjatdagi joriy tanlovga yozadi.
- **Butun hujjat / varaq / taqdimot:** Excel'da faol varaqdagi matn kataklari, PowerPoint'da slaydlardagi matnli shakllar konvertatsiya qilinadi. Word'da hujjatning butun tanasini buzib yubormaslik uchun Ctrl+A → Tanlangan matnni olish → Konvertatsiya → Natijani joylash yo‘li tavsiya etiladi.

## 4. Xavfsizlik va maxfiylik

- Matn konvertatsiyasi `taskpane.js` ichida, Office client tarafida bajariladi.
- Hujjat matni bu loyihada serverga yuborilmaydi.
- Add-in HTML va Office.js kutubxonasini HTTPS orqali yuklash uchun Internet kerak.
- Office'ning o‘zidagi Undo (Ctrl+Z) bilan o‘zgarishlarni qaytarish mumkin; baribir avval hujjat nusxasida sinang.

## 5. WPS Office

Bu Office.js manifest WPS Office uchun tasdiqlanmagan. WPS'da `index.html` brauzer konvertoridan foydalanish mumkin; WPS Writer/Spreadsheets/Presentation ichiga o‘rnatiladigan alohida WPS SDK/makro qo‘shimchasi talab qilinadi.

## 6. Test

README ichidagi `TEST_CHECKLIST_UZ.md` bo‘yicha Word, Excel, PowerPoint va turli Office buildlarida alohida tekshiring. Bu loyiha manba paketi; foydalanuvchi Office versiyasida ishlashi hali amaliy sinovdan o‘tishi kerak.

# AchMU-curriculum

"Ач" АУИС-ийн сургалтын төлөвлөгөөний вэб систем. Google Sheets баазын дээр Google Apps Script вэб апп хэлбэрээр ажиллана.

## Бүтэц

| Файл | Агуулга |
|---|---|
| `src/Code.gs` | Sheet-ийн "Бааз" цэс, хичээлийн бүртгэл (course), 35 дүрмийн шалгалт, шөнийн шалгалт |
| `src/WebApp.gs` | Вэб аппын сервер: нэвтрэлт, эрх, хичээл засах, төлөв (Төсөл → Хянагдаж буй → Батлагдсан → Архив), change_log, нөөц хуулбар |
| `src/Report.gs` | Дашбоардын өгөгдөл, PDF (3 төрөл × MN/EN/хос хэл) |
| `src/Index.html` | Вэб интерфейс |
| `src/appsscript.json` | Apps Script манифест (V8, вэб апп: домэйн доторх хэрэглэгч) |
| `tests/` | `npm test`: синтакс + 35 дүрмийн туршилт |
| `committee/` | Хөтөлбөрийн хорооны систем (тусдаа Apps Script төсөл). [committee/README.md](committee/README.md) |

## Автомат deploy (GitHub Actions + clasp)

`main` салбар руу push хийх бүрт тест ажиллана. Тест амжилттай бол кодыг Apps Script руу илгээж (`clasp push`), вэб аппын deployment-ийг шинэчилнэ. Вэб аппын URL өөрчлөгдөхгүй.

Repo нийтэд нээлттэй тул нэвтрэх токен, Script ID зэргийг кодонд бичихгүй. Тэдгээрийг зөвхөн GitHub Secrets-д хадгална.

### Нэг удаагийн тохиргоо

1. **Apps Script API асаах:** https://script.google.com/home/usersettings хаягаар орж асаана.
2. **Нэвтрэх токен авах:** өөрийн компьютер дээр дараах тушаалуудыг ажиллуулна.
   ```
   npm install -g @google/clasp@3.4.1
   clasp login
   ```
   Нэвтэрсний дараа `~/.clasprc.json` файл үүснэ. Windows дээр энэ нь `C:\Users\<нэр>\.clasprc.json` байна. Энэ файлын бүх агуулгыг хуулна.
3. **GitHub Secrets нэмэх:** repo-гийн **Settings → Secrets and variables → Actions → New repository secret** хэсэгт дараах утгуудыг нэмнэ.
   - `CLASPRC_JSON`: 2-р алхамд хуулсан файлын агуулга.
   - `SCRIPT_ID`: Sheet-ийн **Extensions → Apps Script → Project Settings → Script ID**.
   - `DEPLOYMENT_ID`: вэб аппыг анх нэг удаа гараар нийтэлнэ (**Deploy → New deployment → Web app**). Дараа нь **Deploy → Manage deployments** хэсгээс Deployment ID-г хуулна.
4. **Actions → Test & deploy to Apps Script → Run workflow** дарж эхний удаа ажиллуулна.

`CLASPRC_JSON` нь таны Google бүртгэлд хандах эрх юм. Үүнийг Secret-ээс өөр газар хадгалахгүй, бусадтай хуваалцахгүй.

### Script properties

`importFromSource` функцийг цэснээс хассан. Хэрэв түүнийг ашиглах шаардлага гарвал **Project Settings → Script properties** хэсэгт `SOURCE_ID` (эх Sheet-ийн ID)-г нэмнэ.

## Локал тест

```
npm install
npm test
```

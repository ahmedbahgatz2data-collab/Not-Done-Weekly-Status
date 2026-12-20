# Weekly Report Merger

أداة سطح مكتب بلغة Python لدمج تقارير الأسبوع الماضي والحالي عبر `PartID` مع بناء تلقائي لملف `.exe` عبر GitHub Actions.

## السلوك
- إذا وُجد `PartID` في ملف الأسبوع الماضي: يتم نقل الصف الكامل من ملف الأسبوع الماضي وكتابة `"Back"` في العمود **J** (`Flag`).
- إذا لم يوجد `PartID` في ملف الأسبوع الماضي: يتم الإبقاء على صف الأسبوع الحالي وكتابة `"New week"` في العمود **J** (`Flag`).

## البناء التلقائي عبر GitHub Actions
- ارفع Tag بصيغة `v1.0.0` أو شغّل الـ Workflow يدويًا من تبويب **Actions**.
- سيتم تجميع `Weekly_Report_Merger.exe` على `windows-latest` وإرفاقه في GitHub Releases عند وجود Tag.

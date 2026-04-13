# 🎓 GradeCalc Desktop Pro v2.0
### Flutter Desktop — Excel Upload + Multi-format Export

---

## 🚀 Setup & Run

```bash
flutter config --enable-windows-desktop
flutter pub get
flutter run -d windows
```

---

## 📋 Excel File Format

Your Excel file must follow this structure:

| Name         | Matricule  | Math(3) | Physics(4) | English(2) |
|--------------|------------|---------|------------|------------|
| John Doe     | STU001     | 85      | 72         | 90         |
| Jane Smith   | STU002     | 91      | 88         | 76         |

**Rules:**
- Row 1 = Headers
- Column 1 = Student Name
- Column 2 = Matricule/ID
- Column 3+ = `SubjectName(credits)` e.g. `Mathematics(3)`, `Physics(4)`
- Rows 2+ = Student scores (numbers only)

---

## 📥 Export Formats
| Format | Output |
|--------|--------|
| PDF    | Professional landscape table |
| Excel  | .xlsx with styled headers |
| Word   | .doc (HTML-based, opens in Word) |
| HTML   | Styled dark-theme webpage |

---

## 🏗️ OOP Concepts
| Concept | Where |
|---|---|
| Abstract Class | `Calculator` |
| Inheritance | `GradeCalculator extends Calculator` |
| Polymorphism | `compute()` overridden |
| Lazy/Delayed Init | `late final` in `StudentRecord`, `GradeCalculator` |
| Lambdas | `switch`, `.map()`, `.where()`, `.forEach()` |
| Classes | `Calculator`, `GradeCalculator`, `StudentRecord`, `ExcelParserService`, `ExportService` |

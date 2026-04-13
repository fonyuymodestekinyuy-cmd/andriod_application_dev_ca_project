import 'dart:io';
import 'dart:convert';
import 'package:flutter/material.dart';
import 'package:google_fonts/google_fonts.dart';
import 'package:excel/excel.dart' as ex;
import 'package:path_provider/path_provider.dart';
import 'package:file_picker/file_picker.dart';
import 'package:pdf/pdf.dart';
import 'package:pdf/widgets.dart' as pw;
import 'package:printing/printing.dart';
import 'package:open_file/open_file.dart';

// ══════════════════════════════════════════════════════════
// ABSTRACT BASE CLASS — Calculator (OOP: Abstract)
// ══════════════════════════════════════════════════════════
abstract class Calculator {
  String get title;
  double compute(List<double> values); // Polymorphism
  String formatResult(double value) => value.toStringAsFixed(2);
}

// ══════════════════════════════════════════════════════════
// MODEL — StudentRecord
// ══════════════════════════════════════════════════════════
class StudentRecord {
  final String name;
  final String matricule;
  final Map<String, double> courseScores; // {courseName: score}
  final Map<String, double> courseCredits; // {courseName: credits}

  // Delayed init
  late final double gpa;
  late final String letterGrade;
  late final String remark;
  late final double totalCredits;

  StudentRecord({
    required this.name,
    required this.matricule,
    required this.courseScores,
    required this.courseCredits,
  }) {
    totalCredits = courseCredits.values.fold(0, (a, b) => a + b);
    gpa = _computeGpa();
    letterGrade = _letterGrade(gpa);
    remark = gpa >= 60 ? 'PASS' : 'FAIL';
  }

  double _computeGpa() {
    if (courseScores.isEmpty || totalCredits == 0) return 0;
    double weighted = 0;
    courseScores.forEach((course, score) {
      final credit = courseCredits[course] ?? 0;
      weighted += score * credit;
    });
    return weighted / totalCredits;
  }

  // Lambda — switch expression
  String _letterGrade(double g) => switch (g) {
        >= 90 => 'A+',
        >= 80 => 'A',
        >= 75 => 'B+',
        >= 70 => 'B',
        >= 65 => 'C+',
        >= 60 => 'C',
        >= 55 => 'D',
        _ => 'F',
      };
}

// ══════════════════════════════════════════════════════════
// DERIVED CLASS — GradeCalculator (OOP: Inheritance)
// ══════════════════════════════════════════════════════════
class GradeCalculator extends Calculator {
  final List<StudentRecord> students;

  // Delayed init
  late final double classAverage;
  late final int passCount;
  late final int failCount;

  GradeCalculator({required this.students}) {
    classAverage = students.isEmpty
        ? 0
        : students.map((s) => s.gpa).reduce((a, b) => a + b) / students.length;
    passCount = students.where((s) => s.remark == 'PASS').length;
    failCount = students.where((s) => s.remark == 'FAIL').length;
  }

  @override
  String get title => 'Grade Calculator Pro';

  // Polymorphism — overrides abstract compute()
  @override
  double compute(List<double> values) {
    if (values.isEmpty) return 0;
    return values.reduce((a, b) => a + b) / values.length;
  }

  // Lambda — top performer
  StudentRecord? get topStudent => students.isEmpty
      ? null
      : students.reduce((a, b) => a.gpa > b.gpa ? a : b);
}

// ══════════════════════════════════════════════════════════
// EXCEL PARSER SERVICE
// ══════════════════════════════════════════════════════════
class ExcelParserService {
  /// Expected Excel format:
  /// Row 1: Headers — Name | Matricule | Course1(credit) | Course2(credit) ...
  /// Row 2+: Student data
  static List<StudentRecord> parse(List<int> bytes) {
    final excel = ex.Excel.decodeBytes(bytes);
    final sheet = excel.tables[excel.tables.keys.first]!;
    final rows = sheet.rows;
    if (rows.length < 2) return [];

    // Parse headers — lambda map
    final headers = rows[0].map((c) => c?.value?.toString().trim() ?? '').toList();

    // Extract course columns: format "CourseName(credits)" e.g. "Math(3)"
    final courseRegex = RegExp(r'^(.+)\((\d+\.?\d*)\)$');
    final courseColumns = <int, Map<String, dynamic>>{};

    for (int i = 2; i < headers.length; i++) {
      final match = courseRegex.firstMatch(headers[i]);
      if (match != null) {
        courseColumns[i] = {
          'name': match.group(1)!.trim(),
          'credit': double.parse(match.group(2)!),
        };
      }
    }

    // Parse student rows
    final students = <StudentRecord>[];
    for (int r = 1; r < rows.length; r++) {
      final row = rows[r];
      if (row.isEmpty || (row[0]?.value == null)) continue;

      final name = row[0]?.value?.toString().trim() ?? '';
      final matricule = row.length > 1 ? (row[1]?.value?.toString().trim() ?? '') : '';
      if (name.isEmpty) continue;

      final scores = <String, double>{};
      final credits = <String, double>{};

      courseColumns.forEach((col, info) {
        if (col < row.length) {
          final val = double.tryParse(row[col]?.value?.toString() ?? '') ?? 0;
          scores[info['name']] = val;
          credits[info['name']] = info['credit'];
        }
      });

      students.add(StudentRecord(
        name: name,
        matricule: matricule,
        courseScores: scores,
        courseCredits: credits,
      ));
    }
    return students;
  }
}

// ══════════════════════════════════════════════════════════
// EXPORT SERVICE
// ══════════════════════════════════════════════════════════
class ExportService {
  static Future<String> toExcel(
      GradeCalculator calc, List<String> courses) async {
    final excel = ex.Excel.createExcel();
    final sheet = excel['Results'];

    // Header style lambda
    ex.CellStyle hStyle() => ex.CellStyle(
          bold: true,
          backgroundColorHex: ex.ExcelColor.fromHexString('#1A1A2E'),
          fontColorHex: ex.ExcelColor.fromHexString('#FFFFFF'),
        );

    final headers = ['#', 'Name', 'Matricule', ...courses, 'GPA', 'Grade', 'Remark'];
    for (int i = 0; i < headers.length; i++) {
      final cell = sheet.cell(ex.CellIndex.indexByColumnRow(columnIndex: i, rowIndex: 0));
      cell.value = ex.TextCellValue(headers[i]);
      cell.cellStyle = hStyle();
    }

    calc.students.asMap().forEach((idx, s) {
      final row = idx + 1;
      final rowData = [
        '${idx + 1}',
        s.name,
        s.matricule,
        ...courses.map((c) => s.courseScores[c]?.toStringAsFixed(1) ?? '-'),
        s.gpa.toStringAsFixed(2),
        s.letterGrade,
        s.remark,
      ];
      for (int c = 0; c < rowData.length; c++) {
        sheet
            .cell(ex.CellIndex.indexByColumnRow(columnIndex: c, rowIndex: row))
            .value = ex.TextCellValue(rowData[c]);
      }
    });

    final dir = await getApplicationDocumentsDirectory();
    final path = '${dir.path}/grade_results.xlsx';
    await File(path).writeAsBytes(excel.encode()!);
    return path;
  }

  static Future<String> toPdf(
      GradeCalculator calc, List<String> courses) async {
    final doc = pw.Document();
    final font = await PdfGoogleFonts.nunitoRegular();
    final fontBold = await PdfGoogleFonts.nunitoBold();

    doc.addPage(
      pw.MultiPage(
        pageFormat: PdfPageFormat.a4.landscape,
        build: (ctx) => [
          pw.Header(
            level: 0,
            child: pw.Text('Grade Report',
                style: pw.TextStyle(font: fontBold, fontSize: 22)),
          ),
          pw.SizedBox(height: 8),
          pw.Row(children: [
            pw.Text('Class Average: ${calc.classAverage.toStringAsFixed(2)}%',
                style: pw.TextStyle(font: font, fontSize: 11)),
            pw.SizedBox(width: 20),
            pw.Text('Pass: ${calc.passCount}  |  Fail: ${calc.failCount}',
                style: pw.TextStyle(font: font, fontSize: 11)),
          ]),
          pw.SizedBox(height: 12),
          pw.Table.fromTextArray(
            headers: ['#', 'Name', 'Matricule', ...courses, 'GPA', 'Grade', 'Result'],
            headerStyle: pw.TextStyle(font: fontBold, fontSize: 9, color: PdfColors.white),
            headerDecoration: const pw.BoxDecoration(color: PdfColors.indigo700),
            cellStyle: pw.TextStyle(font: font, fontSize: 8),
            rowDecoration: const pw.BoxDecoration(color: PdfColors.white),
            oddRowDecoration: const pw.BoxDecoration(color: PdfColor.fromInt(0xFFF5F5FF)),
            data: calc.students.asMap().entries.map((e) {
              final s = e.value;
              return [
                '${e.key + 1}',
                s.name,
                s.matricule,
                ...courses.map((c) => s.courseScores[c]?.toStringAsFixed(1) ?? '-'),
                s.gpa.toStringAsFixed(2),
                s.letterGrade,
                s.remark,
              ];
            }).toList(),
          ),
        ],
      ),
    );

    final dir = await getApplicationDocumentsDirectory();
    final path = '${dir.path}/grade_results.pdf';
    await File(path).writeAsBytes(await doc.save());
    return path;
  }

  static Future<String> toWord(
      GradeCalculator calc, List<String> courses) async {
    // Word export as HTML saved as .doc (opens in Word)
    final html = _buildHtml(calc, courses);
    final dir = await getApplicationDocumentsDirectory();
    final path = '${dir.path}/grade_results.doc';
    await File(path).writeAsString(html);
    return path;
  }

  static Future<String> toHtml(
      GradeCalculator calc, List<String> courses) async {
    final html = _buildHtml(calc, courses);
    final dir = await getApplicationDocumentsDirectory();
    final path = '${dir.path}/grade_results.html';
    await File(path).writeAsString(html);
    return path;
  }

  static String _buildHtml(GradeCalculator calc, List<String> courses) {
    final rows = calc.students.asMap().entries.map((e) {
      final s = e.value;
      final isPass = s.remark == 'PASS';
      final courseCells = courses
          .map((c) => '<td>${s.courseScores[c]?.toStringAsFixed(1) ?? "-"}</td>')
          .join();
      return '''<tr class="${isPass ? 'pass' : 'fail'}">
        <td>${e.key + 1}</td>
        <td>${s.name}</td>
        <td>${s.matricule}</td>
        $courseCells
        <td><strong>${s.gpa.toStringAsFixed(2)}</strong></td>
        <td><strong>${s.letterGrade}</strong></td>
        <td><span class="badge ${isPass ? 'badge-pass' : 'badge-fail'}">${s.remark}</span></td>
      </tr>''';
    }).join('\n');

    final courseHeaders = courses.map((c) => '<th>$c</th>').join();

    return '''<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>Grade Report</title>
<style>
  * { margin: 0; padding: 0; box-sizing: border-box; }
  body { font-family: 'Segoe UI', sans-serif; background: #0D0D14; color: #E0E0E0; padding: 40px; }
  h1 { font-size: 28px; color: #fff; margin-bottom: 6px; }
  .subtitle { color: #6C63FF; font-size: 14px; margin-bottom: 30px; letter-spacing: 2px; }
  .stats { display: flex; gap: 20px; margin-bottom: 30px; }
  .stat-card { background: #1A1A2E; border-radius: 12px; padding: 16px 24px; border: 1px solid #252540; }
  .stat-card .val { font-size: 28px; font-weight: 700; color: #6C63FF; }
  .stat-card .lbl { font-size: 12px; color: #ffffff80; margin-top: 4px; }
  table { width: 100%; border-collapse: collapse; background: #1A1A2E; border-radius: 12px; overflow: hidden; }
  th { background: #252540; padding: 12px 16px; text-align: left; font-size: 12px; color: #ffffff80; letter-spacing: 1px; text-transform: uppercase; }
  td { padding: 12px 16px; font-size: 13px; border-bottom: 1px solid #252540; }
  tr.pass td { color: #E0E0E0; }
  tr.fail td { color: #ff6b6b80; }
  .badge { padding: 4px 10px; border-radius: 20px; font-size: 11px; font-weight: 700; }
  .badge-pass { background: #03DAC620; color: #03DAC6; }
  .badge-fail { background: #ff000020; color: #ff6b6b; }
  .footer { margin-top: 30px; font-size: 12px; color: #ffffff30; text-align: center; }
</style>
</head>
<body>
  <h1>📊 Grade Report</h1>
  <p class="subtitle">GRADE CALCULATOR PRO — GENERATED REPORT</p>
  <div class="stats">
    <div class="stat-card"><div class="val">${calc.students.length}</div><div class="lbl">Total Students</div></div>
    <div class="stat-card"><div class="val">${calc.classAverage.toStringAsFixed(1)}%</div><div class="lbl">Class Average</div></div>
    <div class="stat-card"><div class="val" style="color:#03DAC6">${calc.passCount}</div><div class="lbl">Passed</div></div>
    <div class="stat-card"><div class="val" style="color:#ff6b6b">${calc.failCount}</div><div class="lbl">Failed</div></div>
  </div>
  <table>
    <thead><tr><th>#</th><th>Name</th><th>Matricule</th>$courseHeaders<th>GPA</th><th>Grade</th><th>Result</th></tr></thead>
    <tbody>$rows</tbody>
  </table>
  <p class="footer">Generated by GradeCalc Desktop Pro</p>
</body>
</html>''';
  }
}

// ══════════════════════════════════════════════════════════
// MAIN
// ══════════════════════════════════════════════════════════
void main() {
  runApp(const GradeApp());
}

class GradeApp extends StatelessWidget {
  const GradeApp({super.key});

  @override
  Widget build(BuildContext context) {
    return MaterialApp(
      title: 'GradeCalc Pro',
      debugShowCheckedModeBanner: false,
      theme: ThemeData.dark().copyWith(
        scaffoldBackgroundColor: const Color(0xFF0D0D14),
        colorScheme: const ColorScheme.dark(
          primary: Color(0xFF6C63FF),
          secondary: Color(0xFF03DAC6),
          surface: Color(0xFF1A1A2E),
        ),
        textTheme: GoogleFonts.nunitoTextTheme(ThemeData.dark().textTheme),
      ),
      home: const HomeScreen(),
    );
  }
}

// ══════════════════════════════════════════════════════════
// HOME SCREEN
// ══════════════════════════════════════════════════════════
class HomeScreen extends StatefulWidget {
  const HomeScreen({super.key});
  @override
  State<HomeScreen> createState() => _HomeScreenState();
}

class _HomeScreenState extends State<HomeScreen>
    with SingleTickerProviderStateMixin {
  // Delayed init
  late AnimationController _animCtrl;
  late Animation<double> _fadeAnim;

  GradeCalculator? _calculator;
  List<String> _courses = [];
  bool _loading = false;
  String _statusMsg = '';
  String _fileName = '';
  bool _hasData = false;

  @override
  void initState() {
    super.initState();
    _animCtrl = AnimationController(
        vsync: this, duration: const Duration(milliseconds: 700));
    _fadeAnim =
        CurvedAnimation(parent: _animCtrl, curve: Curves.easeInOut);
  }

  @override
  void dispose() {
    _animCtrl.dispose();
    super.dispose();
  }

  // ── Upload Excel ──────────────────────────────
  Future<void> _pickFile() async {
    setState(() {
      _loading = true;
      _statusMsg = '';
    });

    final result = await FilePicker.platform.pickFiles(
      type: FileType.custom,
      allowedExtensions: ['xlsx', 'xls'],
    );

    if (result == null || result.files.isEmpty) {
      setState(() => _loading = false);
      return;
    }

    try {
      final file = result.files.first;
      final bytes = file.bytes ?? await File(file.path!).readAsBytes();
      final students = ExcelParserService.parse(bytes.toList());

      if (students.isEmpty) {
        setState(() {
          _statusMsg = '⚠ No valid data found. Check the Excel format below.';
          _loading = false;
        });
        return;
      }

      // Extract unique courses from first student
      final courses = students.first.courseScores.keys.toList();

      setState(() {
        _calculator = GradeCalculator(students: students);
        _courses = courses;
        _hasData = true;
        _fileName = file.name;
        _loading = false;
        _statusMsg = '✅ Loaded ${students.length} students from "$_fileName"';
      });
      _animCtrl.forward(from: 0);
    } catch (e) {
      setState(() {
        _statusMsg = '❌ Error reading file: $e';
        _loading = false;
      });
    }
  }

  // ── Export ──────────────────────────────
  Future<void> _export(String type) async {
    if (_calculator == null) return;
    setState(() => _statusMsg = '⏳ Exporting $type...');
    try {
      String path;
      switch (type) {
        case 'Excel':
          path = await ExportService.toExcel(_calculator!, _courses);
          break;
        case 'PDF':
          path = await ExportService.toPdf(_calculator!, _courses);
          break;
        case 'Word':
          path = await ExportService.toWord(_calculator!, _courses);
          break;
        case 'HTML':
          path = await ExportService.toHtml(_calculator!, _courses);
          break;
        default:
          return;
      }
      setState(() => _statusMsg = '✅ Saved: $path');
      await OpenFile.open(path);
    } catch (e) {
      setState(() => _statusMsg = '❌ Export failed: $e');
    }
  }

  // ══════════════════════════════════════════════
  // BUILD
  // ══════════════════════════════════════════════
  @override
  Widget build(BuildContext context) {
    return Scaffold(
      body: Row(children: [
        _buildSidebar(),
        Expanded(child: _buildMain()),
      ]),
    );
  }

  // ── Sidebar ──
  Widget _buildSidebar() {
    return Container(
      width: 230,
      color: const Color(0xFF0A0A12),
      padding: const EdgeInsets.symmetric(vertical: 40, horizontal: 22),
      child: Column(
        crossAxisAlignment: CrossAxisAlignment.start,
        children: [
          // Logo
          Container(
            width: 48,
            height: 48,
            decoration: BoxDecoration(
              gradient: const LinearGradient(
                  colors: [Color(0xFF6C63FF), Color(0xFF03DAC6)]),
              borderRadius: BorderRadius.circular(14),
            ),
            child: const Icon(Icons.school_rounded,
                color: Colors.white, size: 26),
          ),
          const SizedBox(height: 14),
          Text('GradeCalc',
              style: GoogleFonts.nunito(
                  fontSize: 22,
                  fontWeight: FontWeight.w800,
                  color: Colors.white)),
          Text('DESKTOP PRO',
              style: GoogleFonts.nunito(
                  fontSize: 10,
                  color: const Color(0xFF6C63FF),
                  letterSpacing: 3,
                  fontWeight: FontWeight.w700)),
          const SizedBox(height: 40),
          _navItem(Icons.upload_file_rounded, 'Upload Excel', true),
          _navItem(Icons.analytics_rounded, 'Results', false),
          _navItem(Icons.download_rounded, 'Export', false),
          const Spacer(),
          // Format card
          _infoCard('📋 Excel Format',
              'Row 1: Name | Matricule | Math(3) | Physics(4)\nRow 2+: Student data\nFormat: CourseName(credits)'),
          const SizedBox(height: 12),
          _infoCard('🎓 OOP Stack',
              'Abstract · Inheritance\nPolymorphism · Lazy Init\nLambda Functions'),
        ],
      ),
    );
  }

  Widget _navItem(IconData icon, String label, bool active) {
    return Container(
      margin: const EdgeInsets.only(bottom: 4),
      decoration: BoxDecoration(
        color: active ? const Color(0xFF6C63FF).withOpacity(0.15) : null,
        borderRadius: BorderRadius.circular(10),
      ),
      child: ListTile(
        dense: true,
        leading: Icon(icon,
            color: active ? const Color(0xFF6C63FF) : Colors.white38,
            size: 20),
        title: Text(label,
            style: GoogleFonts.nunito(
                fontSize: 13,
                color: active ? Colors.white : Colors.white38,
                fontWeight:
                    active ? FontWeight.w700 : FontWeight.normal)),
      ),
    );
  }

  Widget _infoCard(String title, String body) {
    return Container(
      padding: const EdgeInsets.all(14),
      decoration: BoxDecoration(
        color: const Color(0xFF1A1A2E),
        borderRadius: BorderRadius.circular(12),
        border: Border.all(color: const Color(0xFF252540)),
      ),
      child: Column(
        crossAxisAlignment: CrossAxisAlignment.start,
        children: [
          Text(title,
              style: GoogleFonts.nunito(
                  fontSize: 11,
                  fontWeight: FontWeight.w800,
                  color: Colors.white70)),
          const SizedBox(height: 6),
          Text(body,
              style: GoogleFonts.nunito(
                  fontSize: 10, color: Colors.white38, height: 1.6)),
        ],
      ),
    );
  }

  // ── Main Area ──
  Widget _buildMain() {
    return Container(
      decoration: const BoxDecoration(
        gradient: LinearGradient(
          begin: Alignment.topLeft,
          end: Alignment.bottomRight,
          colors: [Color(0xFF0D0D14), Color(0xFF12121F)],
        ),
      ),
      child: Column(children: [
        _buildTopBar(),
        Expanded(
          child: SingleChildScrollView(
            padding: const EdgeInsets.all(32),
            child: Column(
              crossAxisAlignment: CrossAxisAlignment.start,
              children: [
                _buildUploadZone(),
                if (_statusMsg.isNotEmpty) ...[
                  const SizedBox(height: 14),
                  _buildStatusBanner(),
                ],
                if (_hasData && _calculator != null) ...[
                  const SizedBox(height: 28),
                  FadeTransition(
                      opacity: _fadeAnim, child: _buildSummaryCards()),
                  const SizedBox(height: 24),
                  FadeTransition(
                      opacity: _fadeAnim, child: _buildExportButtons()),
                  const SizedBox(height: 24),
                  FadeTransition(
                      opacity: _fadeAnim, child: _buildResultsTable()),
                ],
              ],
            ),
          ),
        ),
      ]),
    );
  }

  Widget _buildTopBar() {
    return Container(
      height: 62,
      padding: const EdgeInsets.symmetric(horizontal: 32),
      decoration: const BoxDecoration(
        border:
            Border(bottom: BorderSide(color: Color(0xFF1E1E2E), width: 1)),
      ),
      child: Row(children: [
        Text('Grade Calculator',
            style: GoogleFonts.nunito(
                fontSize: 20,
                fontWeight: FontWeight.w800,
                color: Colors.white)),
        const SizedBox(width: 12),
        Container(
          padding:
              const EdgeInsets.symmetric(horizontal: 10, vertical: 4),
          decoration: BoxDecoration(
            color: const Color(0xFF6C63FF).withOpacity(0.15),
            borderRadius: BorderRadius.circular(20),
          ),
          child: Text('v2.0',
              style: GoogleFonts.nunito(
                  fontSize: 11,
                  color: const Color(0xFF6C63FF),
                  fontWeight: FontWeight.w700)),
        ),
        const Spacer(),
        if (_hasData)
          Row(children: [
            const Icon(Icons.insert_drive_file_rounded,
                color: Color(0xFF03DAC6), size: 16),
            const SizedBox(width: 6),
            Text(_fileName,
                style: GoogleFonts.nunito(
                    fontSize: 12, color: Colors.white54)),
          ]),
      ]),
    );
  }

  Widget _buildUploadZone() {
    return GestureDetector(
      onTap: _loading ? null : _pickFile,
      child: AnimatedContainer(
        duration: const Duration(milliseconds: 300),
        width: double.infinity,
        padding: const EdgeInsets.symmetric(vertical: 48),
        decoration: BoxDecoration(
          color: _hasData
              ? const Color(0xFF0D1A0D)
              : const Color(0xFF1A1A2E),
          borderRadius: BorderRadius.circular(16),
          border: Border.all(
            color: _hasData
                ? const Color(0xFF03DAC6).withOpacity(0.5)
                : const Color(0xFF6C63FF).withOpacity(0.3),
            width: 2,
          ),
        ),
        child: Column(children: [
          Container(
            width: 64,
            height: 64,
            decoration: BoxDecoration(
              gradient: LinearGradient(
                colors: _hasData
                    ? [const Color(0xFF03DAC6), const Color(0xFF6C63FF)]
                    : [
                        const Color(0xFF6C63FF).withOpacity(0.5),
                        const Color(0xFF6C63FF).withOpacity(0.2)
                      ],
              ),
              borderRadius: BorderRadius.circular(16),
            ),
            child: Icon(
              _hasData
                  ? Icons.check_circle_rounded
                  : Icons.upload_file_rounded,
              color: Colors.white,
              size: 32,
            ),
          ),
          const SizedBox(height: 16),
          Text(
            _loading
                ? 'Reading file...'
                : _hasData
                    ? 'File loaded! Click to upload a new one'
                    : 'Click to upload your Excel file',
            style: GoogleFonts.nunito(
                fontSize: 16,
                fontWeight: FontWeight.w700,
                color: Colors.white),
          ),
          const SizedBox(height: 6),
          Text(
            'Supported: .xlsx, .xls  |  Format: Name | Matricule | Subject(credits)',
            style: GoogleFonts.nunito(
                fontSize: 12, color: Colors.white38),
          ),
          if (_loading) ...[
            const SizedBox(height: 16),
            const SizedBox(
                width: 28,
                height: 28,
                child: CircularProgressIndicator(
                    strokeWidth: 2, color: Color(0xFF6C63FF))),
          ]
        ]),
      ),
    );
  }

  Widget _buildStatusBanner() {
    final isError = _statusMsg.startsWith('❌') || _statusMsg.startsWith('⚠');
    return Container(
      padding: const EdgeInsets.symmetric(horizontal: 16, vertical: 12),
      decoration: BoxDecoration(
        color: isError
            ? Colors.red.withOpacity(0.1)
            : const Color(0xFF03DAC6).withOpacity(0.1),
        borderRadius: BorderRadius.circular(10),
        border: Border.all(
          color: isError
              ? Colors.redAccent.withOpacity(0.3)
              : const Color(0xFF03DAC6).withOpacity(0.3),
        ),
      ),
      child: Text(_statusMsg,
          style: GoogleFonts.nunito(
              fontSize: 13,
              color: isError ? Colors.redAccent : const Color(0xFF03DAC6))),
    );
  }

  Widget _buildSummaryCards() {
    final calc = _calculator!;
    final cards = [
      ('Total Students', '${calc.students.length}', Icons.people_rounded, const Color(0xFF6C63FF)),
      ('Class Average', '${calc.classAverage.toStringAsFixed(1)}%', Icons.bar_chart_rounded, const Color(0xFF03DAC6)),
      ('Passed', '${calc.passCount}', Icons.check_circle_rounded, const Color(0xFF4CAF50)),
      ('Failed', '${calc.failCount}', Icons.cancel_rounded, Colors.redAccent),
      if (calc.topStudent != null)
        ('Top Student', calc.topStudent!.name.split(' ').first, Icons.emoji_events_rounded, const Color(0xFFFFD700)),
    ];

    return Wrap(
      spacing: 16,
      runSpacing: 16,
      children: cards.map((c) {
        return Container(
          width: 170,
          padding: const EdgeInsets.all(20),
          decoration: BoxDecoration(
            color: const Color(0xFF1A1A2E),
            borderRadius: BorderRadius.circular(14),
            border: Border.all(color: c.$4.withOpacity(0.2)),
          ),
          child: Column(
            crossAxisAlignment: CrossAxisAlignment.start,
            children: [
              Icon(c.$3, color: c.$4, size: 24),
              const SizedBox(height: 10),
              Text(c.$2,
                  style: GoogleFonts.nunito(
                      fontSize: 22,
                      fontWeight: FontWeight.w800,
                      color: Colors.white)),
              Text(c.$1,
                  style: GoogleFonts.nunito(
                      fontSize: 11, color: Colors.white38)),
            ],
          ),
        );
      }).toList(),
    );
  }

  Widget _buildExportButtons() {
    final exports = [
      ('PDF', Icons.picture_as_pdf_rounded, const Color(0xFFE53935)),
      ('Excel', Icons.table_chart_rounded, const Color(0xFF43A047)),
      ('Word', Icons.description_rounded, const Color(0xFF1E88E5)),
      ('HTML', Icons.code_rounded, const Color(0xFFFF6F00)),
    ];

    return Column(
      crossAxisAlignment: CrossAxisAlignment.start,
      children: [
        Text('📥  Export Results',
            style: GoogleFonts.nunito(
                fontSize: 15,
                fontWeight: FontWeight.w800,
                color: Colors.white70)),
        const SizedBox(height: 14),
        Row(
          children: exports.map((e) {
            return Padding(
              padding: const EdgeInsets.only(right: 12),
              child: ElevatedButton.icon(
                onPressed: () => _export(e.$1),
                icon: Icon(e.$2, size: 18),
                label: Text('Download ${e.$1}',
                    style: GoogleFonts.nunito(
                        fontSize: 13, fontWeight: FontWeight.w700)),
                style: ElevatedButton.styleFrom(
                  backgroundColor: e.$3,
                  foregroundColor: Colors.white,
                  padding: const EdgeInsets.symmetric(
                      horizontal: 20, vertical: 14),
                  shape: RoundedRectangleBorder(
                      borderRadius: BorderRadius.circular(10)),
                ),
              ),
            );
          }).toList(),
        ),
      ],
    );
  }

  Widget _buildResultsTable() {
    final students = _calculator!.students;

    return Column(
      crossAxisAlignment: CrossAxisAlignment.start,
      children: [
        Text('📊  Student Results',
            style: GoogleFonts.nunito(
                fontSize: 15,
                fontWeight: FontWeight.w800,
                color: Colors.white70)),
        const SizedBox(height: 14),
        Container(
          decoration: BoxDecoration(
            color: const Color(0xFF1A1A2E),
            borderRadius: BorderRadius.circular(14),
            border: Border.all(color: const Color(0xFF252540)),
          ),
          child: ClipRRect(
            borderRadius: BorderRadius.circular(14),
            child: SingleChildScrollView(
              scrollDirection: Axis.horizontal,
              child: DataTable(
                headingRowColor: WidgetStateProperty.all(
                    const Color(0xFF252540)),
                dataRowColor: WidgetStateProperty.resolveWith((states) =>
                    states.contains(WidgetState.hovered)
                        ? const Color(0xFF6C63FF).withOpacity(0.05)
                        : Colors.transparent),
                columns: [
                  _col('#'),
                  _col('Name'),
                  _col('Matricule'),
                  ..._courses.map(_col),
                  _col('GPA'),
                  _col('Grade'),
                  _col('Result'),
                ],
                rows: students.asMap().entries.map((e) {
                  final s = e.value;
                  final isPass = s.remark == 'PASS';
                  return DataRow(cells: [
                    _cell('${e.key + 1}'),
                    _cell(s.name, bold: true),
                    _cell(s.matricule),
                    ..._courses.map((c) =>
                        _cell(s.courseScores[c]?.toStringAsFixed(1) ?? '-')),
                    _cell(s.gpa.toStringAsFixed(2),
                        color: const Color(0xFF6C63FF), bold: true),
                    _cell(s.letterGrade,
                        color: const Color(0xFF6C63FF), bold: true),
                    DataCell(
                      Container(
                        padding: const EdgeInsets.symmetric(
                            horizontal: 12, vertical: 4),
                        decoration: BoxDecoration(
                          color: isPass
                              ? const Color(0xFF03DAC6).withOpacity(0.1)
                              : Colors.redAccent.withOpacity(0.1),
                          borderRadius: BorderRadius.circular(20),
                        ),
                        child: Text(s.remark,
                            style: GoogleFonts.nunito(
                                fontSize: 12,
                                fontWeight: FontWeight.w700,
                                color: isPass
                                    ? const Color(0xFF03DAC6)
                                    : Colors.redAccent)),
                      ),
                    ),
                  ]);
                }).toList(),
              ),
            ),
          ),
        ),
      ],
    );
  }

  DataColumn _col(String label) => DataColumn(
        label: Text(label,
            style: GoogleFonts.nunito(
                fontSize: 11,
                fontWeight: FontWeight.w800,
                color: Colors.white54,
                letterSpacing: 1)),
      );

  DataCell _cell(String text, {Color? color, bool bold = false}) =>
      DataCell(Text(text,
          style: GoogleFonts.nunito(
              fontSize: 13,
              color: color ?? Colors.white70,
              fontWeight: bold ? FontWeight.w700 : FontWeight.normal)));
}

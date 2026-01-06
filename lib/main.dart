import 'dart:convert';
import 'dart:io';

import 'package:archive/archive.dart';
import 'package:excel/excel.dart';
import 'package:file_picker/file_picker.dart';
import 'package:flutter/material.dart';
import 'package:path/path.dart' as p;
import 'package:pluto_grid/pluto_grid.dart';

void main() {
  runApp(const ExcelDesktopDemoApp());
}

class ExcelDesktopDemoApp extends StatelessWidget {
  const ExcelDesktopDemoApp({super.key});

  @override
  Widget build(BuildContext context) {
    return MaterialApp(
      title: 'Excel Desktop Demo',
      theme: ThemeData(useMaterial3: true),
      home: const ExcelEditorPage(),
    );
  }
}

class ExcelEditorPage extends StatefulWidget {
  const ExcelEditorPage({super.key});

  @override
  State<ExcelEditorPage> createState() => _ExcelEditorPageState();
}

class _ExcelEditorPageState extends State<ExcelEditorPage> {
  Excel? _excel;
  String? _openedPath;

  List<String> _sheetNames = [];
  String? _activeSheet;

  List<PlutoColumn> _columns = [];
  List<PlutoRow> _rows = [];
  PlutoGridStateManager? _manager;

  bool get _hasWorkbook => _excel != null && _activeSheet != null;

  @override
  Widget build(BuildContext context) {
    final fileName =
        _openedPath == null ? '(no file)' : p.basename(_openedPath!);

    return Scaffold(
      appBar: AppBar(
        title: const Text('Excel Desktop Demo (excel 3.0.0 + file_picker)'),
        actions: [
          IconButton(
            tooltip: 'Create sample (in-memory)',
            icon: const Icon(Icons.auto_fix_high),
            onPressed: _createSampleWorkbook,
          ),
          IconButton(
            tooltip: 'Open .xlsx',
            icon: const Icon(Icons.folder_open),
            onPressed: _openExcel,
          ),
          IconButton(
            tooltip: 'Add row',
            icon: const Icon(Icons.playlist_add),
            onPressed: _columns.isNotEmpty ? _addRow : null,
          ),
          IconButton(
            tooltip: 'Add column',
            icon: const Icon(Icons.view_column),
            onPressed: _columns.isNotEmpty ? _addColumn : null,
          ),
          IconButton(
            tooltip: 'Save As .xlsx',
            icon: const Icon(Icons.save_as),
            onPressed: _hasWorkbook ? _saveAsExcel : null,
          ),
          const SizedBox(width: 8),
        ],
      ),
      body: Column(
        children: [
          Padding(
            padding: const EdgeInsets.all(12),
            child: Wrap(
              crossAxisAlignment: WrapCrossAlignment.center,
              spacing: 12,
              runSpacing: 8,
              children: [
                Text('File: $fileName',
                    style: const TextStyle(fontWeight: FontWeight.w600)),
                if (_sheetNames.isNotEmpty)
                  Row(
                    mainAxisSize: MainAxisSize.min,
                    children: [
                      const Text('Sheet: '),
                      const SizedBox(width: 8),
                      DropdownButton<String>(
                        value: _activeSheet,
                        items: _sheetNames
                            .map((s) =>
                                DropdownMenuItem(value: s, child: Text(s)))
                            .toList(),
                        onChanged: (v) {
                          if (v == null) return;
                          setState(() => _activeSheet = v);
                          _loadSheetToGrid(v);
                        },
                      ),
                    ],
                  ),
                if (_columns.isNotEmpty)
                  Text('Rows: ${_rows.length} | Cols: ${_columns.length}'),
              ],
            ),
          ),
          const Divider(height: 1),
          Expanded(
            child: _columns.isEmpty
                ? const Center(
                    child: Text(
                        'Bấm "Create sample" hoặc "Open .xlsx" để bắt đầu.'),
                  )
                : PlutoGrid(
                    key: ValueKey(
                        '${_activeSheet}_${_columns.length}_${_rows.length}'), // ✅ Force rebuild khi data thay đổi
                    columns: _columns,
                    rows: _rows,
                    onLoaded: (event) {
                      _manager = event.stateManager;
                      _manager!.setShowColumnFilter(true);
                    },
                    configuration: const PlutoGridConfiguration(),
                  ),
          ),
        ],
      ),
    );
  }

  Future<void> _openExcel() async {
    try {
      final result = await FilePicker.platform.pickFiles(
        type: FileType.custom,
        allowedExtensions: const ['xlsx'],
        withData: true, // quan trọng trên macOS sandbox: lấy bytes trực tiếp
      );

      if (result == null || result.files.isEmpty) return;

      final file = result.files.single;
      final bytes = file.bytes ?? await File(file.path!).readAsBytes();

      debugPrint('Picked file: ${file.name}, bytes=${bytes.length}');
      if (bytes.length < 200) {
        _showSnack(
            'File bytes quá nhỏ (${bytes.length}). Có thể chưa có quyền đọc (sandbox).');
        return;
      }

      // Optional diagnostics: list zip entries
      try {
        final arch = ZipDecoder().decodeBytes(bytes);
        debugPrint('Archive entries for ${file.name}:\n' +
            arch.files.map((f) => '${f.name} (${f.size})').join('\n'));

        final wb = arch.files.firstWhere(
          (f) => f.name == 'xl/workbook.xml',
          orElse: () => ArchiveFile('', 0, []),
        );
        if (wb.name.isNotEmpty) {
          final content = utf8.decode(wb.content);
          final regex = RegExp(r"<sheet\s+[^>]*>", multiLine: true);
          final matches =
              regex.allMatches(content).map((m) => m.group(0)).toList();
          debugPrint('Workbook sheets for ${file.name}:');
          for (final m in matches) {
            debugPrint(m ?? '');
          }
        }
      } catch (e) {
        debugPrint('Zip decode failed for ${file.name}: $e');
      }

      Excel excel;
      try {
        excel = Excel.decodeBytes(bytes);
      } catch (e, st) {
        debugPrint('Decode failed: $e\n$st');
        _showSnack(
            'Excel parser failed: $e\nTip: thử re-save file thành “plain .xlsx” (không chart/merge/style nặng).');
        return;
      }

      final names = excel.tables.keys.toList();
      if (names.isEmpty) {
        _showSnack('No sheets found.');
        return;
      }

      setState(() {
        _excel = excel;
        _openedPath = file.path; // có thể null cũng ok
        _sheetNames = names;
        _activeSheet = names.first;
      });

      _loadSheetToGrid(names.first);
      _showSnack('Opened: ${file.name}');
    } catch (e) {
      _showSnack('Open error: $e');
    }
  }

  void _createSampleWorkbook() {
    final excel = Excel.createExcel();

    final defaultName = excel.getDefaultSheet() ?? 'Sheet1';
    excel.rename(defaultName, 'Suite_A');
    excel.setDefaultSheet('Suite_A');

    final sheet1 = excel['Suite_A'];
    sheet1.appendRow(['TestCaseID', 'Title', 'Status', 'Owner']);
    sheet1.appendRow(['TC_A_001', 'Login with valid account', 'New', 'Minh']);
    sheet1.appendRow(
        ['TC_A_002', 'Login with wrong password', 'In Progress', 'Minh']);
    sheet1.appendRow(['TC_A_003', 'Logout', 'Done', 'QA']);

    final sheet2 = excel['Suite_B'];
    sheet2.appendRow(['TestCaseID', 'Module', 'Priority', 'Note']);
    sheet2.appendRow(['TC_B_001', 'Payment', 1, 'Critical path']);
    sheet2.appendRow(['TC_B_002', 'Transfer', 2, '']);

    final names = excel.tables.keys.toList();

    setState(() {
      _excel = excel;
      _openedPath = null;
      _sheetNames = names;
      _activeSheet = 'Suite_A';
    });

    _loadSheetToGrid(_activeSheet!);
    _showSnack('Sample workbook created (in-memory). Now you can Save As.');
  }

  void _loadSheetToGrid(String sheetName) {
    final excel = _excel;
    if (excel == null) return;

    final sheet = excel.tables[sheetName];
    if (sheet == null) {
      _showSnack('Sheet not found: $sheetName');
      return;
    }

    final sheetRows = sheet.rows;

    int maxCol = 0;
    for (final r in sheetRows) {
      if (r.length > maxCol) maxCol = r.length;
    }

    if (maxCol == 0) {
      setState(() {
        _columns = [];
        _rows = [];
      });
      return;
    }

    final columns = List<PlutoColumn>.generate(maxCol, (c) {
      final title = _excelColumnName(c);
      return PlutoColumn(
        title: title,
        field: 'c$c',
        type: PlutoColumnType.text(),
        enableEditingMode: true,
      );
    });

    final rows = <PlutoRow>[];
    for (int r = 0; r < sheetRows.length; r++) {
      final row = sheetRows[r];
      final cells = <String, PlutoCell>{};
      for (int c = 0; c < maxCol; c++) {
        final data = (c < row.length) ? row[c] : null;
        final value = data?.value; // dynamic
        cells['c$c'] = PlutoCell(value: value?.toString() ?? '');
      }
      rows.add(PlutoRow(cells: cells));
    }

    setState(() {
      _columns = columns;
      _rows = rows;
    });
  }

  void _addRow() {
    final manager = _manager;
    if (manager == null) return;

    final cells = <String, PlutoCell>{};
    for (int c = 0; c < _columns.length; c++) {
      cells['c$c'] = PlutoCell(value: '');
    }

    manager.appendRows([PlutoRow(cells: cells)]);
    setState(() {
      _rows = manager.rows;
    });
  }

  void _addColumn() {
    final manager = _manager;
    if (manager == null) return;

    final idx = _columns.length;
    final field = 'c$idx';

    final newCol = PlutoColumn(
      title: _excelColumnName(idx),
      field: field,
      type: PlutoColumnType.text(),
      enableEditingMode: true,
    );

    manager.insertColumns(idx, [newCol]);

    // add empty cell for existing rows
    for (final r in manager.rows) {
      r.cells[field] = PlutoCell(value: '');
    }

    setState(() {
      _columns = manager.columns;
      _rows = manager.rows;
    });
  }

  Future<void> _saveAsExcel() async {
    try {
      final manager = _manager;
      final active = _activeSheet;
      if (_excel == null || manager == null || active == null) return;

      final suggested = _openedPath == null
          ? 'edited.xlsx'
          : 'edited_${p.basename(_openedPath!)}';

      final savePath = await FilePicker.platform.saveFile(
        dialogTitle: 'Save As',
        fileName: suggested,
        type: FileType.custom,
        allowedExtensions: const ['xlsx'],
      );
      if (savePath == null) return;

      // ✅ SỬA TRỰC TIẾP file gốc (_excel) thay vì tạo mới
      // Clear active sheet trước
      final activeSheet = _excel!.tables[active];
      if (activeSheet != null) {
        // Xóa tất cả cells trong active sheet
        activeSheet.rows.clear();
      }

      // Ghi lại data từ grid vào active sheet
      final destSheet = _excel![active];
      _writeGridToSheet(destSheet, manager);

      // Save file gốc đã được sửa
      final bytes = _excel!.save();
      if (bytes == null) {
        _showSnack('Save failed: bytes is null.');
        return;
      }

      final outFile =
          File(savePath.endsWith('.xlsx') ? savePath : '$savePath.xlsx');
      await outFile.writeAsBytes(bytes, flush: true);

      _showSnack('Saved: ${outFile.path}');
    } catch (e, st) {
      debugPrint('Save error: $e\n$st');
      _showSnack('Save error: $e');
    }
  }

  void _writeGridToSheet(Sheet sheet, PlutoGridStateManager manager) {
    final colCount = manager.columns.length;
    final rowCount = manager.rows.length;

    // ✅ Dùng updateCell thay vì appendRow để tránh unmodifiable list issue
    for (int rowIdx = 0; rowIdx < rowCount; rowIdx++) {
      final r = manager.rows[rowIdx];

      for (int colIdx = 0; colIdx < colCount; colIdx++) {
        final text = (r.cells['c$colIdx']?.value ?? '').toString();
        final value = _tryParseValue(text);

        // updateCell với CellIndex (row, col) - zero-based
        sheet.updateCell(
          CellIndex.indexByColumnRow(columnIndex: colIdx, rowIndex: rowIdx),
          value,
        );
      }
    }
  }

  dynamic _tryParseValue(String text) {
    final t = text.trim();
    if (t.isEmpty) return null;

    final low = t.toLowerCase();
    if (low == 'true') return true;
    if (low == 'false') return false;

    final i = int.tryParse(t);
    if (i != null) return i;

    final d = double.tryParse(t);
    if (d != null) return d;

    // Nếu bạn thật sự cần formula ở 3.0.0:
    // return Formula(t);  (t bắt đầu bằng '=')
    // Nhưng để demo testcase text là đủ, nên để dạng string cho chắc.
    return t;
  }

  String _excelColumnName(int index) {
    int n = index;
    String s = '';
    while (true) {
      final r = n % 26;
      s = String.fromCharCode(65 + r) + s;
      n = (n ~/ 26) - 1;
      if (n < 0) break;
    }
    return s;
  }

  void _showSnack(String msg) {
    if (!mounted) return;
    ScaffoldMessenger.of(context).showSnackBar(SnackBar(content: Text(msg)));
  }
}

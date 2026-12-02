part of excel_community;

/// A memory-efficient Excel writer that writes rows directly to XML
/// StringBuffers without building Sheet/Data DOM objects.
///
/// Designed for large files (400k+ rows) in browser environments where
/// the DOM-based [Excel] class would run out of memory.
///
/// Supports multiple sheets, mixed cell types, shared strings, and
/// optional cell styling (fonts, fills, borders, alignment).
/// Does NOT support charts, merged cells, or formulas.
///
/// ```dart
/// final headerStyle = CellStyle(
///   bold: true,
///   fontColorHex: ExcelColor.white,
///   backgroundColorHex: ExcelColor.blue,
/// );
///
/// final writer = ExcelStreamWriter(sheetName: 'Sales');
/// writer.addHeaderRow(['Month', 'Revenue'], headerStyle: headerStyle);
/// writer.addRow([TextCellValue('Jan'), IntCellValue(1000)]);
///
/// final bytes = writer.encode();
/// ```
class ExcelStreamWriter {
  /// Shared strings: value → index (global across all sheets).
  final Map<String, int> _sharedStrings = {};
  int _sharedStringCount = 0;

  /// Per-sheet data.
  final List<_StreamSheet> _sheets = [];
  late _StreamSheet _activeSheet;

  bool _encoded = false;

  // ── Streamed mode (ExcelStreamWriter.streamed) ────────────────────
  // Sheets go into [_zip] entry by entry as rows arrive; nothing of a
  // finished sheet stays in memory.
  final ZipStreamWriter? _zip;
  final bool _inlineStrings;

  /// Rows kept in the sheet buffer before they are flushed to the zip.
  final int flushRows;
  static const int _flushBytes = 1 << 20;
  int _rowsSinceFlush = 0;
  bool _finished = false;

  static const String _worksheetPrefix =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
      '<sheetData>';
  static const String _sheetDataEnd = '</sheetData>';
  static const String _worksheetEnd = '</worksheet>';

  /// Workbook-level defined names, in the order they were added: name → reference.
  final Map<String, String> _definedNames = {};

  /// A defined name Excel accepts: a letter, `_` or `\` first, then letters,
  /// digits, `_` and `.`; not a cell reference such as `A1` or `R1C1`.
  static final RegExp _definedNamePattern =
      RegExp(r'^[A-Za-z_\\][A-Za-z0-9_.]*$');
  static final RegExp _cellReferencePattern =
      RegExp(r'^([A-Za-z]{1,3}[0-9]+|[Rr][0-9]*[Cc][0-9]*)$');

  // ── Style registries ──────────────────────────────────────────────
  // Index 0 in each list is the default (unstyled) entry.

  /// Unique font definitions. Index 0 = default Calibri 11.
  final List<_FontStyle> _fonts = [
    _FontStyle(fontSize: 11, fontFamily: 'Calibri'),
  ];

  /// Unique fill patterns. Index 0 = none, index 1 = gray125 (required by Excel).
  final List<String> _fills = ['none', 'gray125'];

  /// Unique border sets. Index 0 = empty borders.
  final List<_BorderSet> _borders = [
    _BorderSet(
      leftBorder: Border(),
      rightBorder: Border(),
      topBorder: Border(),
      bottomBorder: Border(),
      diagonalBorder: Border(),
      diagonalBorderUp: false,
      diagonalBorderDown: false,
    ),
  ];

  /// Unique cellXf records (font+fill+border+alignment combo).
  /// Each entry is a tuple: (fontId, fillId, borderId, CellStyle?).
  /// Index 0 = default unstyled xf.
  final List<_StreamXf> _xfs = [
    _StreamXf(fontId: 0, fillId: 0, borderId: 0, style: null),
  ];

  /// Cache: CellStyle → xfId for deduplication.
  final Map<CellStyle, int> _styleToXfId = {};

  /// Create a new streaming writer. The first sheet is created automatically.
  ExcelStreamWriter({String sheetName = 'Sheet1'})
      : _zip = null,
        _inlineStrings = false,
        flushRows = 0 {
    _activeSheet = _StreamSheet(sheetName);
    _sheets.add(_activeSheet);
  }

  /// A writer that streams the workbook into [zip] while rows arrive: every
  /// [flushRows] rows (or 1 MiB of XML) the sheet buffer is written into the
  /// sheet's zip entry and dropped, so a sheet of any length costs the memory
  /// of its pending rows only. With [inlineStrings] text cells are written in
  /// place (`t="inlineStr"`), so no string table grows with the rows; the
  /// shared strings part is then empty. [finish] closes the last sheet and
  /// writes the workbook parts; the caller finishes [zip]. [encode] is not
  /// available in this mode.
  ExcelStreamWriter.streamed(
    ZipStreamWriter zip, {
    String sheetName = 'Sheet1',
    bool inlineStrings = true,
    this.flushRows = 2000,
  })  : _zip = zip,
        _inlineStrings = inlineStrings {
    _activeSheet = _StreamSheet(sheetName);
    _sheets.add(_activeSheet);
    _openSheetEntry();
  }

  bool get _streamed => _zip != null;

  void _openSheetEntry() {
    // Not large: Excel asks to repair a workbook whose parts announce zip64
    // without needing it, and a sheet Excel can open stays far below 4 GiB.
    _zip!.beginEntry('xl/worksheets/sheet${_sheets.length}.xml');
    _activeSheet.buffer.write(_worksheetPrefix);
  }

  void _flushSheet() {
    final buffer = _activeSheet.buffer;
    if (buffer.isEmpty) return;
    _zip!.write(utf8.encoder.convert(buffer.toString()));
    buffer.clear();
    _rowsSinceFlush = 0;
  }

  void _closeSheetEntry() {
    _activeSheet.buffer.write(_worksheetSuffix(_activeSheet));
    _flushSheet();
    _zip!.endEntry();
  }

  /// The end of a sheet's XML: the sheet data closed, its list validations,
  /// the worksheet closed.
  static String _worksheetSuffix(_StreamSheet sheet) {
    final validations = sheet.listValidations;
    if (validations.isEmpty) return '$_sheetDataEnd$_worksheetEnd';
    final buf = StringBuffer(_sheetDataEnd);
    buf.write('<dataValidations count="${validations.length}">');
    for (final validation in validations) {
      buf.write('<dataValidation type="list" allowBlank="1" '
          'showInputMessage="1" showErrorMessage="1"');
      if (validation.allowOtherValues) buf.write(' errorStyle="warning"');
      buf.write(' sqref="${_escapeXmlStream(validation.sqref)}">');
      buf.write(
          '<formula1>${_escapeXmlStream(validation.formula)}</formula1>');
      buf.write('</dataValidation>');
    }
    buf.write('</dataValidations>');
    buf.write(_worksheetEnd);
    return buf.toString();
  }

  /// Adds a drop-down to the cells [sqref] of the active sheet
  /// (`"C2:C1048576"`, several ranges separated by spaces): they take a value
  /// of [listFormula], a defined name ([addDefinedName]) or a range such as
  /// `Parameters!$B$3:$B$13`. Blank cells stay allowed. A value outside the
  /// list is refused, or with [allowOtherValues] only warned about. Written
  /// when the sheet closes, so it can be added at any time while the sheet is
  /// active.
  void addListValidation(String sqref, String listFormula,
      {bool allowOtherValues = false}) {
    _checkWritable();
    if (sqref.trim().isEmpty) {
      throw ArgumentError.value(sqref, 'sqref', 'must name a range');
    }
    if (listFormula.trim().isEmpty) {
      throw ArgumentError.value(listFormula, 'listFormula', 'must name a list');
    }
    _activeSheet.listValidations
        .add(_ListValidation(sqref, listFormula, allowOtherValues));
  }

  /// Adds the workbook-level defined name [name] for [reference] (an absolute
  /// range such as `Parameters!$B$3:$B$13`; quote a sheet name with spaces:
  /// `'My sheet'!$A$1:$A$9`), for formulas and list validations. Written with
  /// the workbook part, so it can be added at any time before [finish] or
  /// [encode].
  void addDefinedName(String name, String reference) {
    _checkWritable();
    if (!_definedNamePattern.hasMatch(name) ||
        _cellReferencePattern.hasMatch(name)) {
      throw ArgumentError.value(name, 'name', 'is not a valid defined name');
    }
    if (_definedNames.keys
        .any((existing) => existing.toLowerCase() == name.toLowerCase())) {
      throw ArgumentError.value(name, 'name', 'is already defined');
    }
    _definedNames[name] = reference;
  }

  /// Streamed mode only: closes the last sheet and writes the workbook
  /// parts into the zip. Nothing can be added afterwards.
  void finish() {
    final zip = _zip;
    if (zip == null) throw StateError('finish() is for ExcelStreamWriter.streamed; use encode()');
    if (_finished) throw StateError('finish() can only be called once');
    _finished = true;
    _closeSheetEntry();
    void part(String name, String content) =>
        zip.addEntry(name, utf8.encoder.convert(content), method: ZipEntryMethod.deflate);
    part('xl/workbook.xml', _buildWorkbook());
    part('xl/_rels/workbook.xml.rels', _buildWorkbookRels());
    part('xl/styles.xml', _buildStyles());
    part('xl/sharedStrings.xml', _buildSharedStrings());
    part('_rels/.rels', _buildRootRels());
    part('[Content_Types].xml', _buildContentTypes());
  }

  void _checkWritable() {
    if (_encoded) throw StateError('Cannot add rows after encode()');
    if (_finished) throw StateError('Cannot add rows after finish()');
  }

  /// Add a new sheet and make it the active target for [addRow].
  ExcelStreamWriter addSheet(String name) {
    _checkWritable();
    if (_streamed) _closeSheetEntry();
    _activeSheet = _StreamSheet(name);
    _sheets.add(_activeSheet);
    if (_streamed) _openSheetEntry();
    return this;
  }

  /// Add a header row of text values to the active sheet.
  ///
  /// If [headerStyle] is provided, every cell in the header row
  /// will use that style (e.g. bold, colored background).
  void addHeaderRow(List<String> headers, {CellStyle? headerStyle}) {
    final values = headers.map((h) => TextCellValue(h)).toList();
    final styles = headerStyle != null
        ? List<CellStyle?>.filled(headers.length, headerStyle)
        : null;
    addRow(values, styles: styles);
  }

  /// Add a data row to the active sheet.
  ///
  /// [styles] is an optional parallel list of [CellStyle] for each cell.
  /// Pass `null` for unstyled cells within the list.
  void addRow(List<CellValue?> values, {List<CellStyle?>? styles}) {
    _checkWritable();

    final rowIndex = _activeSheet.rowCount;
    final buffer = _activeSheet.buffer;

    buffer.write('<row r="');
    buffer.write(rowIndex + 1);
    buffer.write('">');

    for (var col = 0; col < values.length; col++) {
      final value = values[col];
      if (value == null) continue;
      final style =
          (styles != null && col < styles.length) ? styles[col] : null;
      _writeCell(buffer, col, rowIndex, value, style);
    }

    buffer.write('</row>');
    _activeSheet.rowCount++;
    if (_streamed && (++_rowsSinceFlush >= flushRows || buffer.length >= _flushBytes)) {
      _flushSheet();
    }
  }

  // ── Cell writing ─────────────────────────────────────────────────

  void _writeCell(
      StringBuffer buffer, int col, int row, CellValue value,
      [CellStyle? style]) {
    final cellRef = getCellId(col, row);

    buffer.write('<c r="');
    buffer.write(cellRef);
    buffer.write('"');

    if (value is TextCellValue) {
      buffer.write(_inlineStrings ? ' t="inlineStr"' : ' t="s"');
    } else if (value is BoolCellValue) {
      buffer.write(' t="b"');
    }

    // Apply style index if provided
    if (style != null) {
      final xfId = _resolveStyleId(style);
      buffer.write(' s="');
      buffer.write(xfId);
      buffer.write('"');
    }

    if (_inlineStrings && value is TextCellValue) {
      buffer.write('><is><t xml:space="preserve">');
      buffer.write(_escapeXmlStream(value.toString()));
      buffer.write('</t></is></c>');
      return;
    }

    buffer.write('><v>');

    switch (value) {
      case TextCellValue():
        final text = value.toString();
        var idx = _sharedStrings[text];
        if (idx == null) {
          idx = _sharedStringCount++;
          _sharedStrings[text] = idx;
        }
        buffer.write(idx);
        break;
      case IntCellValue():
        buffer.write(value.write(null));
        break;
      case DoubleCellValue():
        buffer.write(value.write(null));
        break;
      case BoolCellValue():
        buffer.write(value.write(null));
        break;
      case DateCellValue():
        buffer.write(value.write(null));
        break;
      case TimeCellValue():
        buffer.write(value.write(null));
        break;
      case DateTimeCellValue():
        buffer.write(value.write(null));
        break;
      case FormulaCellValue():
        break;
    }

    buffer.write('</v></c>');
  }

  // ── Style resolution ────────────────────────────────────────────

  /// Returns the xfId for a [CellStyle], registering new font/fill/border
  /// entries as needed. Uses a cache for deduplication.
  int _resolveStyleId(CellStyle style) {
    final cached = _styleToXfId[style];
    if (cached != null) return cached;

    // -- Font --
    final font = _FontStyle(
      bold: style.isBold,
      italic: style.isItalic,
      fontColorHex: style.fontColor,
      underline: style.underline,
      fontSize: style.fontSize,
      fontFamily: style.fontFamily,
    );
    int fontId = _fonts.indexOf(font);
    if (fontId == -1) {
      fontId = _fonts.length;
      _fonts.add(font);
    }

    // -- Fill --
    final bgHex = style.backgroundColor.colorHex;
    int fillId;
    if (bgHex == 'none') {
      fillId = 0;
    } else {
      fillId = _fills.indexOf(bgHex);
      if (fillId == -1) {
        fillId = _fills.length;
        _fills.add(bgHex);
      }
    }

    // -- Border --
    final borderSet = _BorderSet(
      leftBorder: style.leftBorder,
      rightBorder: style.rightBorder,
      topBorder: style.topBorder,
      bottomBorder: style.bottomBorder,
      diagonalBorder: style.diagonalBorder,
      diagonalBorderUp: style.diagonalBorderUp,
      diagonalBorderDown: style.diagonalBorderDown,
    );
    int borderId = _borders.indexOf(borderSet);
    if (borderId == -1) {
      borderId = _borders.length;
      _borders.add(borderSet);
    }

    // -- XF record --
    final xf = _StreamXf(
        fontId: fontId, fillId: fillId, borderId: borderId, style: style);
    int xfId = _xfs.indexOf(xf);
    if (xfId == -1) {
      xfId = _xfs.length;
      _xfs.add(xf);
    }

    _styleToXfId[style] = xfId;
    return xfId;
  }

  // ── Encoding ─────────────────────────────────────────────────────

  /// Encode all sheets into XLSX bytes.
  List<int> encode() {
    if (_streamed) throw StateError('encode() is not available for ExcelStreamWriter.streamed; use finish()');
    if (_encoded) throw StateError('encode() can only be called once');
    _encoded = true;

    final archive = Archive();

    // 1. [Content_Types].xml
    archive.addFile(_makeArchiveFile(
        '[Content_Types].xml', _buildContentTypes()));

    // 2. _rels/.rels
    archive.addFile(_makeArchiveFile('_rels/.rels', _buildRootRels()));

    // 3. xl/_rels/workbook.xml.rels
    archive.addFile(_makeArchiveFile(
        'xl/_rels/workbook.xml.rels', _buildWorkbookRels()));

    // 4. xl/workbook.xml
    archive.addFile(
        _makeArchiveFile('xl/workbook.xml', _buildWorkbook()));

    // 5. xl/styles.xml
    archive.addFile(
        _makeArchiveFile('xl/styles.xml', _buildStyles()));

    // 6. xl/sharedStrings.xml
    archive.addFile(_makeArchiveFile(
        'xl/sharedStrings.xml', _buildSharedStrings()));

    // 7. xl/worksheets/sheetN.xml for each sheet
    for (var i = 0; i < _sheets.length; i++) {
      archive.addFile(_makeArchiveFile(
          'xl/worksheets/sheet${i + 1}.xml',
          _buildWorksheet(_sheets[i])));
    }

    return ZipEncoder().encode(archive);
  }

  /// Web convenience: encode + trigger browser download.
  List<int>? save({String fileName = 'ExcelStream.xlsx'}) {
    final bytes = encode();
    return helper.SavingHelper.saveFile(bytes, fileName);
  }

  ArchiveFile _makeArchiveFile(String name, String content) {
    final bytes = utf8.encode(content);
    return ArchiveFile(name, bytes.length, bytes)
      ..compression = _noCompression.contains(name)
          ? CompressionType.none
          : CompressionType.deflate;
  }

  // ── XML builders ──────────────────────────────────────────────────

  String _buildContentTypes() {
    final buf = StringBuffer();
    buf.write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>');
    buf.write('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">');
    buf.write('<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>');
    buf.write('<Default Extension="xml" ContentType="application/xml"/>');
    buf.write('<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>');
    buf.write('<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>');
    buf.write('<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>');
    for (var i = 0; i < _sheets.length; i++) {
      buf.write('<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>');
    }
    buf.write('</Types>');
    return buf.toString();
  }

  String _buildRootRels() {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>';
  }

  String _buildWorkbookRels() {
    final buf = StringBuffer();
    buf.write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>');
    buf.write('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">');
    for (var i = 0; i < _sheets.length; i++) {
      buf.write('<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>');
    }
    final stylesRid = _sheets.length + 1;
    final sharedStringsRid = _sheets.length + 2;
    buf.write('<Relationship Id="rId$stylesRid" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>');
    buf.write('<Relationship Id="rId$sharedStringsRid" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>');
    buf.write('</Relationships>');
    return buf.toString();
  }

  String _buildWorkbook() {
    final buf = StringBuffer();
    buf.write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>');
    buf.write('<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">');
    buf.write('<sheets>');
    for (var i = 0; i < _sheets.length; i++) {
      buf.write('<sheet name="${_escapeXmlStream(_sheets[i].name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>');
    }
    buf.write('</sheets>');
    if (_definedNames.isNotEmpty) {
      buf.write('<definedNames>');
      for (final MapEntry(key: name, value: reference)
          in _definedNames.entries) {
        buf.write('<definedName name="${_escapeXmlStream(name)}">'
            '${_escapeXmlStream(reference)}</definedName>');
      }
      buf.write('</definedNames>');
    }
    buf.write('</workbook>');
    return buf.toString();
  }

  // ── Full styles.xml builder ──────────────────────────────────────

  String _buildStyles() {
    final buf = StringBuffer();
    buf.write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>');
    buf.write('<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">');

    // Fonts
    buf.write('<fonts count="${_fonts.length}">');
    for (final font in _fonts) {
      buf.write('<font>');
      if (font.isBold) buf.write('<b/>');
      if (font.isItalic) buf.write('<i/>');
      if (font.underline == Underline.Single) {
        buf.write('<u/>');
      } else if (font.underline == Underline.Double) {
        buf.write('<u val="double"/>');
      }
      if (font.fontSize != null) {
        buf.write('<sz val="${font.fontSize}"/>');
      }
      if (font.fontColor.colorHex != 'FF000000' &&
          font.fontColor.colorHex != 'none') {
        buf.write('<color rgb="${font.fontColor.colorHex}"/>');
      }
      if (font.fontFamily != null && font.fontFamily!.isNotEmpty) {
        buf.write('<name val="${_escapeXmlStream(font.fontFamily!)}"/>');
      }
      buf.write('</font>');
    }
    buf.write('</fonts>');

    // Fills
    buf.write('<fills count="${_fills.length}">');
    for (final fill in _fills) {
      if (fill == 'none' || fill == 'gray125' || fill == 'lightGray') {
        buf.write('<fill><patternFill patternType="$fill"/></fill>');
      } else {
        // Solid color fill
        buf.write('<fill><patternFill patternType="solid">');
        buf.write('<fgColor rgb="$fill"/>');
        buf.write('<bgColor rgb="$fill"/>');
        buf.write('</patternFill></fill>');
      }
    }
    buf.write('</fills>');

    // Borders
    buf.write('<borders count="${_borders.length}">');
    for (final bs in _borders) {
      buf.write('<border');
      if (bs.diagonalBorderDown) buf.write(' diagonalDown="1"');
      if (bs.diagonalBorderUp) buf.write(' diagonalUp="1"');
      buf.write('>');

      _writeBorderSide(buf, 'left', bs.leftBorder);
      _writeBorderSide(buf, 'right', bs.rightBorder);
      _writeBorderSide(buf, 'top', bs.topBorder);
      _writeBorderSide(buf, 'bottom', bs.bottomBorder);
      _writeBorderSide(buf, 'diagonal', bs.diagonalBorder);

      buf.write('</border>');
    }
    buf.write('</borders>');

    // CellStyleXfs (base styles)
    buf.write('<cellStyleXfs count="1">');
    buf.write('<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>');
    buf.write('</cellStyleXfs>');

    // CellXfs (actual cell format records)
    buf.write('<cellXfs count="${_xfs.length}">');
    for (final xf in _xfs) {
      buf.write('<xf');
      buf.write(' numFmtId="0"');
      buf.write(' fontId="${xf.fontId}"');
      buf.write(' fillId="${xf.fillId}"');
      buf.write(' borderId="${xf.borderId}"');
      buf.write(' xfId="0"');
      if (xf.fontId != 0) buf.write(' applyFont="1"');
      if (xf.fillId != 0) buf.write(' applyFill="1"');
      if (xf.borderId != 0) buf.write(' applyBorder="1"');

      final style = xf.style;
      final hasAlignment = style != null &&
          (style.horizontalAlignment != HorizontalAlign.Left ||
              style.verticalAlignment != VerticalAlign.Bottom ||
              style.wrap != null);

      if (hasAlignment) {
        buf.write(' applyAlignment="1"');
      }

      if (hasAlignment) {
        buf.write('><alignment');
        buf.write(
            ' horizontal="${style.horizontalAlignment.toString().split('.').last.toLowerCase()}"');
        buf.write(
            ' vertical="${style.verticalAlignment.toString().split('.').last.toLowerCase()}"');
        if (style.wrap == TextWrapping.WrapText) {
          buf.write(' wrapText="1"');
        } else if (style.wrap == TextWrapping.Clip) {
          buf.write(' shrinkToFit="1"');
        }
        buf.write('/></xf>');
      } else {
        buf.write('/>');
      }
    }
    buf.write('</cellXfs>');

    buf.write('</styleSheet>');
    return buf.toString();
  }

  void _writeBorderSide(StringBuffer buf, String side, Border border) {
    final style = border.borderStyle;
    final color = border.borderColorHex;

    if (style == null && color == null) {
      buf.write('<$side/>');
    } else {
      buf.write('<$side');
      if (style != null) buf.write(' style="${style.style}"');
      buf.write('>');
      if (color != null) {
        buf.write('<color rgb="$color"/>');
      }
      buf.write('</$side>');
    }
  }

  String _buildSharedStrings() {
    final count = _sharedStringCount;
    final buf = StringBuffer();
    buf.write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>');
    buf.write('<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="$count" uniqueCount="$count">');

    // Build sorted list by index
    final sorted = List<String?>.filled(count, null);
    _sharedStrings.forEach((text, idx) {
      sorted[idx] = text;
    });

    for (final text in sorted) {
      buf.write('<si><t xml:space="preserve">');
      buf.write(_escapeXmlStream(text ?? ''));
      buf.write('</t></si>');
    }

    buf.write('</sst>');
    return buf.toString();
  }

  String _buildWorksheet(_StreamSheet sheet) {
    final buf = StringBuffer();
    buf.write(_worksheetPrefix);
    buf.write(sheet.buffer);
    buf.write(_worksheetSuffix(sheet));
    return buf.toString();
  }

  static String _escapeXmlStream(String text) {
    if (!text.contains('&') &&
        !text.contains('<') &&
        !text.contains('>') &&
        !text.contains('"') &&
        !text.contains("'")) {
      return text;
    }
    return text
        .replaceAll('&', '&amp;')
        .replaceAll('<', '&lt;')
        .replaceAll('>', '&gt;')
        .replaceAll('"', '&quot;')
        .replaceAll("'", '&apos;');
  }
}

/// Internal per-sheet state for the streaming writer.
class _StreamSheet {
  final String name;
  final StringBuffer buffer = StringBuffer();
  int rowCount = 0;

  /// The list validations ([ExcelStreamWriter.addListValidation]), written
  /// after the sheet data when the sheet closes.
  final List<_ListValidation> listValidations = [];

  _StreamSheet(this.name);
}

/// A drop-down on a range of a sheet: the cells take a value of [formula]
/// (a defined name or a range).
class _ListValidation {
  final String sqref;
  final String formula;
  final bool allowOtherValues;

  const _ListValidation(this.sqref, this.formula, this.allowOtherValues);
}

/// Internal cellXf record for style deduplication.
class _StreamXf extends Equatable {
  final int fontId;
  final int fillId;
  final int borderId;
  final CellStyle? style;

  const _StreamXf({
    required this.fontId,
    required this.fillId,
    required this.borderId,
    required this.style,
  });

  @override
  List<Object?> get props => [fontId, fillId, borderId, style];
}

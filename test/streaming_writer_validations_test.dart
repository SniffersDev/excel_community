import 'dart:convert';
import 'dart:typed_data';

import 'package:archive/archive.dart';
import 'package:excel_community/excel_community.dart';
import 'package:test/test.dart';

// ExcelStreamWriter writes workbook-level defined names and list validations
// (drop-downs), in memory (encode) and streamed (finish): a sheet of allowed
// values names its lists, and the other sheets' columns pick from them.

class _MemorySink implements ByteSink {
  final BytesBuilder builder = BytesBuilder(copy: false);
  @override
  void add(Uint8List bytes) => builder.add(bytes);
}

String _part(List<int> bytes, String name) => utf8.decode(
    ZipDecoder().decodeBytes(bytes).findFile(name)!.content as List<int>);

void _fill(ExcelStreamWriter writer) {
  writer.addHeaderRow(['siteName', 'typeCode']);
  writer.addRow([TextCellValue('Site'), TextCellValue('CHEMICAL')]);
  writer.addListValidation(r'B2:B1048576', 'siteTypeCode');
  writer.addListValidation(r'C2:C1048576', 'countryCode',
      allowOtherValues: true);
  writer.addSheet('Parameters');
  writer.addHeaderRow(['siteTypeCode', 'countryCode']);
  writer.addRow([TextCellValue('CHEMICAL'), TextCellValue('BE')]);
  writer.addRow([TextCellValue('GASPLANT'), TextCellValue('NL')]);
  writer.addDefinedName('siteTypeCode', r'Parameters!$A$2:$A$3');
  writer.addDefinedName('countryCode', r'Parameters!$B$2:$B$3');
}

/// With [readBack] the workbook is also read with [Excel.decodeBytes], which
/// does not read the inline strings of a streamed workbook (the streamed
/// tests read those back through ExcelStreamReader).
void _expectParts(List<int> bytes, {bool readBack = true}) {
  final workbook = _part(bytes, 'xl/workbook.xml');
  expect(
    workbook,
    contains(
      '</sheets><definedNames>'
      r'<definedName name="siteTypeCode">Parameters!$A$2:$A$3</definedName>'
      r'<definedName name="countryCode">Parameters!$B$2:$B$3</definedName>'
      '</definedNames></workbook>',
    ),
  );

  final sites = _part(bytes, 'xl/worksheets/sheet1.xml');
  expect(sites, contains('</sheetData><dataValidations count="2">'));
  expect(
    sites,
    contains(
      '<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" '
      'sqref="B2:B1048576"><formula1>siteTypeCode</formula1></dataValidation>',
    ),
  );
  expect(
      sites,
      contains(
          'errorStyle="warning" sqref="C2:C1048576"><formula1>countryCode</formula1>'));
  expect(sites, endsWith('</dataValidations></worksheet>'));

  // A sheet without validations ends as before.
  expect(_part(bytes, 'xl/worksheets/sheet2.xml'),
      endsWith('</sheetData></worksheet>'));

  if (!readBack) return;
  // The workbook still reads back.
  final excel = Excel.decodeBytes(bytes);
  expect(excel.tables.keys, ['Sheet1', 'Parameters']);
  expect(excel.tables['Parameters']!.rows[2][0]?.value.toString(), 'GASPLANT');
}

void main() {
  test('encode writes the defined names and the list validations', () {
    final writer = ExcelStreamWriter();
    _fill(writer);

    _expectParts(writer.encode());
  });

  test('a streamed workbook writes them too, the validations with their sheet',
      () {
    final sink = _MemorySink();
    final zip = ZipStreamWriter(sink);
    final writer = ExcelStreamWriter.streamed(zip, flushRows: 1);
    _fill(writer);
    writer.finish();
    zip.finish();

    _expectParts(sink.builder.toBytes(), readBack: false);
  });

  test('a name Excel would refuse, or one defined twice, is an error', () {
    final writer = ExcelStreamWriter();
    for (final name in ['1abc', 'A1', 'R1C1', 'has space', '']) {
      expect(() => writer.addDefinedName(name, r'Sheet1!$A$1'),
          throwsArgumentError,
          reason: name);
    }
    writer.addDefinedName('list', r'Sheet1!$A$1');
    expect(() => writer.addDefinedName('LIST', r'Sheet1!$A$2'),
        throwsArgumentError);
    expect(() => writer.addListValidation('', 'list'), throwsArgumentError);
  });
}

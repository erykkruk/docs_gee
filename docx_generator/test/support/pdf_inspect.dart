import 'dart:convert';
import 'dart:typed_data';

import 'package:archive/archive.dart';

/// A parsed indirect object of a generated PDF.
class PdfTestObject {
  PdfTestObject(this.id, this.dictionary, this.stream);

  final int id;

  /// Everything before `stream`, or the whole body for non-stream objects.
  final String dictionary;

  /// Raw stream bytes, or null for non-stream objects.
  final Uint8List? stream;

  /// Stream text (content streams are ASCII).
  String get streamText => latin1.decode(stream ?? Uint8List(0));

  /// Stream bytes with a FlateDecode filter undone.
  Uint8List get inflated => ZLibDecoder().decodeBytes(stream ?? Uint8List(0));
}

/// Minimal reader for the PDFs this library writes: uncompressed xref,
/// one revision, `N 0 obj ... endobj` objects with `/Length` on streams.
class PdfInspector {
  PdfInspector(this.bytes) : text = latin1.decode(bytes) {
    final pattern = RegExp(r'(\d+) 0 obj\n');
    for (final match in pattern.allMatches(text)) {
      final id = int.parse(match.group(1)!);
      final bodyStart = match.end;
      final streamAt = text.indexOf('\nstream\n', bodyStart);
      final endObjAt = text.indexOf('\nendobj', bodyStart);
      if (streamAt != -1 && streamAt < endObjAt) {
        final dictionary = text.substring(bodyStart, streamAt);
        final length = int.parse(
          RegExp(r'/Length (\d+)').firstMatch(dictionary)!.group(1)!,
        );
        final dataStart = streamAt + '\nstream\n'.length;
        objects[id] = PdfTestObject(
          id,
          dictionary,
          Uint8List.sublistView(bytes, dataStart, dataStart + length),
        );
      } else {
        objects[id] = PdfTestObject(
          id,
          text.substring(bodyStart, endObjAt),
          null,
        );
      }
    }
  }

  final Uint8List bytes;
  final String text;
  final Map<int, PdfTestObject> objects = {};

  /// Page objects in /Kids order.
  List<PdfTestObject> get pages {
    final kids =
        RegExp(r'/Kids \[([^\]]*)\]').firstMatch(objects[2]!.dictionary)!;
    return RegExp(r'(\d+) 0 R')
        .allMatches(kids.group(1)!)
        .map((m) => objects[int.parse(m.group(1)!)]!)
        .toList();
  }

  /// Decoded content stream of [page].
  String contentOf(PdfTestObject page) {
    final id = int.parse(
      RegExp(r'/Contents (\d+) 0 R').firstMatch(page.dictionary)!.group(1)!,
    );
    return objects[id]!.streamText;
  }

  /// Objects referenced from the page's /Annots array.
  List<PdfTestObject> annotationsOf(PdfTestObject page) {
    final annots = RegExp(r'/Annots \[([^\]]*)\]').firstMatch(page.dictionary);
    if (annots == null) return const [];
    return RegExp(r'(\d+) 0 R')
        .allMatches(annots.group(1)!)
        .map((m) => objects[int.parse(m.group(1)!)]!)
        .toList();
  }

  /// Objects whose dictionary declares `/Subtype /Image`.
  List<PdfTestObject> get images => objects.values
      .where((o) => o.dictionary.contains('/Subtype /Image'))
      .toList();

  /// Checks that every xref entry points at the start of its object, which
  /// is what breaks first when binary streams are mis-counted.
  bool get xrefIsConsistent {
    final xrefAt = int.parse(
      RegExp(r'startxref\n(\d+)').firstMatch(text)!.group(1)!,
    );
    final lines = text.substring(xrefAt).split('\n');
    final count = int.parse(lines[1].split(' ')[1]);
    for (var id = 1; id < count; id++) {
      final offset = int.parse(lines[2 + id].substring(0, 10));
      if (!text.startsWith('$id 0 obj\n', offset)) return false;
    }
    return true;
  }

  /// Text shown with `Tj` across [content], joined, with PDF escapes
  /// for parentheses and backslashes undone.
  static String shownText(String content) {
    return RegExp(r'\(((?:[^()\\]|\\.)*)\) Tj')
        .allMatches(content)
        .map((m) => m.group(1)!.replaceAllMapped(
              RegExp(r'\\([()\\])'),
              (e) => e.group(1)!,
            ))
        .join();
  }
}

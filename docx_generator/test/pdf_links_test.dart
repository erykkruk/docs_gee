import 'package:docs_gee/docs_gee.dart';
import 'package:test/test.dart';

import 'support/pdf_inspect.dart';

DocxDocument docWithRuns(List<DocxRun> runs) {
  final doc = DocxDocument();
  doc.addParagraph(DocxParagraph(runs: runs));
  return doc;
}

PdfInspector render(DocxDocument doc, {bool links = true}) =>
    PdfInspector(PdfGenerator(renderLinks: links).generate(doc));

List<double> rectOf(PdfTestObject annotation) {
  final m = RegExp(r'/Rect \[([^\]]+)\]').firstMatch(annotation.dictionary)!;
  return m.group(1)!.split(' ').map(double.parse).toList();
}

void main() {
  group('PDF links - default off', () {
    test('writes no annotations and keeps the run styling', () {
      // Arrange
      final doc = docWithRuns(const [
        DocxRun('site', hyperlink: 'https://example.com'),
      ]);

      // Act
      final pdf = render(doc, links: false);

      // Assert
      final page = pdf.pages.single;
      expect(page.dictionary, isNot(contains('/Annots')));
      expect(pdf.text, isNot(contains('/URI')));
      expect(pdf.contentOf(page), contains('0 0 0 rg\n/F1 12.0 Tf\n(site) Tj'));
    });
  });

  group('PDF links - external', () {
    test('adds a URI link annotation over the run', () {
      // Arrange
      final doc = docWithRuns(const [
        DocxRun('Visit '),
        DocxRun('our site', hyperlink: 'https://example.com/docs'),
        DocxRun(' today.'),
      ]);

      // Act
      final pdf = render(doc);

      // Assert
      final annotation = pdf.annotationsOf(pdf.pages.single).single;
      expect(annotation.dictionary, contains('/Subtype /Link'));
      expect(annotation.dictionary, contains('/Border [0 0 0]'));
      expect(
        annotation.dictionary,
        contains('/A << /S /URI /URI (https://example.com/docs) >>'),
      );
      final rect = rectOf(annotation);
      expect(rect[0], greaterThan(72), reason: 'starts after "Visit "');
      expect(rect[2], greaterThan(rect[0]));
      expect(rect[3], greaterThan(rect[1]));
      expect(rect[3], lessThan(792));
    });

    test('merges the words of one link into a single rectangle', () {
      // Arrange
      final doc = docWithRuns(const [
        DocxRun('three word link', hyperlink: 'https://example.com'),
      ]);

      // Act
      final pdf = render(doc);

      // Assert
      expect(pdf.annotationsOf(pdf.pages.single), hasLength(1));
    });

    test('gives a link that wraps one rectangle per line', () {
      // Arrange
      final long = List.filled(40, 'word').join(' ');
      final doc =
          docWithRuns([DocxRun(long, hyperlink: 'https://example.com')]);

      // Act
      final pdf = render(doc);

      // Assert
      final annotations = pdf.annotationsOf(pdf.pages.single);
      expect(annotations.length, greaterThan(1));
      final tops = annotations.map((a) => rectOf(a)[3]).toSet();
      expect(tops, hasLength(annotations.length), reason: 'distinct lines');
    });

    test('styles links blue and underlined like the DOCX output', () {
      // Arrange
      final doc = docWithRuns(const [
        DocxRun('link', hyperlink: 'https://example.com'),
      ]);

      // Act
      final content = render(doc).contentOf(render(doc).pages.single);

      // Assert
      expect(content, contains('0.0 0.0 1.0 rg\n/F1 12.0 Tf\n(link) Tj'));
      expect(content, contains('0.0 0.0 1.0 RG\n0.5 w'));
    });

    test('keeps a colour the run sets itself, without forced underline', () {
      // Arrange
      final doc = docWithRuns(const [
        DocxRun('link', hyperlink: 'https://example.com', color: 'FF0000'),
      ]);

      // Act
      final pdf = render(doc);
      final content = pdf.contentOf(pdf.pages.single);

      // Assert
      expect(content, contains('1.0 0.0 0.0 rg\n/F1 12.0 Tf\n(link) Tj'));
      expect(content, isNot(contains(' RG\n0.5 w')));
      expect(pdf.annotationsOf(pdf.pages.single), hasLength(1));
    });

    test('escapes delimiters and percent-encodes non-ASCII in the URI', () {
      // Arrange
      final doc = docWithRuns(const [
        DocxRun('x', hyperlink: 'https://example.com/a(b)\\c/zażółć'),
      ]);

      // Act
      final pdf = render(doc);

      // Assert
      expect(
        pdf.annotationsOf(pdf.pages.single).single.dictionary,
        contains(
            r'/URI (https://example.com/a\(b\)\\c/za%C5%BC%C3%B3%C5%82%C4%87)'),
      );
    });

    test('makes links inside table cells clickable', () {
      // Arrange
      final doc = DocxDocument();
      doc.addTable(DocxTable(rows: [
        DocxTableRow(cells: [
          DocxTableCell(paragraphs: [
            const DocxParagraph(runs: [
              DocxRun('cell link', hyperlink: 'https://example.com/cell'),
            ]),
          ]),
        ]),
      ]));

      // Act
      final pdf = render(doc);

      // Assert
      expect(
        pdf.annotationsOf(pdf.pages.single).single.dictionary,
        contains('(https://example.com/cell)'),
      );
    });
  });

  group('PDF links - internal bookmarks', () {
    test('jumps to the page holding the bookmarked paragraph', () {
      // Arrange
      final doc = DocxDocument();
      doc.addParagraph(const DocxParagraph(runs: [
        DocxRun('Go to chapter', bookmarkRef: 'ch1'),
      ]));
      doc.addParagraph(DocxParagraph.heading(
        'Chapter 1',
        level: 1,
        pageBreakBefore: true,
        bookmarkName: 'ch1',
      ));

      // Act
      final pdf = render(doc);

      // Assert
      final pages = pdf.pages;
      expect(pages, hasLength(2));
      final annotation = pdf.annotationsOf(pages.first).single;
      expect(
        annotation.dictionary,
        matches(
            RegExp('/Dest \\[${pages[1].id} 0 R /XYZ null [\\d.]+ null\\]')),
      );
      expect(annotation.dictionary, isNot(contains('/URI')));
    });

    test('skips a link to a bookmark that does not exist', () {
      // Arrange
      final doc = docWithRuns(const [
        DocxRun('Nowhere', bookmarkRef: 'missing'),
      ]);

      // Act
      final pdf = render(doc);

      // Assert
      expect(pdf.pages.single.dictionary, isNot(contains('/Annots')));
      expect(pdf.xrefIsConsistent, isTrue);
    });

    test('works across many pages and keeps the file consistent', () {
      // Arrange
      final doc = DocxDocument();
      for (var i = 1; i <= 5; i++) {
        doc.addParagraph(DocxParagraph(runs: [
          DocxRun('Next', bookmarkRef: 'p${i + 1}'),
          const DocxRun(' and '),
          const DocxRun('web', hyperlink: 'https://example.com'),
        ], bookmarkName: 'p$i', pageBreakBefore: i > 1));
      }

      // Act
      final pdf = render(doc);

      // Assert
      expect(pdf.pages, hasLength(5));
      expect(pdf.annotationsOf(pdf.pages.first), hasLength(2));
      expect(pdf.annotationsOf(pdf.pages.last), hasLength(1),
          reason: 'p6 does not exist');
      expect(pdf.xrefIsConsistent, isTrue);
    });
  });
}

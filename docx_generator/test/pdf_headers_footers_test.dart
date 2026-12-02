import 'package:docs_gee/docs_gee.dart';
import 'package:test/test.dart';

import 'support/pdf_inspect.dart';

/// Three pages, each with a body paragraph, plus the given header/footer.
DocxDocument threePageDocument({
  DocxHeaderFooter? header,
  DocxHeaderFooter? footer,
}) {
  final doc = DocxDocument(header: header, footer: footer);
  doc.addParagraph(DocxParagraph.text('Body one'));
  doc.addParagraph(DocxParagraph.text('Body two', pageBreakBefore: true));
  doc.addParagraph(DocxParagraph.text('Body three', pageBreakBefore: true));
  return doc;
}

/// Baseline y of the last `Tm` before the first word [text] is shown.
///
/// The wrapper emits one `Tj` per word, so [text] must be a single word.
double baselineOf(String content, String text) {
  final index = content.indexOf('($text) Tj');
  expect(index, isNot(-1), reason: '"$text" is not shown');
  final before = content.substring(0, index);
  final tm =
      RegExp(r'1 0 0 1 ([\d.\-]+) ([\d.\-]+) Tm').allMatches(before).last;
  return double.parse(tm.group(2)!);
}

void main() {
  group('PDF headers and footers - default off', () {
    test('ignores the header and footer, as before', () {
      // Arrange
      final doc = threePageDocument(
        header: DocxHeaderFooter.text('Quarterly report'),
        footer: DocxHeaderFooter.pageNumber(prefix: 'Page '),
      );

      // Act
      final pdf = PdfInspector(PdfGenerator().generate(doc));

      // Assert
      for (final page in pdf.pages) {
        final shown = PdfInspector.shownText(pdf.contentOf(page));
        expect(shown, isNot(contains('Quarterly')));
        expect(shown, isNot(contains('Page')));
      }
    });

    test('leaves page field runs empty in the body', () {
      // Arrange
      final doc = DocxDocument();
      doc.addParagraph(const DocxParagraph(runs: [
        DocxRun('Page '),
        DocxRun.pageNumber(),
      ]));

      // Act
      final pdf = PdfInspector(PdfGenerator().generate(doc));

      // Assert
      final shown = PdfInspector.shownText(pdf.contentOf(pdf.pages.single));
      expect(shown, 'Page');
    });
  });

  group('PDF headers and footers - renderHeadersAndFooters', () {
    final generator = PdfGenerator(renderHeadersAndFooters: true);

    test('draws the header on every page', () {
      // Arrange
      final doc = threePageDocument(
        header: DocxHeaderFooter.text('Quarterly report'),
      );

      // Act
      final pdf = PdfInspector(generator.generate(doc));

      // Assert
      expect(pdf.pages, hasLength(3));
      for (final page in pdf.pages) {
        expect(
          PdfInspector.shownText(pdf.contentOf(page)),
          startsWith('Body'),
        );
        expect(
          PdfInspector.shownText(pdf.contentOf(page)),
          endsWith('Quarterly report'),
        );
      }
    });

    test('resolves "Page X of Y" per page', () {
      // Arrange
      final doc = threePageDocument(
        footer: DocxHeaderFooter.pageNumber(prefix: 'Page ', showTotal: true),
      );

      // Act
      final pdf = PdfInspector(generator.generate(doc));

      // Assert
      final footers = [
        for (final page in pdf.pages)
          PdfInspector.shownText(pdf.contentOf(page)),
      ];
      expect(footers[0], endsWith('Page 1 of 3'));
      expect(footers[1], endsWith('Page 2 of 3'));
      expect(footers[2], endsWith('Page 3 of 3'));
    });

    test('places the header in the top margin and the footer in the bottom',
        () {
      // Arrange
      final doc = threePageDocument(
        header: DocxHeaderFooter.text('Top'),
        footer: DocxHeaderFooter.text('Bottom'),
      );

      // Act
      final pdf = PdfInspector(generator.generate(doc));

      // Assert: default page is 792pt tall with 72pt margins.
      final content = pdf.contentOf(pdf.pages.first);
      final headerY = baselineOf(content, 'Top');
      final footerY = baselineOf(content, 'Bottom');
      final bodyY = baselineOf(content, 'Body');
      expect(headerY, greaterThan(792 - 72));
      expect(headerY, lessThan(792));
      expect(footerY, lessThan(72));
      expect(footerY, greaterThan(0));
      expect(bodyY, lessThanOrEqualTo(792 - 72));
    });

    test('keeps the header inside small margins', () {
      // Arrange
      final smallMargins = PdfGenerator(
        renderHeadersAndFooters: true,
        marginTop: 30,
        marginBottom: 30,
      );
      final doc = threePageDocument(
        header: DocxHeaderFooter.text('Top'),
        footer: DocxHeaderFooter.text('Bottom'),
      );

      // Act
      final pdf = PdfInspector(smallMargins.generate(doc));

      // Assert
      final content = pdf.contentOf(pdf.pages.first);
      expect(baselineOf(content, 'Top'), greaterThan(0));
      expect(baselineOf(content, 'Top'), lessThan(792));
      expect(baselineOf(content, 'Bottom'), greaterThan(0));
      expect(baselineOf(content, 'Bottom'), lessThan(30));
    });

    test('stacks a multi-paragraph footer upwards from the bottom', () {
      // Arrange
      final doc = threePageDocument(
        footer: const DocxHeaderFooter(paragraphs: [
          DocxParagraph(runs: [DocxRun('First line')]),
          DocxParagraph(runs: [DocxRun('Second line')]),
        ]),
      );

      // Act
      final pdf = PdfInspector(generator.generate(doc));

      // Assert
      final content = pdf.contentOf(pdf.pages.first);
      final first = baselineOf(content, 'First');
      final second = baselineOf(content, 'Second');
      expect(first, greaterThan(second));
      expect(second, greaterThan(0));
      expect(first, lessThan(72));
    });

    test('honours run formatting and alignment inside the header', () {
      // Arrange
      final doc = threePageDocument(
        header: const DocxHeaderFooter(paragraphs: [
          DocxParagraph(
            runs: [DocxRun('Confidential', bold: true, color: 'FF0000')],
            alignment: DocxAlignment.right,
          ),
        ]),
      );

      // Act
      final pdf = PdfInspector(generator.generate(doc));

      // Assert
      final content = pdf.contentOf(pdf.pages.first);
      final at = content.indexOf('(Confidential) Tj');
      final before = content.substring(0, at);
      expect(before, endsWith('1.0 0.0 0.0 rg\n/F2 12.0 Tf\n'));
      final x = double.parse(RegExp(r'1 0 0 1 ([\d.]+) [\d.]+ Tm')
          .allMatches(before)
          .last
          .group(1)!);
      expect(x, greaterThan(612 / 2), reason: 'right aligned');
    });

    test('resolves page fields in body text as well', () {
      // Arrange
      final doc = DocxDocument();
      doc.addParagraph(const DocxParagraph(runs: [
        DocxRun('This is page '),
        DocxRun.pageNumber(),
        DocxRun(' of '),
        DocxRun.pageCount(),
      ]));

      // Act
      final pdf = PdfInspector(generator.generate(doc));

      // Assert
      expect(
        PdfInspector.shownText(pdf.contentOf(pdf.pages.single)),
        'This is page 1 of 1',
      );
    });

    test('an empty header draws nothing extra', () {
      // Arrange
      final withEmpty = threePageDocument(
        header: const DocxHeaderFooter(paragraphs: []),
      );
      final without = threePageDocument();

      // Act
      final a = PdfInspector(generator.generate(withEmpty));
      final b = PdfInspector(generator.generate(without));

      // Assert
      expect(a.contentOf(a.pages.first), b.contentOf(b.pages.first));
    });

    test('produces a structurally valid file', () {
      // Arrange
      final doc = threePageDocument(
        header: DocxHeaderFooter.text('Header'),
        footer: DocxHeaderFooter.pageNumber(showTotal: true),
      );

      // Act
      final pdf = PdfInspector(generator.generate(doc));

      // Assert
      expect(pdf.xrefIsConsistent, isTrue);
    });
  });
}

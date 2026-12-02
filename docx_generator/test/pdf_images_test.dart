import 'dart:typed_data';

import 'package:archive/archive.dart';
import 'package:docs_gee/docs_gee.dart';
import 'package:test/test.dart';

import 'support/image_fixtures.dart';
import 'support/pdf_inspect.dart';

/// 2x2 RGBA: red opaque, green half, blue clear, white opaque.
final _rgbaRows = [
  [255, 0, 0, 255, 0, 255, 0, 128],
  [0, 0, 255, 0, 255, 255, 255, 255],
];

DocxDocument docWith(List<DocxImage> images, {String? textBefore}) {
  final doc = DocxDocument();
  if (textBefore != null) doc.addParagraph(DocxParagraph.text(textBefore));
  for (final image in images) {
    doc.addImage(image);
  }
  return doc;
}

PdfInspector render(DocxDocument doc, {PdfGenerator? generator}) =>
    PdfInspector((generator ?? PdfGenerator(renderImages: true)).generate(doc));

/// The `w 0 0 h x y cm` operands preceding the first `Do` on a page.
({double w, double h, double x, double y}) placement(String content) {
  final m = RegExp(r'([\d.]+) 0 0 ([\d.]+) ([\d.\-]+) ([\d.\-]+) cm\n/Im\d+ Do')
      .firstMatch(content)!;
  return (
    w: double.parse(m.group(1)!),
    h: double.parse(m.group(2)!),
    x: double.parse(m.group(3)!),
    y: double.parse(m.group(4)!),
  );
}

void main() {
  group('PDF images - default off', () {
    test('skips images exactly as before', () {
      // Arrange
      final doc = docWith([
        DocxImage(bytes: jpegHeader(width: 40, height: 20)),
      ]);

      // Act
      final pdf = render(doc, generator: PdfGenerator());

      // Assert
      expect(pdf.images, isEmpty);
      expect(pdf.contentOf(pdf.pages.single), isNot(contains(' Do')));
      expect(pdf.pages.single.dictionary, isNot(contains('/XObject')));
    });
  });

  group('PDF images - JPEG', () {
    test('embeds the bytes untouched with DCTDecode', () {
      // Arrange
      final jpeg = jpegHeader(width: 40, height: 20);
      final doc = docWith([DocxImage(bytes: jpeg)]);

      // Act
      final pdf = render(doc);

      // Assert
      final image = pdf.images.single;
      expect(image.dictionary, contains('/Filter /DCTDecode'));
      expect(image.dictionary, contains('/ColorSpace /DeviceRGB'));
      expect(image.dictionary, contains('/Width 40'));
      expect(image.dictionary, contains('/Height 20'));
      expect(image.stream, jpeg);
    });

    test('references the image from the page resources and content', () {
      // Arrange
      final doc =
          docWith([DocxImage(bytes: jpegHeader(width: 40, height: 20))]);

      // Act
      final pdf = render(doc);

      // Assert
      final page = pdf.pages.single;
      final id = pdf.images.single.id;
      expect(page.dictionary, contains('/XObject <<\n    /Im1 $id 0 R'));
      expect(pdf.contentOf(page), contains('/Im1 Do'));
    });

    test('draws at 96 DPI: 40x20 px is 30x15 pt', () {
      // Arrange
      final doc =
          docWith([DocxImage(bytes: jpegHeader(width: 40, height: 20))]);

      // Act
      final pdf = render(doc);

      // Assert
      final box = placement(pdf.contentOf(pdf.pages.single));
      expect(box.w, 30);
      expect(box.h, 15);
      expect(box.x, 72);
      expect(box.y, 792 - 72 - 15);
    });

    test('maps grayscale and CMYK component counts', () {
      // Arrange
      final doc = docWith([
        DocxImage(bytes: jpegHeader(width: 8, height: 8, components: 1)),
        DocxImage(
          bytes: jpegHeader(width: 8, height: 8, components: 4, adobe: true),
        ),
      ]);

      // Act
      final pdf = render(doc);

      // Assert
      final images = pdf.images..sort((a, b) => a.id.compareTo(b.id));
      expect(images[0].dictionary, contains('/ColorSpace /DeviceGray'));
      expect(images[1].dictionary, contains('/ColorSpace /DeviceCMYK'));
      expect(images[1].dictionary, contains('/Decode [1 0 1 0 1 0 1 0]'));
    });

    test('skips a 12-bit JPEG instead of failing', () {
      // Arrange
      final doc = docWith(
        [DocxImage(bytes: jpegHeader(width: 8, height: 8, precision: 12))],
        textBefore: 'Still here',
      );

      // Act
      final pdf = render(doc);

      // Assert
      expect(pdf.images, isEmpty);
      expect(PdfInspector.shownText(pdf.contentOf(pdf.pages.single)),
          'Still here');
    });
  });

  group('PDF images - PNG', () {
    test('passes 8-bit RGB through with the PNG predictor', () {
      // Arrange
      final png = encodePng(
        width: 2,
        height: 1,
        colorType: PngColorType.rgb,
        rows: [
          [10, 20, 30, 40, 50, 60],
        ],
        filter: 1,
      );
      final doc = docWith([DocxImage(bytes: png)]);

      // Act
      final pdf = render(doc);

      // Assert
      final image = pdf.images.single;
      expect(image.dictionary, contains('/Filter /FlateDecode'));
      expect(image.dictionary, contains('/ColorSpace /DeviceRGB'));
      expect(
        image.dictionary,
        contains('/DecodeParms << /Predictor 15 /Colors 3 '
            '/BitsPerComponent 8 /Columns 2 >>'),
      );
      // Still PNG-filtered: filter byte 1 (Sub) then deltas.
      expect(image.inflated, [1, 10, 20, 30, 30, 30, 30]);
    });

    test('splits RGBA into colour and an SMask, for every filter type', () {
      for (final filter in [0, 1, 2, 3, 4]) {
        // Arrange
        final png = encodePng(
          width: 2,
          height: 2,
          colorType: PngColorType.rgba,
          rows: _rgbaRows,
          filter: filter,
        );
        final doc = docWith([DocxImage(bytes: png)]);

        // Act
        final pdf = render(doc);

        // Assert
        final color = pdf.images.firstWhere(
          (o) => o.dictionary.contains('/SMask'),
        );
        final maskId = int.parse(
          RegExp(r'/SMask (\d+) 0 R').firstMatch(color.dictionary)!.group(1)!,
        );
        final mask = pdf.objects[maskId]!;
        expect(color.dictionary, isNot(contains('/DecodeParms')));
        expect(
          color.inflated,
          [255, 0, 0, 0, 255, 0, 0, 0, 255, 255, 255, 255],
          reason: 'filter $filter',
        );
        expect(mask.dictionary, contains('/ColorSpace /DeviceGray'));
        expect(mask.inflated, [255, 128, 0, 255], reason: 'filter $filter');
      }
    });

    test('reduces 16-bit gray+alpha to 8-bit using the high bytes', () {
      // Arrange
      final png = encodePng(
        width: 1,
        height: 1,
        colorType: PngColorType.grayAlpha,
        bitDepth: 16,
        rows: [
          [0xAB, 0xCD, 0x12, 0x34],
        ],
      );
      final doc = docWith([DocxImage(bytes: png)]);

      // Act
      final pdf = render(doc);

      // Assert
      final color =
          pdf.images.firstWhere((o) => o.dictionary.contains('/SMask'));
      expect(color.dictionary, contains('/ColorSpace /DeviceGray'));
      expect(color.dictionary, contains('/BitsPerComponent 8'));
      expect(color.inflated, [0xAB]);
    });

    test('embeds palette images as an Indexed colour space', () {
      // Arrange
      final png = encodePng(
        width: 2,
        height: 1,
        colorType: PngColorType.palette,
        palette: [255, 0, 0, 0, 0, 255],
        rows: [
          [0, 1],
        ],
      );
      final doc = docWith([DocxImage(bytes: png)]);

      // Act
      final pdf = render(doc);

      // Assert
      expect(
        pdf.images.single.dictionary,
        contains('/ColorSpace [/Indexed /DeviceRGB 1 <ff00000000ff>]'),
      );
    });

    test('skips interlaced and corrupt PNGs without throwing', () {
      // Arrange
      final interlaced = encodePng(
        width: 1,
        height: 1,
        colorType: PngColorType.rgba,
        interlace: 1,
        rows: [
          [1, 2, 3, 4],
        ],
      );
      final corrupt = Uint8List.fromList(encodePng(
        width: 4,
        height: 4,
        colorType: PngColorType.rgba,
        rows: List.generate(4, (_) => List.filled(16, 7)),
      ));
      // Garble the zlib stream inside IDAT, keeping the chunk framing.
      final idat = String.fromCharCodes(corrupt).indexOf('IDAT') + 4;
      corrupt.fillRange(idat, idat + 6, 0xFF);
      final doc = docWith(
        [DocxImage(bytes: interlaced), DocxImage(bytes: corrupt)],
        textBefore: 'Text survives',
      );

      // Act
      final pdf = render(doc);

      // Assert
      expect(pdf.images, isEmpty);
      expect(pdf.contentOf(pdf.pages.single), isNot(contains(' Do')));
      expect(pdf.xrefIsConsistent, isTrue);
    });
  });

  group('PDF images - layout', () {
    test('scales a too-wide image down to the content width', () {
      // Arrange: 1000px = 750pt, content width is 612 - 144 = 468pt.
      final doc = docWith([
        DocxImage(bytes: jpegHeader(width: 1000, height: 500)),
      ]);

      // Act
      final pdf = render(doc);

      // Assert
      final box = placement(pdf.contentOf(pdf.pages.single));
      expect(box.w, 468);
      expect(box.h, closeTo(234, 0.001));
    });

    test('centres and right-aligns', () {
      // Arrange
      final doc = docWith([
        DocxImage(
          bytes: jpegHeader(width: 40, height: 20),
          alignment: DocxAlignment.center,
        ),
      ]);
      final right = docWith([
        DocxImage(
          bytes: jpegHeader(width: 40, height: 20),
          alignment: DocxAlignment.right,
        ),
      ]);

      // Act
      final centred =
          placement(render(doc).contentOf(render(doc).pages.single));
      final rightPdf = render(right);
      final rightBox = placement(rightPdf.contentOf(rightPdf.pages.single));

      // Assert
      expect(centred.x, 72 + (468 - 30) / 2);
      expect(rightBox.x, 72 + 468 - 30);
    });

    test('moves an image that does not fit to the next page', () {
      // Arrange: each image is 600pt tall; only one fits per 648pt page.
      final doc = docWith([
        DocxImage(bytes: jpegHeader(width: 400, height: 800)),
        DocxImage(bytes: jpegHeader(width: 400, height: 800)),
      ]);

      // Act
      final pdf = render(doc);

      // Assert
      expect(pdf.pages, hasLength(2));
      for (final page in pdf.pages) {
        expect(RegExp(r' Do\n').allMatches(pdf.contentOf(page)), hasLength(1));
      }
    });

    test('stores the same picture once when added twice', () {
      // Arrange
      final bytes = jpegHeader(width: 40, height: 20);
      final doc = docWith([DocxImage(bytes: bytes), DocxImage(bytes: bytes)]);

      // Act
      final pdf = render(doc);

      // Assert
      expect(pdf.images, hasLength(1));
      expect(
        RegExp(r'/Im1 Do').allMatches(pdf.contentOf(pdf.pages.single)),
        hasLength(2),
      );
    });

    test('keeps the xref table consistent around binary streams', () {
      // Arrange
      final png = encodePng(
        width: 2,
        height: 2,
        colorType: PngColorType.rgba,
        rows: _rgbaRows,
      );
      final doc = docWith(
        [
          DocxImage(bytes: png),
          DocxImage(bytes: jpegHeader(width: 9, height: 9))
        ],
        textBefore: 'Images below',
      );

      // Act
      final pdf = render(doc);

      // Assert
      expect(pdf.xrefIsConsistent, isTrue);
      // Sanity: the PNG data really is inflatable from where we wrote it.
      expect(
        () => ZLibDecoder().decodeBytes(pdf.images.first.stream!),
        returnsNormally,
      );
    });
  });
}

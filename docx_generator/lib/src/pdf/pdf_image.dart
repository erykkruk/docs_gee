import 'dart:typed_data';

import 'package:archive/archive.dart';

import '../models/docx_image.dart';

/// An image ready to be written as a PDF image XObject.
///
/// Internal to the PDF generator. Built by [PdfImage.fromDocxImage], which
/// returns null for any input it cannot embed faithfully, so the generator
/// can fall back to skipping the image exactly as it did before images were
/// supported.
class PdfImage {
  const PdfImage._({
    required this.pixelWidth,
    required this.pixelHeight,
    required this.colorSpace,
    required this.bitsPerComponent,
    required this.filter,
    required this.data,
    this.decodeParms,
    this.decode,
    this.softMask,
  });

  /// Width of the sample grid in pixels.
  final int pixelWidth;

  /// Height of the sample grid in pixels.
  final int pixelHeight;

  /// PDF colour space operand, e.g. `/DeviceRGB` or an `[/Indexed ...]` array.
  final String colorSpace;

  /// Bits per colour component.
  final int bitsPerComponent;

  /// Stream filter name, `/DCTDecode` or `/FlateDecode`.
  final String filter;

  /// Optional `/DecodeParms` dictionary for the stream filter.
  final String? decodeParms;

  /// Optional `/Decode` array (used to un-invert Adobe CMYK JPEGs).
  final String? decode;

  /// Encoded stream bytes.
  final Uint8List data;

  /// Flate-compressed 8-bit alpha channel, written as an `/SMask`.
  final Uint8List? softMask;

  /// Converts a [DocxImage] into embeddable XObject data, or returns null
  /// when the encoding is not supported (for example interlaced PNG or a
  /// 12-bit JPEG) or the data is corrupt.
  static PdfImage? fromDocxImage(DocxImage image) {
    try {
      return switch (image.format) {
        DocxImageFormat.jpeg => _fromJpeg(image.bytes),
        DocxImageFormat.png => _fromPng(image.bytes),
      };
    } on Object {
      // Any parsing or inflate failure means "cannot embed": the caller
      // skips the image instead of breaking the whole document.
      return null;
    }
  }

  static const int _jpegMarkerPrefix = 0xFF;
  static const int _jpegAdobeMarker = 0xEE;
  static const int _jpegBaselinePrecision = 8;

  static PdfImage? _fromJpeg(Uint8List bytes) {
    var offset = 2;
    var hasAdobeMarker = false;
    while (offset + 3 < bytes.length) {
      if (bytes[offset] != _jpegMarkerPrefix) {
        offset++;
        continue;
      }
      final marker = bytes[offset + 1];
      if (marker == _jpegMarkerPrefix ||
          marker == 0x01 ||
          (marker >= 0xD0 && marker <= 0xD9)) {
        offset += 2;
        continue;
      }
      final segmentLength = (bytes[offset + 2] << 8) | bytes[offset + 3];
      if (segmentLength < 2) return null;
      if (marker == _jpegAdobeMarker &&
          offset + 9 < bytes.length &&
          String.fromCharCodes(bytes.sublist(offset + 4, offset + 9)) ==
              'Adobe') {
        hasAdobeMarker = true;
      }
      final isFrameHeader = marker >= 0xC0 &&
          marker <= 0xCF &&
          marker != 0xC4 &&
          marker != 0xC8 &&
          marker != 0xCC;
      if (isFrameHeader) {
        if (offset + 9 >= bytes.length) return null;
        final precision = bytes[offset + 4];
        final height = (bytes[offset + 5] << 8) | bytes[offset + 6];
        final width = (bytes[offset + 7] << 8) | bytes[offset + 8];
        final components = bytes[offset + 9];
        if (precision != _jpegBaselinePrecision || width == 0 || height == 0) {
          return null;
        }
        final colorSpace = switch (components) {
          1 => '/DeviceGray',
          3 => '/DeviceRGB',
          4 => '/DeviceCMYK',
          _ => null,
        };
        if (colorSpace == null) return null;
        // Adobe writes CMYK JPEGs inverted; without /Decode they print as
        // a photographic negative.
        if (components == 4 && !hasAdobeMarker) {
          hasAdobeMarker = _hasAdobeMarkerAfter(bytes, offset);
        }
        return PdfImage._(
          pixelWidth: width,
          pixelHeight: height,
          colorSpace: colorSpace,
          bitsPerComponent: _jpegBaselinePrecision,
          filter: '/DCTDecode',
          data: bytes,
          decode:
              components == 4 && hasAdobeMarker ? '[1 0 1 0 1 0 1 0]' : null,
        );
      }
      offset += 2 + segmentLength;
    }
    return null;
  }

  /// The APP14 marker usually precedes the frame header, but the spec does
  /// not require it, so scan the rest of the header segments too.
  static bool _hasAdobeMarkerAfter(Uint8List bytes, int start) {
    var offset = start;
    while (offset + 9 < bytes.length) {
      if (bytes[offset] != _jpegMarkerPrefix) {
        offset++;
        continue;
      }
      final marker = bytes[offset + 1];
      // Start Of Scan: entropy-coded data follows, no more APPn segments.
      if (marker == 0xDA) return false;
      if (marker == _jpegMarkerPrefix ||
          marker == 0x01 ||
          (marker >= 0xD0 && marker <= 0xD9)) {
        offset += 2;
        continue;
      }
      final segmentLength = (bytes[offset + 2] << 8) | bytes[offset + 3];
      if (segmentLength < 2) return false;
      if (marker == _jpegAdobeMarker &&
          String.fromCharCodes(bytes.sublist(offset + 4, offset + 9)) ==
              'Adobe') {
        return true;
      }
      offset += 2 + segmentLength;
    }
    return false;
  }

  static const int _pngSignatureLength = 8;
  static const int _pngColorGray = 0;
  static const int _pngColorRgb = 2;
  static const int _pngColorPalette = 3;
  static const int _pngColorGrayAlpha = 4;
  static const int _pngColorRgba = 6;
  static const int _pngPredictorOptimum = 15;

  static PdfImage? _fromPng(Uint8List bytes) {
    var offset = _pngSignatureLength;
    Uint8List? header;
    Uint8List? palette;
    final idat = BytesBuilder(copy: false);

    while (offset + 8 <= bytes.length) {
      final length = _readUint32(bytes, offset);
      final type = String.fromCharCodes(bytes.sublist(offset + 4, offset + 8));
      final dataStart = offset + 8;
      final dataEnd = dataStart + length;
      if (dataEnd > bytes.length) return null;
      final data = Uint8List.sublistView(bytes, dataStart, dataEnd);
      switch (type) {
        case 'IHDR':
          header = data;
        case 'PLTE':
          palette = data;
        case 'IDAT':
          idat.add(data);
        case 'IEND':
          offset = bytes.length;
          continue;
      }
      offset = dataEnd + 4; // skip CRC
    }

    if (header == null || header.length < 13 || idat.isEmpty) return null;
    final width = _readUint32(header, 0);
    final height = _readUint32(header, 4);
    final bitDepth = header[8];
    final colorType = header[9];
    final interlace = header[12];
    if (width == 0 || height == 0 || interlace != 0) return null;

    final channels = switch (colorType) {
      _pngColorGray => 1,
      _pngColorRgb => 3,
      _pngColorPalette => 1,
      _pngColorGrayAlpha => 2,
      _pngColorRgba => 4,
      _ => 0,
    };
    if (channels == 0) return null;
    if (!const [1, 2, 4, 8, 16].contains(bitDepth)) return null;

    final compressed = idat.takeBytes();
    final hasAlpha =
        colorType == _pngColorGrayAlpha || colorType == _pngColorRgba;

    if (colorType == _pngColorPalette) {
      if (palette == null || palette.isEmpty || bitDepth > 8) return null;
      final entries = palette.length ~/ 3;
      final hex = StringBuffer();
      for (var i = 0; i < entries * 3; i++) {
        hex.write(palette[i].toRadixString(16).padLeft(2, '0'));
      }
      return _passThrough(
        compressed,
        width: width,
        height: height,
        bitDepth: bitDepth,
        colors: 1,
        colorSpace: '[/Indexed /DeviceRGB ${entries - 1} <$hex>]',
      );
    }

    final colorSpace =
        (colorType == _pngColorGray || colorType == _pngColorGrayAlpha)
            ? '/DeviceGray'
            : '/DeviceRGB';

    // PDF's Flate predictor 15 is the PNG filter set, so unfiltered colour
    // data embeds byte for byte. Alpha channels and 16-bit samples have no
    // direct PDF 1.4 equivalent and go through a decode.
    if (!hasAlpha && bitDepth <= 8) {
      return _passThrough(
        compressed,
        width: width,
        height: height,
        bitDepth: bitDepth,
        colors: channels,
        colorSpace: colorSpace,
      );
    }

    return _decodeTo8Bit(
      compressed,
      width: width,
      height: height,
      bitDepth: bitDepth,
      channels: channels,
      hasAlpha: hasAlpha,
      colorSpace: colorSpace,
    );
  }

  static PdfImage _passThrough(
    Uint8List compressed, {
    required int width,
    required int height,
    required int bitDepth,
    required int colors,
    required String colorSpace,
  }) {
    return PdfImage._(
      pixelWidth: width,
      pixelHeight: height,
      colorSpace: colorSpace,
      bitsPerComponent: bitDepth,
      filter: '/FlateDecode',
      decodeParms: '<< /Predictor $_pngPredictorOptimum /Colors $colors '
          '/BitsPerComponent $bitDepth /Columns $width >>',
      data: compressed,
    );
  }

  static PdfImage? _decodeTo8Bit(
    Uint8List compressed, {
    required int width,
    required int height,
    required int bitDepth,
    required int channels,
    required bool hasAlpha,
    required String colorSpace,
  }) {
    // Only 8 and 16 bit reach here: alpha types and 16-bit gray/RGB.
    if (bitDepth != 8 && bitDepth != 16) return null;
    final bytesPerSample = bitDepth ~/ 8;
    final bytesPerPixel = channels * bytesPerSample;
    final stride = width * bytesPerPixel;

    final raw = ZLibDecoder().decodeBytes(compressed);
    if (raw.length < height * (stride + 1)) return null;
    final pixels =
        _unfilter(raw, height: height, stride: stride, bpp: bytesPerPixel);
    if (pixels == null) return null;

    final colorChannels = hasAlpha ? channels - 1 : channels;
    final color = Uint8List(width * height * colorChannels);
    final alpha = hasAlpha ? Uint8List(width * height) : null;
    var colorIndex = 0;
    var alphaIndex = 0;
    for (var p = 0; p < width * height; p++) {
      final base = p * bytesPerPixel;
      for (var c = 0; c < colorChannels; c++) {
        // High byte of a 16-bit sample is its 8-bit approximation.
        color[colorIndex++] = pixels[base + c * bytesPerSample];
      }
      if (alpha != null) {
        alpha[alphaIndex++] = pixels[base + colorChannels * bytesPerSample];
      }
    }

    return PdfImage._(
      pixelWidth: width,
      pixelHeight: height,
      colorSpace: colorSpace,
      bitsPerComponent: 8,
      filter: '/FlateDecode',
      data: Uint8List.fromList(ZLibEncoder().encode(color)),
      softMask: alpha == null
          ? null
          : Uint8List.fromList(ZLibEncoder().encode(alpha)),
    );
  }

  /// Reverses the per-scanline PNG filters (None, Sub, Up, Average, Paeth).
  static Uint8List? _unfilter(
    List<int> raw, {
    required int height,
    required int stride,
    required int bpp,
  }) {
    final out = Uint8List(height * stride);
    var src = 0;
    for (var row = 0; row < height; row++) {
      final filterType = raw[src++];
      final rowStart = row * stride;
      final prevStart = rowStart - stride;
      for (var i = 0; i < stride; i++) {
        final x = raw[src++];
        final a = i >= bpp ? out[rowStart + i - bpp] : 0;
        final b = row > 0 ? out[prevStart + i] : 0;
        final c = (row > 0 && i >= bpp) ? out[prevStart + i - bpp] : 0;
        final int value;
        switch (filterType) {
          case 0:
            value = x;
          case 1:
            value = x + a;
          case 2:
            value = x + b;
          case 3:
            value = x + ((a + b) >> 1);
          case 4:
            value = x + _paeth(a, b, c);
          default:
            return null;
        }
        out[rowStart + i] = value & 0xFF;
      }
    }
    return out;
  }

  static int _paeth(int a, int b, int c) {
    final p = a + b - c;
    final pa = (p - a).abs();
    final pb = (p - b).abs();
    final pc = (p - c).abs();
    if (pa <= pb && pa <= pc) return a;
    if (pb <= pc) return b;
    return c;
  }

  static int _readUint32(Uint8List bytes, int offset) {
    return (bytes[offset] << 24) |
        (bytes[offset + 1] << 16) |
        (bytes[offset + 2] << 8) |
        bytes[offset + 3];
  }
}

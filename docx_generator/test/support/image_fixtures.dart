import 'dart:convert';
import 'dart:typed_data';

import 'package:archive/archive.dart';

/// PNG colour types used by the fixtures.
abstract final class PngColorType {
  static const int gray = 0;
  static const int rgb = 2;
  static const int palette = 3;
  static const int grayAlpha = 4;
  static const int rgba = 6;
}

/// Encodes a real, decodable PNG.
///
/// [rows] holds unfiltered scanline bytes (no filter byte). Each row is
/// written with [filter] (0 None, 1 Sub, 2 Up, 3 Average, 4 Paeth) so the
/// decoder's unfiltering is exercised.
Uint8List encodePng({
  required int width,
  required int height,
  required int colorType,
  required List<List<int>> rows,
  int bitDepth = 8,
  int filter = 0,
  int interlace = 0,
  List<int>? palette,
}) {
  final channels = switch (colorType) {
    PngColorType.gray => 1,
    PngColorType.rgb => 3,
    PngColorType.palette => 1,
    PngColorType.grayAlpha => 2,
    _ => 4,
  };
  final bpp = ((channels * bitDepth) / 8).ceil();
  final raw = BytesBuilder();
  for (var r = 0; r < rows.length; r++) {
    final row = rows[r];
    final previous = r > 0 ? rows[r - 1] : List<int>.filled(row.length, 0);
    raw.addByte(filter);
    for (var i = 0; i < row.length; i++) {
      final a = i >= bpp ? row[i - bpp] : 0;
      final b = previous[i];
      final c = i >= bpp ? previous[i - bpp] : 0;
      final predictor = switch (filter) {
        1 => a,
        2 => b,
        3 => (a + b) >> 1,
        4 => _paeth(a, b, c),
        _ => 0,
      };
      raw.addByte((row[i] - predictor) & 0xFF);
    }
  }

  final out = BytesBuilder();
  out.add([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]);
  _chunk(out, 'IHDR', [
    ..._u32(width),
    ..._u32(height),
    bitDepth,
    colorType,
    0,
    0,
    interlace,
  ]);
  if (palette != null) _chunk(out, 'PLTE', palette);
  _chunk(out, 'IDAT', ZLibEncoder().encode(raw.toBytes()));
  _chunk(out, 'IEND', const []);
  return out.toBytes();
}

/// A header-only JPEG: SOI, optional APP14 Adobe, SOF0 with [components].
Uint8List jpegHeader({
  required int width,
  required int height,
  int components = 3,
  int precision = 8,
  bool adobe = false,
}) {
  final bytes = BytesBuilder();
  bytes.add([0xFF, 0xD8]);
  if (adobe) {
    bytes.add([0xFF, 0xEE, 0x00, 0x0E]);
    bytes.add(ascii.encode('Adobe'));
    bytes.add([0x00, 0x64, 0x00, 0x00, 0x00, 0x00, 0x02]);
  }
  bytes.add([0xFF, 0xC0, 0x00, 0x11, precision]);
  bytes.add([(height >> 8) & 0xFF, height & 0xFF]);
  bytes.add([(width >> 8) & 0xFF, width & 0xFF]);
  bytes.add([components]);
  bytes.add(List<int>.filled(components * 3, 0));
  bytes.add([0xFF, 0xD9]);
  return bytes.toBytes();
}

void _chunk(BytesBuilder out, String type, List<int> data) {
  final typeBytes = ascii.encode(type);
  out.add(_u32(data.length));
  out.add(typeBytes);
  out.add(data);
  out.add(_u32(getCrc32([...typeBytes, ...data])));
}

List<int> _u32(int v) =>
    [(v >> 24) & 0xFF, (v >> 16) & 0xFF, (v >> 8) & 0xFF, v & 0xFF];

int _paeth(int a, int b, int c) {
  final p = a + b - c;
  final pa = (p - a).abs();
  final pb = (p - b).abs();
  final pc = (p - c).abs();
  if (pa <= pb && pa <= pc) return a;
  if (pb <= pc) return b;
  return c;
}

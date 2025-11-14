import 'dart:io';
import 'package:file_picker/file_picker.dart';
import 'package:http/http.dart' as http;

Future<List<int>?> getFileBytesIO(PlatformFile platformFile) async {
  if (platformFile.path != null) {
    final file = File(platformFile.path!);
    return await file.readAsBytes();
  }
  return null;
}

Future<http.MultipartFile> createMultipartFileIO(
    String field, PlatformFile platformFile) async {
  if (platformFile.path != null) {
    final file = File(platformFile.path!);
    return await http.MultipartFile.fromPath(
      field,
      platformFile.path!,
      filename: platformFile.name,
    );
  } else {
    throw Exception('File path is null for IO platform.');
  }
}

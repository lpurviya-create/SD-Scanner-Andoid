import 'dart:convert';
import 'package:http/http.dart' as http;
import 'package:shared_preferences/shared_preferences.dart';

/// Talks to the FastAPI server. URL + key are stored on the phone (Settings screen).
class Api {
  static String baseUrl = '';
  static String apiKey = '';
  static List<String> watchlist = [];

  static Future<void> load() async {
    final p = await SharedPreferences.getInstance();
    baseUrl = p.getString('baseUrl') ?? '';
    apiKey = p.getString('apiKey') ?? '';
    watchlist = p.getStringList('watchlist') ?? [];
  }

  static Future<void> saveSettings(String url, String key) async {
    final p = await SharedPreferences.getInstance();
    baseUrl = url.trim().replaceAll(RegExp(r'/+$'), '');
    apiKey = key.trim();
    await p.setString('baseUrl', baseUrl);
    await p.setString('apiKey', apiKey);
  }

  static Future<void> toggleWatch(String symbol) async {
    if (watchlist.contains(symbol)) {
      watchlist.remove(symbol);
    } else {
      watchlist.add(symbol);
    }
    final p = await SharedPreferences.getInstance();
    await p.setStringList('watchlist', watchlist);
  }

  static Map<String, String> get _headers => {'X-API-Key': apiKey};

  static Future<dynamic> get(String path, [Map<String, String>? q]) async {
    if (baseUrl.isEmpty) throw Exception('Server URL not set. Open Settings.');
    final uri = Uri.parse('$baseUrl$path').replace(queryParameters: q);
    final r = await http.get(uri, headers: _headers).timeout(const Duration(seconds: 60));
    if (r.statusCode == 401) throw Exception('Wrong API key (401). Check Settings.');
    if (r.statusCode != 200) throw Exception('Server error ${r.statusCode}: ${r.body}');
    return jsonDecode(utf8.decode(r.bodyBytes));
  }

  static Future<dynamic> post(String path) async {
    if (baseUrl.isEmpty) throw Exception('Server URL not set. Open Settings.');
    final r = await http
        .post(Uri.parse('$baseUrl$path'), headers: _headers)
        .timeout(const Duration(seconds: 60));
    if (r.statusCode == 401) throw Exception('Wrong API key (401). Check Settings.');
    if (r.statusCode != 200) throw Exception('Server error ${r.statusCode}: ${r.body}');
    return jsonDecode(utf8.decode(r.bodyBytes));
  }
}

String fmt(dynamic v, [int d = 2]) {
  if (v == null) return '-';
  if (v is num) return v.toStringAsFixed(d);
  return v.toString();
}

String shortSym(dynamic s) => s.toString().replaceAll('.NS', '');

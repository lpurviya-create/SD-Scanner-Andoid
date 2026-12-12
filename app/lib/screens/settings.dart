import 'package:flutter/material.dart';
import '../api.dart';

class SettingsScreen extends StatefulWidget {
  const SettingsScreen({super.key});
  @override
  State<SettingsScreen> createState() => _SettingsScreenState();
}

class _SettingsScreenState extends State<SettingsScreen> {
  final url = TextEditingController(text: Api.baseUrl);
  final key = TextEditingController(text: Api.apiKey);
  String msg = '';

  Future<void> test() async {
    await Api.saveSettings(url.text, key.text);
    try {
      final r = await Api.get('/health');
      setState(() => msg = 'Connected: ${r['time']}');
    } catch (e) {
      setState(() => msg = 'Failed: $e');
    }
  }

  @override
  Widget build(BuildContext context) {
    return Scaffold(
      appBar: AppBar(title: const Text('Scanner Settings')),
      body: ListView(padding: const EdgeInsets.all(16), children: [
        const Text('Server', style: TextStyle(fontWeight: FontWeight.bold)),
        const SizedBox(height: 8),
        TextField(
            controller: url,
            keyboardType: TextInputType.url,
            decoration: const InputDecoration(
                labelText: 'Server URL', hintText: 'https://your-server.com', border: OutlineInputBorder())),
        const SizedBox(height: 12),
        TextField(
            controller: key,
            obscureText: true,
            decoration: const InputDecoration(labelText: 'API key (SD_API_TOKEN)', border: OutlineInputBorder())),
        const SizedBox(height: 12),
        FilledButton(onPressed: test, child: const Text('Save & test connection')),
        const SizedBox(height: 10),
        Text(msg),
        const Divider(height: 40),
        const Text(
            'Detection parameters live on the server (class Config in scanner_body.py). '
            'Changing them needs a server redeploy; this keeps scan results reproducible.',
            style: TextStyle(color: Colors.grey)),
      ]),
    );
  }
}

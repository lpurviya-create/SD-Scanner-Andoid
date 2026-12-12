import 'dart:async';
import 'package:flutter/material.dart';
import '../api.dart';
import '../widgets/zone_card.dart';
import 'settings.dart';

class DashboardScreen extends StatefulWidget {
  const DashboardScreen({super.key});
  @override
  State<DashboardScreen> createState() => _DashboardScreenState();
}

class _DashboardScreenState extends State<DashboardScreen> {
  Map<String, dynamic>? d;
  String? error;
  Timer? timer;

  @override
  void initState() {
    super.initState();
    load();
    timer = Timer.periodic(const Duration(seconds: 6), (_) {
      if (d != null && d!['job']?['state'] == 'running') load(silent: true);
    });
  }

  @override
  void dispose() {
    timer?.cancel();
    super.dispose();
  }

  Future<void> load({bool silent = false}) async {
    try {
      final r = await Api.get('/dashboard');
      if (mounted) setState(() {
        d = Map<String, dynamic>.from(r);
        error = null;
      });
    } catch (e) {
      if (mounted && !silent) setState(() => error = e.toString());
    }
  }

  Future<void> runScan() async {
    try {
      await Api.post('/scan/run');
      await load();
    } catch (e) {
      if (mounted) ScaffoldMessenger.of(context).showSnackBar(SnackBar(content: Text(e.toString())));
    }
  }

  Future<void> cancelScan() async {
    try {
      await Api.post('/scan/cancel');
      await load();
    } catch (e) {
      if (mounted) ScaffoldMessenger.of(context).showSnackBar(SnackBar(content: Text(e.toString())));
    }
  }

  @override
  Widget build(BuildContext context) {
    final job = d?['job'] as Map<String, dynamic>?;
    final meta = d?['meta'] as Map<String, dynamic>?;
    final running = job?['state'] == 'running' || job?['state'] == 'cancelling';
    return Scaffold(
      appBar: AppBar(title: const Text('Dashboard'), actions: [
        IconButton(
            icon: const Icon(Icons.settings),
            onPressed: () async {
              await Navigator.push(context, MaterialPageRoute(builder: (_) => const SettingsScreen()));
              load();
            }),
      ]),
      body: RefreshIndicator(
        onRefresh: load,
        child: ListView(padding: const EdgeInsets.all(12), children: [
          if (error != null) Card(child: Padding(padding: const EdgeInsets.all(14), child: Text(error!))),
          if (d != null) ...[
            Card(
              child: Padding(
                padding: const EdgeInsets.all(14),
                child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
                  Text('Last successful scan: ${meta?['last_scan'] ?? 'never'}',
                      style: const TextStyle(fontWeight: FontWeight.bold)),
                  const SizedBox(height: 6),
                  Text('Demand ${meta?['demand'] ?? 0}  |  Supply ${meta?['supply'] ?? 0}  |  Stocks ${meta?['symbols'] ?? 0}'),
                  const SizedBox(height: 10),
                  if (running) ...[
                    const LinearProgressIndicator(),
                    const SizedBox(height: 6),
                    Text('${job?['state']}  |  ${job?['elapsed_sec']}s  |  ${job?['lines']} log lines',
                        style: const TextStyle(fontSize: 12)),
                    Text(job?['last_line']?.toString() ?? '',
                        maxLines: 2, overflow: TextOverflow.ellipsis, style: const TextStyle(fontSize: 11, color: Colors.grey)),
                  ] else if (job?['state'] == 'failed')
                    Text('Last scan failed: ${job?['error']}', style: const TextStyle(color: Colors.redAccent))
                  else if (job?['state'] == 'cancelled')
                    const Text('Last scan was cancelled (cached data is kept, run again to resume).'),
                  const SizedBox(height: 8),
                  Row(children: [
                    FilledButton.icon(
                        onPressed: running ? null : runScan,
                        icon: const Icon(Icons.play_arrow),
                        label: const Text('Run scan')),
                    const SizedBox(width: 10),
                    if (running)
                      OutlinedButton.icon(
                          onPressed: cancelScan, icon: const Icon(Icons.stop), label: const Text('Cancel')),
                  ]),
                ]),
              ),
            ),
            const SizedBox(height: 6),
            const Text('Zones by timeframe', style: TextStyle(fontWeight: FontWeight.bold)),
            const SizedBox(height: 4),
            Wrap(spacing: 8, runSpacing: 4, children: [
              for (final e in (d!['by_tf'] as Map<String, dynamic>).entries)
                Chip2('${e.key}: D${e.value['DEMAND']} / S${e.value['SUPPLY']}', Colors.tealAccent),
            ]),
            const SizedBox(height: 10),
            const Text('Status', style: TextStyle(fontWeight: FontWeight.bold)),
            const SizedBox(height: 4),
            Wrap(spacing: 8, runSpacing: 4, children: [
              for (final e in (d!['by_status'] as Map<String, dynamic>).entries)
                Chip2('${e.key}: ${e.value}', Colors.lightBlue),
            ]),
            const SizedBox(height: 14),
            const Text('Top demand zones by priority', style: TextStyle(fontWeight: FontWeight.bold)),
            for (final z in (d!['top_demand'] as List<dynamic>)) ZoneCard(Map<String, dynamic>.from(z)),
          ] else if (error == null)
            const Padding(padding: EdgeInsets.all(40), child: Center(child: CircularProgressIndicator())),
        ]),
      ),
    );
  }
}

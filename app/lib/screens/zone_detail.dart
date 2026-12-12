import 'package:flutter/material.dart';
import '../api.dart';

/// Full analysis + scoring breakdown of one zone (every column the scanner produced).
class ZoneDetailScreen extends StatefulWidget {
  final String zoneId;
  const ZoneDetailScreen({super.key, required this.zoneId});
  @override
  State<ZoneDetailScreen> createState() => _ZoneDetailScreenState();
}

class _ZoneDetailScreenState extends State<ZoneDetailScreen> {
  Map<String, dynamic>? z;
  String? error;

  @override
  void initState() {
    super.initState();
    Api.get('/zones/detail', {'id': widget.zoneId}).then((r) {
      if (mounted) setState(() => z = Map<String, dynamic>.from(r));
    }).catchError((e) {
      if (mounted) setState(() => error = e.toString());
    });
  }

  Widget _group(String title, List<MapEntry<String, dynamic>> rows) {
    if (rows.isEmpty) return const SizedBox.shrink();
    return Card(
      margin: const EdgeInsets.only(bottom: 10),
      child: Padding(
        padding: const EdgeInsets.all(12),
        child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
          Text(title, style: const TextStyle(fontWeight: FontWeight.bold, fontSize: 15)),
          const SizedBox(height: 6),
          for (final r in rows)
            Padding(
              padding: const EdgeInsets.symmetric(vertical: 2),
              child: Row(crossAxisAlignment: CrossAxisAlignment.start, children: [
                Expanded(flex: 5, child: Text(r.key, style: const TextStyle(color: Colors.grey, fontSize: 12))),
                Expanded(flex: 4, child: Text(r.value?.toString() ?? '-', textAlign: TextAlign.right)),
              ]),
            ),
        ]),
      ),
    );
  }

  @override
  Widget build(BuildContext context) {
    if (error != null) return Scaffold(appBar: AppBar(), body: Padding(padding: const EdgeInsets.all(20), child: Text(error!)));
    if (z == null) return Scaffold(appBar: AppBar(), body: const Center(child: CircularProgressIndicator()));
    final raw = Map<String, dynamic>.from(z!['raw'] ?? {});
    List<MapEntry<String, dynamic>> pick(bool Function(String) f) =>
        raw.entries.where((e) => f(e.key) && e.value != null).toList();
    final used = <String>{};
    List<MapEntry<String, dynamic>> take(bool Function(String) f) {
      final r = pick((k) => !used.contains(k) && f(k));
      for (final e in r) used.add(e.key);
      return r;
    }

    final summary = <MapEntry<String, dynamic>>[
      MapEntry('Side', z!['side']),
      MapEntry('Timeframe', z!['tf_name']),
      MapEntry('Pattern', z!['pattern']),
      MapEntry('CMP', z!['cmp']),
      MapEntry('Zone high (proximal for demand)', z!['high']),
      MapEntry('Zone low (distal for demand)', z!['low']),
      MapEntry('Distance %', z!['dist']),
      MapEntry('Status', z!['zh_status'] ?? z!['status']),
      MapEntry('Freshness', z!['fresh']),
      MapEntry('Touch count', z!['touch']),
      MapEntry('Zone position', z!['position']),
      MapEntry('Zone consumed %', z!['consumed']),
      MapEntry('EMA 20/50 bias', z!['bias']),
      MapEntry('EMA confluence', z!['ema_confluence']),
      MapEntry('Momentum', z!['momentum']),
      MapEntry('Grade (ERC)', z!['grade']),
    ].where((e) => e.value != null).toList();
    for (final k in ['Stock Name', 'Current Price', 'Zone Top', 'Zone Bottom', 'Distance %', 'Status']) {
      used.add(k);
    }
    return Scaffold(
      appBar: AppBar(title: Text('${shortSym(z!['symbol'])}  ${z!['tf_name']}  ${z!['side']}')),
      body: ListView(padding: const EdgeInsets.all(12), children: [
        _group('Summary', summary),
        _group('Priority score (/100)', take((k) => k.startsWith('Priority') || k == 'ATR Risk %')),
        _group('Book score (/10, Frank Miller)', take((k) => k.startsWith('Book'))),
        _group('Seiden odds enhancers (/10)', take((k) => k.startsWith('Seiden'))),
        _group('Trend', take((k) => k.contains('Trend') || k.contains('Location Score') || k.contains('Type1') || k == 'Trade Type')),
        _group('Leg-out / rally', take((k) => k.contains('Leg-Out') || k.contains('Rally') || k.contains('Displacement') || k.contains('Base Bars'))),
        _group('Other', take((k) => true)),
      ]),
    );
  }
}

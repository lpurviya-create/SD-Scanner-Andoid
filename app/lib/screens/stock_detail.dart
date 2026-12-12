import 'package:flutter/material.dart';
import '../api.dart';
import '../widgets/zone_card.dart';
import 'chart_page.dart';

/// Stock page: Overview (CMP + trend verdicts), Multi-Timeframe zones, Chart.
class StockDetailScreen extends StatefulWidget {
  final String symbol;
  const StockDetailScreen({super.key, required this.symbol});
  @override
  State<StockDetailScreen> createState() => _StockDetailScreenState();
}

class _StockDetailScreenState extends State<StockDetailScreen> {
  Map<String, dynamic>? d;
  String? error;

  @override
  void initState() {
    super.initState();
    load();
  }

  Future<void> load() async {
    try {
      final r = await Api.get('/stocks/detail', {'symbol': widget.symbol});
      setState(() => d = Map<String, dynamic>.from(r));
    } catch (e) {
      setState(() => error = e.toString());
    }
  }

  @override
  Widget build(BuildContext context) {
    final watched = Api.watchlist.contains(widget.symbol);
    return DefaultTabController(
      length: 3,
      child: Scaffold(
        appBar: AppBar(
          title: Text(shortSym(widget.symbol)),
          actions: [
            IconButton(
                icon: Icon(watched ? Icons.star : Icons.star_outline),
                onPressed: () async {
                  await Api.toggleWatch(widget.symbol);
                  setState(() {});
                }),
          ],
          bottom: const TabBar(tabs: [Tab(text: 'Overview'), Tab(text: 'Multi-TF'), Tab(text: 'Chart')]),
        ),
        body: error != null
            ? Padding(padding: const EdgeInsets.all(20), child: Text(error!))
            : d == null
                ? const Center(child: CircularProgressIndicator())
                : TabBarView(physics: const NeverScrollableScrollPhysics(), children: [_overview(), _mtf(), ChartPage(symbol: widget.symbol)]),
      ),
    );
  }

  Widget _overview() {
    final zones = (d!['zones'] as List<dynamic>);
    final trend = Map<String, dynamic>.from(d!['trend_by_tf'] ?? {});
    return ListView(padding: const EdgeInsets.all(14), children: [
      Text('CMP ${fmt(d!['cmp'])}', style: const TextStyle(fontSize: 26, fontWeight: FontWeight.bold)),
      const SizedBox(height: 4),
      Text('${zones.length} zone(s) found'),
      const SizedBox(height: 14),
      const Text('Final Trend Verdict (structural + swing) by timeframe',
          style: TextStyle(fontWeight: FontWeight.bold)),
      const SizedBox(height: 6),
      if (trend.isEmpty) const Text('-'),
      for (final e in trend.entries) ListTile(dense: true, title: Text(e.key), trailing: Text(e.value.toString())),
    ]);
  }

  Widget _mtf() {
    final zones = (d!['zones'] as List<dynamic>).map((e) => Map<String, dynamic>.from(e)).toList();
    const order = ['Y', 'H', 'Q', 'M', 'W', 'D'];
    return ListView(children: [
      for (final tf in order) ...[
        if (zones.any((z) => z['tf'] == tf))
          Padding(
              padding: const EdgeInsets.fromLTRB(14, 12, 14, 2),
              child: Text(zones.firstWhere((z) => z['tf'] == tf)['tf_name'].toString(),
                  style: const TextStyle(fontWeight: FontWeight.bold, fontSize: 15))),
        for (final z in zones.where((z) => z['tf'] == tf)) ZoneCard(z),
      ],
      if (zones.isEmpty) const Padding(padding: EdgeInsets.all(20), child: Text('No zones for this stock.')),
    ]);
  }
}

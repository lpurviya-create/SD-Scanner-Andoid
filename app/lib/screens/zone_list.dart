import 'package:flutter/material.dart';
import '../api.dart';
import '../widgets/zone_card.dart';

/// Demand / Supply scanner table with filters + sorting.
class ZoneListScreen extends StatefulWidget {
  final String side;
  final String title;
  final String? presetSymbol;
  const ZoneListScreen({super.key, required this.side, required this.title, this.presetSymbol});
  @override
  State<ZoneListScreen> createState() => _ZoneListScreenState();
}

class _ZoneListScreenState extends State<ZoneListScreen> {
  List<dynamic> items = [];
  int total = 0;
  bool loading = false;
  String? error;
  String? lastScan;

  final Set<String> tfs = {};
  String sort = 'priority';
  bool asc = false;
  bool freshOnly = false;
  String bias = '';
  String status = '';
  String grade = '';
  double minPriority = 0;
  double maxDist = 0; // 0 = off
  final qCtl = TextEditingController();

  static const tfList = ['D', 'W', 'M', 'Q', 'H', 'Y'];
  static const sortList = {
    'priority': 'Priority',
    'dist': 'Distance',
    'strength': 'Strength',
    'book': 'Book score',
    'seiden': 'Seiden score',
    'touch': 'Touch count',
    'symbol': 'Symbol',
    'tf': 'Timeframe',
  };

  @override
  void initState() {
    super.initState();
    load();
  }

  Future<void> load() async {
    setState(() {
      loading = true;
      error = null;
    });
    try {
      final q = <String, String>{
        'side': widget.side,
        'sort': sort,
        'order': asc ? 'asc' : 'desc',
        'limit': '500',
        if (tfs.isNotEmpty) 'tf': tfs.join(','),
        if (freshOnly) 'fresh_only': 'true',
        if (bias.isNotEmpty) 'bias': bias,
        if (status.isNotEmpty) 'status': status,
        if (grade.isNotEmpty) 'grade': grade,
        if (minPriority > 0) 'min_priority': minPriority.toStringAsFixed(0),
        if (maxDist > 0) 'max_distance': maxDist.toStringAsFixed(1),
        if (qCtl.text.trim().isNotEmpty) 'q': qCtl.text.trim(),
      };
      final r = await Api.get('/zones', q);
      setState(() {
        items = r['items'] as List<dynamic>;
        total = r['total'] as int;
        lastScan = r['meta']?['last_scan']?.toString();
      });
    } catch (e) {
      setState(() => error = e.toString());
    } finally {
      setState(() => loading = false);
    }
  }

  void openFilters() {
    showModalBottomSheet(
      context: context,
      isScrollControlled: true,
      builder: (ctx) => StatefulBuilder(builder: (ctx, setM) {
        return Padding(
          padding: EdgeInsets.fromLTRB(16, 16, 16, MediaQuery.of(ctx).viewInsets.bottom + 16),
          child: SingleChildScrollView(
            child: Column(mainAxisSize: MainAxisSize.min, crossAxisAlignment: CrossAxisAlignment.start, children: [
              const Text('Timeframe', style: TextStyle(fontWeight: FontWeight.bold)),
              Wrap(spacing: 6, children: [
                for (final t in tfList)
                  FilterChip(
                      label: Text(t),
                      selected: tfs.contains(t),
                      onSelected: (v) => setM(() => v ? tfs.add(t) : tfs.remove(t))),
              ]),
              const SizedBox(height: 8),
              const Text('EMA bias', style: TextStyle(fontWeight: FontWeight.bold)),
              Wrap(spacing: 6, children: [
                for (final b in ['', 'BULLISH', 'NEUTRAL', 'BEARISH'])
                  ChoiceChip(
                      label: Text(b.isEmpty ? 'Any' : b),
                      selected: bias == b,
                      onSelected: (_) => setM(() => bias = b)),
              ]),
              const SizedBox(height: 8),
              const Text('Status', style: TextStyle(fontWeight: FontWeight.bold)),
              Wrap(spacing: 6, children: [
                for (final s in ['', 'NEW ZONE', 'APPROACHING', 'IN ZONE', 'REACTION', 'BREACH'])
                  ChoiceChip(
                      label: Text(s.isEmpty ? 'Any' : s),
                      selected: status == s,
                      onSelected: (_) => setM(() => status = s)),
              ]),
              const SizedBox(height: 8),
              const Text('Grade contains', style: TextStyle(fontWeight: FontWeight.bold)),
              Wrap(spacing: 6, children: [
                for (final g in ['', 'A+', 'Gap-Up', 'Single', 'B'])
                  ChoiceChip(
                      label: Text(g.isEmpty ? 'Any' : g),
                      selected: grade == g,
                      onSelected: (_) => setM(() => grade = g)),
              ]),
              SwitchListTile(
                  contentPadding: EdgeInsets.zero,
                  title: const Text('Fresh zones only'),
                  value: freshOnly,
                  onChanged: (v) => setM(() => freshOnly = v)),
              Text('Min priority: ${minPriority.toStringAsFixed(0)}'),
              Slider(value: minPriority, min: 0, max: 100, divisions: 20, onChanged: (v) => setM(() => minPriority = v)),
              Text(maxDist == 0 ? 'Max distance: off' : 'Max distance: ${maxDist.toStringAsFixed(1)}%'),
              Slider(value: maxDist, min: 0, max: 30, divisions: 30, onChanged: (v) => setM(() => maxDist = v)),
              const SizedBox(height: 8),
              Row(children: [
                TextButton(
                    onPressed: () => setM(() {
                          tfs.clear();
                          bias = '';
                          status = '';
                          grade = '';
                          freshOnly = false;
                          minPriority = 0;
                          maxDist = 0;
                        }),
                    child: const Text('Reset')),
                const Spacer(),
                FilledButton(
                    onPressed: () {
                      Navigator.pop(ctx);
                      load();
                    },
                    child: const Text('Apply')),
              ]),
            ]),
          ),
        );
      }),
    );
  }

  @override
  Widget build(BuildContext context) {
    return Scaffold(
      appBar: AppBar(
        title: Text(widget.title),
        actions: [
          PopupMenuButton<String>(
            icon: const Icon(Icons.sort),
            onSelected: (v) {
              setState(() => sort = v);
              load();
            },
            itemBuilder: (_) =>
                [for (final e in sortList.entries) PopupMenuItem(value: e.key, child: Text(e.value))],
          ),
          IconButton(
              icon: Icon(asc ? Icons.arrow_upward : Icons.arrow_downward),
              onPressed: () {
                setState(() => asc = !asc);
                load();
              }),
          IconButton(icon: const Icon(Icons.filter_list), onPressed: openFilters),
        ],
        bottom: PreferredSize(
          preferredSize: const Size.fromHeight(52),
          child: Padding(
            padding: const EdgeInsets.fromLTRB(12, 0, 12, 8),
            child: TextField(
              controller: qCtl,
              textInputAction: TextInputAction.search,
              onSubmitted: (_) => load(),
              decoration: InputDecoration(
                  isDense: true,
                  hintText: 'Search symbol',
                  prefixIcon: const Icon(Icons.search),
                  border: OutlineInputBorder(borderRadius: BorderRadius.circular(24))),
            ),
          ),
        ),
      ),
      body: RefreshIndicator(
        onRefresh: load,
        child: loading && items.isEmpty
            ? const Center(child: CircularProgressIndicator())
            : error != null
                ? ListView(children: [Padding(padding: const EdgeInsets.all(24), child: Text(error!))])
                : items.isEmpty
                    ? ListView(children: const [
                        Padding(
                            padding: EdgeInsets.all(24),
                            child: Text('No zones. Run a scan from Dashboard, or loosen the filters.'))
                      ])
                    : ListView.builder(
                        itemCount: items.length + 1,
                        itemBuilder: (_, i) {
                          if (i == 0) {
                            return Padding(
                                padding: const EdgeInsets.fromLTRB(14, 6, 14, 2),
                                child: Text(
                                    '$total zones  |  sorted by ${sortList[sort]}  |  last scan: ${lastScan ?? "-"}',
                                    style: const TextStyle(fontSize: 12, color: Colors.grey)));
                          }
                          return ZoneCard(Map<String, dynamic>.from(items[i - 1]));
                        }),
      ),
    );
  }
}

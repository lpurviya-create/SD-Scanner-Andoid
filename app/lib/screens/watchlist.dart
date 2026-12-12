import 'package:flutter/material.dart';
import '../api.dart';
import 'stock_detail.dart';

class WatchlistScreen extends StatefulWidget {
  const WatchlistScreen({super.key});
  @override
  State<WatchlistScreen> createState() => _WatchlistScreenState();
}

class _WatchlistScreenState extends State<WatchlistScreen> {
  @override
  Widget build(BuildContext context) {
    final w = Api.watchlist;
    return Scaffold(
      appBar: AppBar(title: const Text('Watchlist'), actions: [
        IconButton(icon: const Icon(Icons.refresh), onPressed: () => setState(() {}))
      ]),
      body: w.isEmpty
          ? const Center(child: Text('Open a stock and tap the star to add it here.'))
          : ListView(children: [
              for (final s in w)
                Dismissible(
                  key: ValueKey(s),
                  background: Container(color: Colors.red),
                  onDismissed: (_) async {
                    await Api.toggleWatch(s);
                    setState(() {});
                  },
                  child: ListTile(
                    title: Text(shortSym(s)),
                    trailing: const Icon(Icons.chevron_right),
                    onTap: () async {
                      await Navigator.push(
                          context, MaterialPageRoute(builder: (_) => StockDetailScreen(symbol: s)));
                      setState(() {});
                    },
                  ),
                )
            ]),
    );
  }
}

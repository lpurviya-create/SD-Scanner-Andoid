import 'package:flutter/material.dart';
import '../api.dart';
import 'stock_detail.dart';

class SearchScreen extends StatefulWidget {
  const SearchScreen({super.key});
  @override
  State<SearchScreen> createState() => _SearchScreenState();
}

class _SearchScreenState extends State<SearchScreen> {
  final ctl = TextEditingController();
  List<dynamic> res = [];
  String? error;

  Future<void> go(String q) async {
    try {
      final r = await Api.get('/stocks/search', {'q': q.trim()});
      setState(() {
        res = r as List<dynamic>;
        error = null;
      });
    } catch (e) {
      setState(() => error = e.toString());
    }
  }

  @override
  Widget build(BuildContext context) {
    return Scaffold(
      appBar: AppBar(title: const Text('Stock Search')),
      body: Column(children: [
        Padding(
          padding: const EdgeInsets.all(12),
          child: TextField(
              controller: ctl,
              autofocus: false,
              onChanged: go,
              decoration: InputDecoration(
                  hintText: 'Type a symbol, e.g. TCS',
                  prefixIcon: const Icon(Icons.search),
                  border: OutlineInputBorder(borderRadius: BorderRadius.circular(24)))),
        ),
        if (error != null) Padding(padding: const EdgeInsets.all(12), child: Text(error!)),
        Expanded(
          child: ListView(children: [
            for (final s in res)
              ListTile(
                title: Text(shortSym(s['symbol'])),
                subtitle: Text('${s['zones']} zone(s)'),
                trailing: const Icon(Icons.chevron_right),
                onTap: () => Navigator.push(
                    context, MaterialPageRoute(builder: (_) => StockDetailScreen(symbol: s['symbol']))),
              )
          ]),
        ),
      ]),
    );
  }
}

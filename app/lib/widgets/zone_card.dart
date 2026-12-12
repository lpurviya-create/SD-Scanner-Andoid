import 'package:flutter/material.dart';
import '../api.dart';
import '../screens/stock_detail.dart';
import '../screens/zone_detail.dart';

Color sideColor(String side) => side == 'DEMAND' ? const Color(0xFF26A69A) : const Color(0xFFEF5350);

Color biasColor(String? b) {
  if (b == 'BULLISH') return const Color(0xFF26A69A);
  if (b == 'BEARISH') return const Color(0xFFEF5350);
  return Colors.grey;
}

class Chip2 extends StatelessWidget {
  final String text;
  final Color color;
  const Chip2(this.text, this.color, {super.key});
  @override
  Widget build(BuildContext context) => Container(
        margin: const EdgeInsets.only(right: 6),
        padding: const EdgeInsets.symmetric(horizontal: 7, vertical: 2),
        decoration: BoxDecoration(
          color: color.withOpacity(0.18),
          borderRadius: BorderRadius.circular(6),
          border: Border.all(color: color.withOpacity(0.6)),
        ),
        child: Text(text, style: TextStyle(fontSize: 11, color: color)),
      );
}

/// One scanner row, with every column asked for in the brief.
class ZoneCard extends StatelessWidget {
  final Map<String, dynamic> z;
  const ZoneCard(this.z, {super.key});

  @override
  Widget build(BuildContext context) {
    final c = sideColor(z['side']);
    return Card(
      margin: const EdgeInsets.symmetric(horizontal: 10, vertical: 4),
      child: InkWell(
        borderRadius: BorderRadius.circular(12),
        onTap: () => Navigator.push(
            context, MaterialPageRoute(builder: (_) => ZoneDetailScreen(zoneId: z['id']))),
        onLongPress: () => Navigator.push(context,
            MaterialPageRoute(builder: (_) => StockDetailScreen(symbol: z['symbol']))),
        child: Padding(
          padding: const EdgeInsets.all(12),
          child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
            Row(children: [
              Text(shortSym(z['symbol']),
                  style: const TextStyle(fontSize: 16, fontWeight: FontWeight.bold)),
              const SizedBox(width: 8),
              Chip2(z['tf_name'] ?? z['tf'], c),
              if (z['pattern'] != null) Chip2(z['pattern'].toString(), c),
              const Spacer(),
              Text('CMP ${fmt(z['cmp'])}', style: const TextStyle(fontSize: 13)),
            ]),
            const SizedBox(height: 8),
            Row(children: [
              Expanded(
                  child: Text('Zone ${fmt(z['low'])} - ${fmt(z['high'])}',
                      style: TextStyle(color: c, fontWeight: FontWeight.w600))),
              Text('Dist ${fmt(z['dist'], 1)}%'),
            ]),
            const SizedBox(height: 8),
            Wrap(runSpacing: 4, children: [
              Chip2(z['fresh']?.toString() ?? '-', Colors.blueGrey),
              Chip2('Touch ${z['touch'] ?? '-'}', Colors.blueGrey),
              Chip2('Priority ${fmt(z['priority'], 0)}', Colors.amber),
              Chip2('Grade ${z['grade'] ?? '-'}', Colors.purpleAccent),
              Chip2('EMA ${z['bias'] ?? '-'}', biasColor(z['bias'])),
              if (z['zh_status'] != null) Chip2(z['zh_status'].toString(), Colors.lightBlue),
            ]),
          ]),
        ),
      ),
    );
  }
}

import 'dart:convert';
import 'package:flutter/foundation.dart';
import 'package:flutter/gestures.dart';
import 'package:flutter/material.dart';
import 'package:webview_flutter/webview_flutter.dart';
import '../api.dart';
import 'chart_html.dart';
import 'zone_detail.dart';

class ChartPage extends StatefulWidget {
  final String symbol;
  const ChartPage({super.key, required this.symbol});
  @override
  State<ChartPage> createState() => _ChartPageState();
}

class _ChartPageState extends State<ChartPage> {
  late final WebViewController _wc;
  bool _pageReady = false;
  Map<String, dynamic>? _payload;
  String _tf = 'D';
  String? _error;

  @override
  void initState() {
    super.initState();
    _wc = WebViewController()
      ..setJavaScriptMode(JavaScriptMode.unrestricted)
      ..setBackgroundColor(const Color(0xFF0B0F14))
      ..addJavaScriptChannel('ZoneTap', onMessageReceived: (m) {
        if (!mounted) return;
        Navigator.push(context, MaterialPageRoute(builder: (_) => ZoneDetailScreen(zoneId: m.message)));
      })
      ..setNavigationDelegate(NavigationDelegate(onPageFinished: (_) {
        _pageReady = true;
        _push();
      }))
      ..loadHtmlString(chartHtml);
    _fetch();
  }

  Future<void> _fetch() async {
    try {
      final r = await Api.get('/stocks/chart', {'symbol': widget.symbol, 'tf': _tf});
      _payload = Map<String, dynamic>.from(r);
      if (mounted) setState(() => _error = null);
      _push();
    } catch (e) {
      if (mounted) setState(() => _error = e.toString());
    }
  }

  void _push() {
    if (_pageReady && _payload != null) {
      _wc.runJavaScript('setData(${jsonEncode(_payload)});');
    }
  }

  @override
  Widget build(BuildContext context) {
    return Column(children: [
      Padding(
        padding: const EdgeInsets.symmetric(vertical: 6),
        child: SegmentedButton<String>(
          segments: const [
            ButtonSegment(value: 'D', label: Text('D')),
            ButtonSegment(value: 'W', label: Text('W')),
            ButtonSegment(value: 'M', label: Text('M')),
            ButtonSegment(value: 'Q', label: Text('Q')),
          ],
          selected: {_tf},
          onSelectionChanged: (s) {
            setState(() => _tf = s.first);
            _fetch();
          },
        ),
      ),
      if (_error != null) Padding(padding: const EdgeInsets.all(12), child: Text(_error!)),
      Expanded(
        child: WebViewWidget(
          controller: _wc,
          gestureRecognizers: <Factory<OneSequenceGestureRecognizer>>{
            Factory<OneSequenceGestureRecognizer>(() => EagerGestureRecognizer()),
          },
        ),
      ),
    ]);
  }
}

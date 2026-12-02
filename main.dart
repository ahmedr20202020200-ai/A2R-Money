// A2R Money — الأرصدة والمصروفات والسلف والفواتير (تليفونين، شهر بشهر)
// ملف واحد. البيانات كلها على الموبايل + نسخ احتياطي تلقائي في فولدر «A2R Money».
import 'dart:async';
import 'dart:convert';
import 'dart:io';
import 'dart:math';
import 'package:flutter/material.dart';
import 'package:flutter/services.dart';
import 'package:shared_preferences/shared_preferences.dart';
import 'package:excel/excel.dart' as xls;
import 'package:path_provider/path_provider.dart';
import 'package:permission_handler/permission_handler.dart';
import 'package:share_plus/share_plus.dart';
import 'package:open_filex/open_filex.dart';
import 'package:archive/archive.dart';
// v7: تسجيل المصروف بالصوت
import 'package:speech_to_text/speech_to_text.dart' as stt;
import 'package:speech_to_text/speech_recognition_error.dart';
// v9: التنبيهات + صورة الإيصال + اختصارات أيقونة التطبيق
// v10: مع إخفاء الأرصدة — مبالغ الإضافة/السحب/التحويل/الأمانات/التحويش والجمعيات كمان مخفية،
//      وفتح مكان بالرقم السري بيفتح رصيده وعملياته هو بس (30 ثانية)
import 'package:flutter_local_notifications/flutter_local_notifications.dart';
import 'package:timezone/data/latest.dart' as tzdata;
import 'package:timezone/timezone.dart' as tz;
import 'package:image_picker/image_picker.dart';
import 'package:quick_actions/quick_actions.dart';

const String kAppName = 'A2R Money';
const String kAppVersion =
    String.fromEnvironment('APP_VERSION', defaultValue: '1.0.0');
const String kPrefsKey = 'a2r_money_data_v1';
const String kFolder = 'A2R Money';

void main() {
  WidgetsFlutterBinding.ensureInitialized();
  runApp(const A2RMoneyApp());
}

// ==================== الشكل (هوية A2R Money) ====================
// زيتي غامق + زمردي + دهبي — مختلف عن A2R Team

class C {
  static const bg = Color(0xFF041F1E);
  static const bg2 = Color(0xFF07302E);
  static const card = Color(0xFF0B3B38);
  static const card2 = Color(0xFF0F4A46);
  static const line = Color(0xFF1C5C57);
  static const emerald = Color(0xFF2DD4A3);
  static const gold = Color(0xFFF2C14E);
  static const goldDeep = Color(0xFFC9962B);
  static const text = Color(0xFFF3F7F5);
  static const muted = Color(0xFF9CC3BC);
  static const red = Color(0xFFFF6B6B);
  static const blue = Color(0xFF67C7F5);
  static const violet = Color(0xFFB79CFF);
  static const mine = Color(0xFFFFA45B); // v6: مصروف سجّله التليفون التاني
}

class A2RMoneyApp extends StatelessWidget {
  const A2RMoneyApp({super.key});

  @override
  Widget build(BuildContext context) {
    final base = ThemeData(useMaterial3: true, brightness: Brightness.dark);
    return MaterialApp(
      title: kAppName,
      debugShowCheckedModeBanner: false,
      theme: base.copyWith(
        scaffoldBackgroundColor: C.bg,
        colorScheme: const ColorScheme.dark(
          primary: C.gold,
          onPrimary: Color(0xFF231A00),
          secondary: C.emerald,
          onSecondary: Color(0xFF00241A),
          surface: C.card,
          onSurface: C.text,
          error: C.red,
        ),
        appBarTheme: AppBarTheme(
          backgroundColor: C.bg,
          foregroundColor: C.text,
          elevation: 0,
          centerTitle: false,
          titleTextStyle: base.textTheme.titleLarge?.copyWith(
              fontSize: 20, fontWeight: FontWeight.w800, color: C.text),
        ),
        cardTheme: CardThemeData(
          color: C.card,
          elevation: 0,
          margin: EdgeInsets.zero,
          shape: RoundedRectangleBorder(
              borderRadius: BorderRadius.circular(20),
              side: const BorderSide(color: C.line)),
        ),
        inputDecorationTheme: InputDecorationTheme(
          filled: true,
          fillColor: C.bg2,
          labelStyle: const TextStyle(color: C.muted),
          border: OutlineInputBorder(
              borderRadius: BorderRadius.circular(14),
              borderSide: const BorderSide(color: C.line)),
          enabledBorder: OutlineInputBorder(
              borderRadius: BorderRadius.circular(14),
              borderSide: const BorderSide(color: C.line)),
          focusedBorder: OutlineInputBorder(
              borderRadius: BorderRadius.circular(14),
              borderSide: const BorderSide(color: C.gold, width: 1.6)),
        ),
        navigationBarTheme: NavigationBarThemeData(
          backgroundColor: C.bg2,
          indicatorColor: C.gold.withValues(alpha: 0.22),
          labelTextStyle: WidgetStateProperty.all(
              const TextStyle(fontSize: 11.5, fontWeight: FontWeight.w600)),
        ),
        snackBarTheme: const SnackBarThemeData(
            backgroundColor: C.card2,
            contentTextStyle: TextStyle(color: C.text)),
        dialogTheme: DialogThemeData(
          backgroundColor: C.bg2,
          shape:
              RoundedRectangleBorder(borderRadius: BorderRadius.circular(22)),
        ),
        bottomSheetTheme: const BottomSheetThemeData(
          backgroundColor: C.bg2,
          shape: RoundedRectangleBorder(
              borderRadius: BorderRadius.vertical(top: Radius.circular(26))),
        ),
      ),
      builder: (context, child) =>
          Directionality(textDirection: TextDirection.rtl, child: child!),
      home: const RootScreen(),
    );
  }
}

// ==================== أدوات ====================

const List<String> arabicMonths = [
  'يناير', 'فبراير', 'مارس', 'أبريل', 'مايو', 'يونيو',
  'يوليو', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر'
];
const List<String> arabicWeekdays = [
  'الاتنين', 'التلات', 'الأربع', 'الخميس', 'الجمعة', 'السبت', 'الحد'
];

String two(int n) => n.toString().padLeft(2, '0');
String isoDate(DateTime d) => '${d.year}-${two(d.month)}-${two(d.day)}';
String monthKeyOf(DateTime d) => '${d.year}-${two(d.month)}';
DateTime parseIso(String s) => DateTime.tryParse(s) ?? DateTime.now();
String arDate(DateTime d) => '${d.day} ${arabicMonths[d.month - 1]} ${d.year}';
String arDateShort(String iso) {
  final d = parseIso(iso);
  return '${arabicWeekdays[d.weekday - 1]} ${d.day}/${d.month}';
}

/// عدد أيام الشهر (فبراير ٢٨/٢٩، و٣٠ أو ٣١).
int daysInMonth(int year, int month) => DateTime(year, month + 1, 0).day;
DateTime monthFirst(String mk) =>
    DateTime(int.parse(mk.substring(0, 4)), int.parse(mk.substring(5, 7)), 1);
DateTime monthLast(String mk) {
  final f = monthFirst(mk);
  return DateTime(f.year, f.month, daysInMonth(f.year, f.month));
}

String shiftMonth(String mk, int delta) {
  final f = monthFirst(mk);
  return monthKeyOf(DateTime(f.year, f.month + delta, 1));
}

String monthLabel(String mk) {
  final f = monthFirst(mk);
  return '${arabicMonths[f.month - 1]} ${f.year}';
}

bool inMonth(String iso, String mk) =>
    iso.length >= 7 && iso.substring(0, 7) == mk;

/// الفلوس متخزنة بالقروش (int) عشان الحساب ميبقاش فيه كسور غلط.
String money(int p, {bool sign = false}) {
  final neg = p < 0;
  final a = p.abs();
  final pounds = a ~/ 100;
  final pi = a % 100;
  final s = pounds.toString().replaceAllMapped(
      RegExp(r'(\d)(?=(\d{3})+$)'), (m) => '${m[1]},');
  final body = pi == 0 ? s : '$s.${two(pi)}';
  return '${neg ? '-' : (sign && p > 0 ? '+' : '')}$body';
}

String egp(int p, {bool sign = false}) => '${money(p, sign: sign)} جنيه';

/// يقبل أرقام عربي (٠١٢) وفارسي والفاصلة «٫» أو «,».
/// v18: سطور الملاحظات اللي فيها مبلغ — «٢٠ جبنه» أو «جبنه 20» → (جبنه، 2000)
List<(String, int)> noteLines(String raw) {
  final out = <(String, int)>[];
  // الرقم اللي في آخر السطر الأول («2 كيلو طماطم 30» = 30)، وبعدين اللي في أوله
  final rx = RegExp(r'^\s*(.*?)\s*[-:=]?\s*([0-9٠-٩۰-۹]+(?:[.,٫][0-9٠-٩۰-۹]+)?)\s*(?:(?:جنيه|جنية|ج)(?=\s|$))?\s*$|^\s*([0-9٠-٩۰-۹]+(?:[.,٫][0-9٠-٩۰-۹]+)?)\s*(?:(?:جنيه|جنية|ج)(?=\s|$))?\s*[-:=]?\s*(.*?)\s*$');
  for (final line in raw.split(RegExp(r'[\n\r]+'))) {
    if (line.trim().isEmpty) continue;
    final m = rx.firstMatch(line);
    if (m == null) continue;
    final numS = m.group(2) ?? m.group(3);
    final name = (m.group(2) != null ? m.group(1) : m.group(4) ?? '')!.trim();
    final v = numS == null ? null : parseMoney(numS);
    if (v == null || v <= 0) continue;
    out.add((name, v));
  }
  return out;
}

int? parseMoney(String raw) {
  var s = raw.trim();
  const ar = '٠١٢٣٤٥٦٧٨٩';
  const fa = '۰۱۲۳۴۵۶۷۸۹';
  final b = StringBuffer();
  for (final ch in s.split('')) {
    final i = ar.indexOf(ch);
    final j = fa.indexOf(ch);
    if (i >= 0) {
      b.write(i);
    } else if (j >= 0) {
      b.write(j);
    } else if (ch == '٫') {
      b.write('.');
    } else if (ch == ',' || ch == '،') {
      b.write(',');
    } else if (ch == ' ' || ch == '٬') {
      // فاصل آلاف
    } else {
      b.write(ch);
    }
  }
  s = b.toString();
  // «1,500» = ألف وخمسمية (فاصل آلاف)، لكن «12,5» = اتناشر ونص
  if (RegExp(r'^\d{1,3}(,\d{3})+(\.\d+)?$').hasMatch(s)) {
    s = s.replaceAll(',', '');
  } else {
    s = s.replaceAll(',', '.');
  }
  if (s.isEmpty) return null;
  final v = double.tryParse(s);
  if (v == null || v.isNaN || v.isInfinite || v < 0) return null;
  return (v * 100).round();
}

String normalizeAr(String s) => s
    .trim()
    .toLowerCase()
    .replaceAll(RegExp('[أإآ]'), 'ا')
    .replaceAll('ى', 'ي')
    .replaceAll('ة', 'ه')
    .replaceAll(RegExp(r'\s+'), ' ');

/// تنضيف الكلام اللي بيتكتب بإيد: يشيل المسافات الزيادة (والمسافات الخفية)
String cleanLabel(String s) => s
    .replaceAll(RegExp('[\u200e\u200f\u200b\u0640\u00a0]'), ' ')
    .trim()
    .replaceAll(RegExp(r'\s+'), ' ');

/// يضيف كلمة للقايمة لو مش موجودة (من غير تكرار: بيتجاهل الهمزات/التاء المربوطة/الياء/المسافات/الكابيتال).
/// بيرجّع الشكل اللي اتحفظ (لو موجود قبل كده بيرجّع القديم زي ما هو).
String addChoice(List<String> list, String raw) {
  final c = cleanLabel(raw);
  if (c.isEmpty) return '';
  final n = normalizeAr(c);
  for (final x in list) {
    if (normalizeAr(x) == n) return x;
  }
  list.add(c);
  return c;
}

bool sameLabel(String a, String b) => normalizeAr(cleanLabel(a)) == normalizeAr(cleanLabel(b));

/// اقتراحات أسماء الفواتير في أول مرة (مش بيانات شخصية)
const List<String> kDefaultBillNames = ['كهربا', 'ميه', 'غاز', 'نت البيت', 'باقة الموبايل', 'إيجار'];

final Random _rnd = Random.secure();
String newId([String prefix = '']) {
  final t = DateTime.now().microsecondsSinceEpoch.toRadixString(36);
  final r = List.generate(6, (_) => _rnd.nextInt(36).toRadixString(36)).join();
  return '$prefix$t$r';
}

// ==================== البيانات ====================

const String kGroupPersonal = 'شخصي';
const String kGroupWork = 'شغل';
const String kGroupHome = 'بيت';
const List<String> kGroups = [kGroupPersonal, kGroupWork, kGroupHome];

const Map<String, List<String>> kDefaultCategories = {
  kGroupPersonal: ['أكل وشرب', 'مواصلات', 'علاج ودوا', 'لبس', 'موبايل وكروت', 'خروج', 'تانية'],
  kGroupWork: ['مواصلات شغل', 'أكل في الشغل', 'أدوات وطباعة', 'تانية'],
  kGroupHome: ['طلبات البيت', 'خضار وفاكهة', 'لحمة وفراخ', 'مدارس ودروس', 'تصليحات', 'تانية'],
};

/// أنواع العمليات
const String tExpense = 'expense'; // مصروف (من مكان)
const String tAdd = 'add'; // إضافة رصيد (لمكان)
const String tWithdraw = 'withdraw'; // سحب (من مكان)
const String tTransfer = 'transfer'; // تحويل من مكان لمكان
const String tAdvance = 'advance'; // سلفة لشخص (من مكان)
const String tRepay = 'repay'; // رد سلفة (لمكان)
const String tBill = 'bill'; // دفع فاتورة (من مكان)
const String tToPhone = 'tophone'; // تحويل للتليفون التاني (من مكان) — مش صرف
const String tFromPhone = 'fromphone'; // استلام تحويل من التليفون الأساسي (لمكان) — مش دخل جديد
// v9: أنواع جديدة — كلها مش «صرف» (مش بتدخل في إجمالي الصرف ولا الرسوم ولا الميزانية)
const String tTrustIn = 'trustin'; // استلمت فلوس أمانة من شخص (لمكان) — مش دخل ليّا
const String tTrustPay = 'trustpay'; // دفعت فاتورة لشخص من أمانته (من مكان) — مش صرف ليّا
const String tTrustBack = 'trustback'; // رجّعت باقي الأمانة للشخص (من مكان)
const String tSave = 'save'; // حطيت في التحويش (من مكان)
const String tUnsave = 'unsave'; // سحبت من التحويش (لمكان)
const String tJamPay = 'jampay'; // دفعت قسط جمعية (من مكان)
const String tJamGet = 'jamget'; // قبضت الجمعية (لمكان)
/// البند اللي بتتسجل عليه أقساط الديون (مصروف عادي من مكان)
const String kInstCategory = 'أقساط';

/// مصدر «إضافة رصيد» اللي بيتحسب استلام من الأساسي (لو اتسجل بإيد)
const String kFromMainSource = 'من التليفون التاني';
const String kFromMainSourceOld = 'من التليفون الأساسي'; // v2 (لسه بيتعرف عليه)
bool isPhoneSource(String note) => sameLabel(note, kFromMainSource) || sameLabel(note, kFromMainSourceOld);

const Map<String, String> kTypeLabels = {
  tExpense: 'مصروف',
  tAdd: 'إضافة رصيد',
  tWithdraw: 'سحب',
  tTransfer: 'تحويل',
  tAdvance: 'سلفة',
  tRepay: 'رد سلفة',
  tBill: 'فاتورة',
  tToPhone: 'تحويل لتليفون تاني',
  tFromPhone: 'استلام من تليفون تاني',
  tTrustIn: 'استلام أمانة',
  tTrustPay: 'دفع من أمانة',
  tTrustBack: 'رجوع باقي أمانة',
  tSave: 'تحويش',
  tUnsave: 'سحب من التحويش',
  tJamPay: 'قسط جمعية',
  tJamGet: 'قبض جمعية',
};

/// العمليات اللي الفلوس فيها «خارجة» من المكان
bool isOut(String type) =>
    type == tExpense ||
    type == tWithdraw ||
    type == tAdvance ||
    type == tBill ||
    type == tTransfer ||
    type == tToPhone ||
    type == tTrustPay ||
    type == tTrustBack ||
    type == tSave ||
    type == tJamPay;

/// v10: العمليات اللي مبلغها بيكشف رصيد أو فلوس داخلة/طالعة من مكان (مش صرف) — بتتخبى مع الأرصدة.
/// الصرف (مصروف/فاتورة/سلفة/دفع من أمانة/قسط جمعية) بيفضل باين.
bool isBalanceTxn(String type) =>
    type == tAdd ||
    type == tWithdraw ||
    type == tTransfer ||
    type == tToPhone ||
    type == tFromPhone ||
    type == tTrustIn ||
    type == tTrustBack ||
    type == tSave ||
    type == tUnsave ||
    type == tJamGet ||
    type == tRepay;

/// v10: الأماكن اللي العملية تخصها (للتحويل: المكانين)
List<String> txnPlaces(Txn t) => [if (t.placeId.isNotEmpty) t.placeId, if (t.toPlaceId.isNotEmpty) t.toPlaceId];

/// v10: الرقم ده باين؟ — [shownKey] الرقم اللي اتفتح، [shownPlace] المكان اللي اتفتح (رصيده وكل عملياته)
bool maskIsShown({
  required bool enabled,
  required String shownKey,
  required String shownPlace,
  required String key,
  List<String> places = const [],
}) {
  if (!enabled) return true;
  if (key.isNotEmpty && key == shownKey) return true;
  return shownPlace.isNotEmpty && places.contains(shownPlace);
}

const String kPlaceCash = 'cash';
const String kPlaceBank = 'bank';
const String kPlaceWallet = 'wallet';
const String kPlaceOther = 'other';

// ==================== الرقم السري للأرصدة (v6) ====================
// SHA-256 مكتوب هنا عشان مانضيفش مكتبة جديدة للبيلد.
const List<int> _k256 = [
  0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
  0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
  0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
  0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
  0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
  0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
  0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
  0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2,
];

List<int> sha256Bytes(List<int> data) {
  int rotr(int x, int n) => ((x >> n) | (x << (32 - n))) & 0xffffffff;
  final h = [0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a, 0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19];
  final msg = List<int>.from(data)..add(0x80);
  while (msg.length % 64 != 56) {
    msg.add(0);
  }
  final bits = data.length * 8;
  for (var i = 7; i >= 0; i--) {
    msg.add((bits >> (8 * i)) & 0xff);
  }
  final w = List<int>.filled(64, 0);
  for (var off = 0; off < msg.length; off += 64) {
    for (var i = 0; i < 16; i++) {
      w[i] = (msg[off + 4 * i] << 24) | (msg[off + 4 * i + 1] << 16) | (msg[off + 4 * i + 2] << 8) | msg[off + 4 * i + 3];
    }
    for (var i = 16; i < 64; i++) {
      final s0 = rotr(w[i - 15], 7) ^ rotr(w[i - 15], 18) ^ (w[i - 15] >> 3);
      final s1 = rotr(w[i - 2], 17) ^ rotr(w[i - 2], 19) ^ (w[i - 2] >> 10);
      w[i] = (w[i - 16] + s0 + w[i - 7] + s1) & 0xffffffff;
    }
    var a = h[0], b = h[1], c = h[2], d = h[3], e = h[4], f = h[5], g = h[6], hh = h[7];
    for (var i = 0; i < 64; i++) {
      final s1 = rotr(e, 6) ^ rotr(e, 11) ^ rotr(e, 25);
      final ch = (e & f) ^ ((~e & 0xffffffff) & g);
      final t1 = (hh + s1 + ch + _k256[i] + w[i]) & 0xffffffff;
      final s0 = rotr(a, 2) ^ rotr(a, 13) ^ rotr(a, 22);
      final mj = (a & b) ^ (a & c) ^ (b & c);
      final t2 = (s0 + mj) & 0xffffffff;
      hh = g;
      g = f;
      f = e;
      e = (d + t1) & 0xffffffff;
      d = c;
      c = b;
      b = a;
      a = (t1 + t2) & 0xffffffff;
    }
    h[0] = (h[0] + a) & 0xffffffff;
    h[1] = (h[1] + b) & 0xffffffff;
    h[2] = (h[2] + c) & 0xffffffff;
    h[3] = (h[3] + d) & 0xffffffff;
    h[4] = (h[4] + e) & 0xffffffff;
    h[5] = (h[5] + f) & 0xffffffff;
    h[6] = (h[6] + g) & 0xffffffff;
    h[7] = (h[7] + hh) & 0xffffffff;
  }
  final out = <int>[];
  for (final x in h) {
    out.addAll([(x >> 24) & 0xff, (x >> 16) & 0xff, (x >> 8) & 0xff, x & 0xff]);
  }
  return out;
}

String hexOf(List<int> b) => b.map((x) => x.toRadixString(16).padLeft(2, '0')).join();
String sha256Hex(String s) => hexOf(sha256Bytes(utf8.encode(s)));

const int kPinRounds = 2000;
const int kPinMaxTries = 5;
const int kPinLockSeconds = 30;
const int kRevealSeconds = 30;

/// الرقم السري بيتحفظ كـ hash بملح (مش الرقم نفسه)
String pinHashOf(String salt, String pin) {
  final sb = utf8.encode(salt);
  List<int> b = utf8.encode('a2r-money|$salt|$pin');
  for (var i = 0; i < kPinRounds; i++) {
    b = sha256Bytes([...b, ...sb]);
  }
  return hexOf(b);
}

String newSalt() {
  final r = Random.secure();
  return hexOf(List<int>.generate(16, (_) => r.nextInt(256)));
}

bool validPin(String pin) => RegExp(r'^\d{4,6}$').hasMatch(pin);

enum PinState { ok, wrong, locked }

class PinTry {
  final PinState state;
  final int triesLeft; // بعد الغلط
  final int waitSeconds; // لو مقفول
  const PinTry(this.state, {this.triesLeft = 0, this.waitSeconds = 0});
}

class Place {
  String id;
  String name;
  String kind; // cash | bank | wallet | other
  int opening; // رصيد البداية بالقروش
  bool archived;
  Place(
      {required this.id,
      required this.name,
      this.kind = kPlaceOther,
      this.opening = 0,
      this.archived = false});
  Map<String, dynamic> toJson() =>
      {'id': id, 'name': name, 'kind': kind, 'opening': opening, 'archived': archived};
  factory Place.fromJson(Map<String, dynamic> j) => Place(
        id: '${j['id']}',
        name: '${j['name'] ?? ''}',
        kind: '${j['kind'] ?? kPlaceOther}',
        opening: (j['opening'] as num?)?.toInt() ?? 0,
        archived: j['archived'] == true,
      );
}

class Person {
  String id;
  String name;
  bool family; // من أفراد الأسرة (بيظهر في تقرير الأسرة)
  bool child;
  Person({required this.id, required this.name, this.family = true, this.child = false});
  Map<String, dynamic> toJson() =>
      {'id': id, 'name': name, 'family': family, 'child': child};
  factory Person.fromJson(Map<String, dynamic> j) => Person(
        id: '${j['id']}',
        name: '${j['name'] ?? ''}',
        family: j['family'] != false,
        child: j['child'] == true,
      );
}

class Bill {
  String id;
  String name;
  String kind; // بيت | نت
  int dueDay; // يوم الاستحقاق في الشهر
  int usual; // المبلغ المعتاد (اختياري، 0 = مفيش)
  bool active;
  String ownerId; // v9: '' = فاتورتي • غير كده = فاتورة شخص (بتتدفع من أمانته)
  Bill(
      {required this.id,
      required this.name,
      this.kind = 'بيت',
      this.dueDay = 1,
      this.usual = 0,
      this.active = true,
      this.ownerId = ''});
  Map<String, dynamic> toJson() => {
        'id': id,
        'name': name,
        'kind': kind,
        'dueDay': dueDay,
        'usual': usual,
        'active': active,
        if (ownerId.isNotEmpty) 'ownerId': ownerId,
      };
  factory Bill.fromJson(Map<String, dynamic> j) => Bill(
        id: '${j['id']}',
        name: '${j['name'] ?? ''}',
        kind: '${j['kind'] ?? 'بيت'}',
        dueDay: ((j['dueDay'] as num?)?.toInt() ?? 1).clamp(1, 31),
        usual: (j['usual'] as num?)?.toInt() ?? 0,
        active: j['active'] != false,
        ownerId: '${j['ownerId'] ?? ''}',
      );

  /// يوم الاستحقاق الفعلي في شهر معين (٣١ في فبراير ← آخر يوم في الشهر)
  DateTime dueIn(String mk) {
    final f = monthFirst(mk);
    return DateTime(f.year, f.month, min(dueDay, daysInMonth(f.year, f.month)));
  }
}

// ==================== v9: متكرر • تحويش • جمعية • أقساط ====================

int _i(dynamic v, [int def = 0]) => (v as num?)?.toInt() ?? def;

/// يوم معين في شهر (٣١ في شهر ٣٠ يوم ← آخر يوم)
DateTime dayIn(String mk, int day) {
  final f = monthFirst(mk);
  return DateTime(f.year, f.month, min(max(1, day), daysInMonth(f.year, f.month)));
}

/// الشهر اللي بعد/قبل (yyyy-mm)
String addMonths(String mk, int n) {
  final f = monthFirst(mk);
  return monthKeyOf(DateTime(f.year, f.month + n, 1));
}

/// عدد الشهور من a لـ b (b − a)
int monthsBetween(String a, String b) {
  final x = monthFirst(a), y = monthFirst(b);
  return (y.year - x.year) * 12 + (y.month - x.month);
}

/// مصروف متكرر (إيجار، نت، مصروف العيال…): بيظهر «مستني موافقتك» في يومه — عمره ما بيتسجل لوحده
class Recurring {
  String id, name, type, group, category, placeId, personId, note;
  int amount, day;
  bool active;
  Recurring({
    required this.id,
    required this.name,
    this.type = tExpense,
    this.group = kGroupHome,
    this.category = '',
    this.placeId = '',
    this.personId = '',
    this.note = '',
    this.amount = 0,
    this.day = 1,
    this.active = true,
  });
  Map<String, dynamic> toJson() => {
        'id': id, 'name': name, 'type': type, 'group': group, 'category': category, 'placeId': placeId,
        'personId': personId, 'note': note, 'amount': amount, 'day': day, 'active': active,
      };
  factory Recurring.fromJson(Map<String, dynamic> j) => Recurring(
        id: '${j['id']}',
        name: '${j['name'] ?? ''}',
        type: j['type'] == tWithdraw ? tWithdraw : tExpense,
        group: '${j['group'] ?? kGroupHome}',
        category: '${j['category'] ?? ''}',
        placeId: '${j['placeId'] ?? ''}',
        personId: '${j['personId'] ?? ''}',
        note: '${j['note'] ?? ''}',
        amount: _i(j['amount']),
        day: _i(j['day'], 1).clamp(1, 31),
        active: j['active'] != false,
      );
  String refFor(String mk) => 'rc:$id:$mk';
}

/// حصالة / هدف تحويش: الفلوس بتتنقل من مكان للحصالة (مش صرف)
class Goal {
  String id, name;
  int target;
  bool active;
  Goal({required this.id, required this.name, this.target = 0, this.active = true});
  Map<String, dynamic> toJson() => {'id': id, 'name': name, 'target': target, 'active': active};
  factory Goal.fromJson(Map<String, dynamic> j) =>
      Goal(id: '${j['id']}', name: '${j['name'] ?? ''}', target: _i(j['target']), active: j['active'] != false);
}

/// جمعية: قسط كل شهر × عدد الأعضاء — في شهر دورك بتقبض القسط × العدد
class Jamiya {
  String id, name, startMonth, turnMonth;
  int installment, members, payDay;
  bool active;
  Jamiya({
    required this.id,
    required this.name,
    required this.startMonth,
    required this.turnMonth,
    this.installment = 0,
    this.members = 10,
    this.payDay = 1,
    this.active = true,
  });
  Map<String, dynamic> toJson() => {
        'id': id, 'name': name, 'startMonth': startMonth, 'turnMonth': turnMonth,
        'installment': installment, 'members': members, 'payDay': payDay, 'active': active,
      };
  factory Jamiya.fromJson(Map<String, dynamic> j) => Jamiya(
        id: '${j['id']}',
        name: '${j['name'] ?? ''}',
        startMonth: '${j['startMonth'] ?? monthKeyOf(DateTime.now())}',
        turnMonth: '${j['turnMonth'] ?? monthKeyOf(DateTime.now())}',
        installment: _i(j['installment']),
        members: max(1, _i(j['members'], 10)),
        payDay: _i(j['payDay'], 1).clamp(1, 31),
        active: j['active'] != false,
      );
  String get endMonth => addMonths(startMonth, members - 1);
  int get payout => installment * members;
  bool covers(String mk) => monthsBetween(startMonth, mk) >= 0 && monthsBetween(mk, endMonth) >= 0;
}

/// قسط / دين عليا: كل دفعة = مصروف عادي من مكان (بند «أقساط»)
class Debt {
  String id, name, startMonth;
  int total, installment, dueDay;
  bool active;
  Debt({
    required this.id,
    required this.name,
    required this.startMonth,
    this.total = 0,
    this.installment = 0,
    this.dueDay = 1,
    this.active = true,
  });
  Map<String, dynamic> toJson() => {
        'id': id, 'name': name, 'startMonth': startMonth, 'total': total,
        'installment': installment, 'dueDay': dueDay, 'active': active,
      };
  factory Debt.fromJson(Map<String, dynamic> j) => Debt(
        id: '${j['id']}',
        name: '${j['name'] ?? ''}',
        startMonth: '${j['startMonth'] ?? monthKeyOf(DateTime.now())}',
        total: _i(j['total']),
        installment: _i(j['installment']),
        dueDay: _i(j['dueDay'], 1).clamp(1, 31),
        active: j['active'] != false,
      );
}

/// حالة الميزانية لبند في الشهر
class BudgetState {
  final String key;
  final int limit, spent;
  const BudgetState(this.key, this.limit, this.spent);
  int get pct => limit <= 0 ? 0 : (spent * 100 ~/ limit);
  /// 0 = تمام • 80 = قرّب • 100 = خلص/عدّى
  int get level => pct >= 100 ? 100 : (pct >= 80 ? 80 : 0);
}

/// أمانة شخص في شهر
class TrustMonth {
  final int opening, received, paid, returned;
  const TrustMonth(this.opening, this.received, this.paid, this.returned);
  int get closing => opening + received - paid - returned;
  /// لو بالسالب: «ليا عنده»
  int get owesMe => closing < 0 ? -closing : 0;
  int get remaining => closing > 0 ? closing : 0;
}

/// تنبيه متجدول
class ReminderItem {
  final int id;
  final DateTime when;
  final String title, body;
  const ReminderItem(this.id, this.when, this.title, this.body);
}

String trustBalText(int bal) =>
    bal < 0 ? 'ليا عنده ${balanceGuard.text(-bal)}' : (bal == 0 ? 'مفيش رصيد' : 'معايا من فلوسه ${balanceGuard.text(bal)}');

int stableId(String s) {
  var h = 0x811c9dc5;
  for (final c in s.codeUnits) {
    h ^= c;
    h = (h * 0x01000193) & 0x7fffffff;
  }
  return h;
}

/// صنف جوه مصروف («تفاصيل الصرف»): اسم + مبلغ اختياري (بالقروش، null = من غير مبلغ)
class TxnItem {
  String name;
  int? amount;
  TxnItem({required this.name, this.amount});
  Map<String, dynamic> toJson() => {'n': name, if (amount != null) 'a': amount};
  static TxnItem? fromJson(dynamic j) {
    if (j is! Map) return null;
    final n = cleanLabel('${j['n'] ?? j['name'] ?? ''}');
    if (n.isEmpty) return null;
    final a = (j['a'] ?? j['amount']) as num?;
    return TxnItem(name: n, amount: a == null ? null : a.toInt().abs());
  }
}

class Txn {
  String id;
  String type;
  int amount; // بالقروش، دايمًا موجب
  String date; // yyyy-mm-dd
  String placeId; // مكان الفلوس: «منين» للخارج، «فين» للداخل
  String toPlaceId; // للتحويل بس
  String group; // شخصي/شغل/بيت (مصروف، فاتورة، وسحب لو اختار)
  String category;
  String personId; // فرد الأسرة (مصروف) أو الشخص (سلفة/رد)
  String billId;
  String billMonth;
  String note; // السبب/المصدر (اختياري)
  String refId; // استلام تحويل: رقم التحويل اللي جه من الأساسي (عشان مايتسجلش مرتين)
  String createdAt;
  List<TxnItem> items; // «تفاصيل الصرف» (اختياري)
  String authorId; // v6: لو اتسجلت من تليفون تاني ← رقم التليفون اللي سجّلها
  String authorName; // v6: اسم التليفون اللي سجّلها
  String photo; // v9: اسم صورة الإيصال (على التليفون ده بس — مش بتتبعت في النسخة)
  bool pending = false; // v6 (مش بيتحفظ): سجّلتها لتليفون تاني ولسه ماوصلتلوش
  Txn({
    required this.id,
    required this.type,
    required this.amount,
    required this.date,
    required this.placeId,
    this.toPlaceId = '',
    this.group = '',
    this.category = '',
    this.personId = '',
    this.billId = '',
    this.billMonth = '',
    this.note = '',
    this.refId = '',
    String? createdAt,
    List<TxnItem>? items,
    this.authorId = '',
    this.authorName = '',
    this.photo = '',
  })  : createdAt = createdAt ?? DateTime.now().toIso8601String(),
        items = items ?? [];

  Map<String, dynamic> toJson() => {
        'id': id,
        'type': type,
        'amount': amount,
        'date': date,
        'placeId': placeId,
        if (toPlaceId.isNotEmpty) 'toPlaceId': toPlaceId,
        if (group.isNotEmpty) 'group': group,
        if (category.isNotEmpty) 'category': category,
        if (personId.isNotEmpty) 'personId': personId,
        if (billId.isNotEmpty) 'billId': billId,
        if (billMonth.isNotEmpty) 'billMonth': billMonth,
        if (note.isNotEmpty) 'note': note,
        if (refId.isNotEmpty) 'refId': refId,
        'createdAt': createdAt,
        if (items.isNotEmpty) 'items': items.map((e) => e.toJson()).toList(),
        if (authorId.isNotEmpty) 'authorId': authorId,
        if (authorName.isNotEmpty) 'authorName': authorName,
        if (photo.isNotEmpty) 'photo': photo,
      };
  factory Txn.fromJson(Map<String, dynamic> j) => Txn(
        id: '${j['id']}',
        type: '${j['type']}',
        amount: (j['amount'] as num?)?.toInt().abs() ?? 0,
        date: '${j['date']}',
        placeId: '${j['placeId'] ?? ''}',
        toPlaceId: '${j['toPlaceId'] ?? ''}',
        group: '${j['group'] ?? ''}',
        category: '${j['category'] ?? ''}',
        personId: '${j['personId'] ?? ''}',
        billId: '${j['billId'] ?? ''}',
        billMonth: '${j['billMonth'] ?? ''}',
        note: '${j['note'] ?? ''}',
        refId: '${j['refId'] ?? ''}',
        createdAt: '${j['createdAt'] ?? ''}',
        items: (j['items'] is List)
            ? (j['items'] as List).map(TxnItem.fromJson).whereType<TxnItem>().toList()
            : null,
        authorId: '${j['authorId'] ?? ''}',
        authorName: cleanLabel('${j['authorName'] ?? ''}'),
        photo: '${j['photo'] ?? ''}',
      );
  Txn copy() => Txn.fromJson(toJson())..pending = pending;

  /// v6: اتسجلت من تليفون تاني (أو سجّلتها انا لتليفون تاني)
  bool get byOther => authorId.isNotEmpty;

  /// يدخل في «إجمالي الصرف»: مصروف + فاتورة + سحب
  bool get isSpend => type == tExpense || type == tBill || type == tWithdraw;

  /// مجموع الأصناف اللي ليها مبلغ
  int get itemsSum => items.fold<int>(0, (s, e) => s + (e.amount ?? 0));

  /// الباقي «من غير تفصيل» (لو الأصناف أقل من المبلغ)
  int get itemsRemainder => items.isEmpty ? 0 : max(0, amount - itemsSum);

  /// ملخص الأصناف في سطر: «عيش 60 • زيت 180 • رز»
  String get itemsLine => items.map((e) => e.amount == null ? e.name : '${e.name} ${money(e.amount!)}').join(' • ');
}

/// نتيجة البحث بالاسم (صنف/ملاحظة/بند)
class ItemSearch {
  final List<Txn> txns; // العمليات اللي فيها الاسم ده (الأحدث الأول)
  final int total; // مجموع مبالغ الأصناف المطابقة
  final int withAmount; // عدد الأصناف المطابقة اللي ليها مبلغ
  final int noAmount; // مرات من غير مبلغ (صنف من غير مبلغ، أو ملاحظة/بند من غير تفصيل)
  final Map<String, List<TxnItem>> matched; // رقم العملية ← الأصناف المطابقة
  const ItemSearch(this.txns, this.total, this.withAmount, this.noAmount, this.matched);
  bool get hasItems => withAmount > 0 || matched.values.any((l) => l.isNotEmpty);
}

/// شهر جاي من التليفون التاني (محفوظ لوحده، مش بيتخلط بأرصدة التليفون ده)
class ImportedMonth {
  final String phoneId;
  final String phoneName;
  final String month;
  final String exportedAt;
  final List<Txn> txns;
  final Map<String, String> placeNames;
  final Map<String, String> personNames;
  final Map<String, String> billNames;
  final Map<String, int> endBalances; // اسم المكان ← رصيده آخر الشهر
  ImportedMonth({
    required this.phoneId,
    required this.phoneName,
    required this.month,
    required this.exportedAt,
    required this.txns,
    required this.placeNames,
    required this.personNames,
    required this.billNames,
    required this.endBalances,
  });
  String get key => '$phoneId|$month';
  Map<String, dynamic> toJson() => {
        'phoneId': phoneId,
        'phoneName': phoneName,
        'month': month,
        'exportedAt': exportedAt,
        'txns': txns.map((e) => e.toJson()).toList(),
        'placeNames': placeNames,
        'personNames': personNames,
        'billNames': billNames,
        'endBalances': endBalances,
      };
  static Map<String, String> _sm(dynamic m) => m is Map
      ? m.map((k, v) => MapEntry('$k', '$v'))
      : <String, String>{};
  factory ImportedMonth.fromJson(Map<String, dynamic> j) => ImportedMonth(
        phoneId: '${j['phoneId']}',
        phoneName: '${j['phoneName'] ?? ''}',
        month: '${j['month']}',
        exportedAt: '${j['exportedAt'] ?? ''}',
        txns: ((j['txns'] as List?) ?? [])
            .whereType<Map>()
            .map((e) => Txn.fromJson(Map<String, dynamic>.from(e)))
            .toList(),
        placeNames: _sm(j['placeNames']),
        personNames: _sm(j['personNames']),
        billNames: _sm(j['billNames']),
        endBalances: (j['endBalances'] is Map)
            ? (j['endBalances'] as Map)
                .map((k, v) => MapEntry('$k', (v as num?)?.toInt() ?? 0))
            : <String, int>{},
      );
}

class TransferResult {
  final bool ok;
  final String message;
  final Txn? txn;
  const TransferResult(this.ok, this.message, {this.txn});
}

class ImportResult {
  final bool ok;
  final bool replaced;
  final String message;
  final ImportedMonth? month;
  const ImportResult(this.ok, this.message, {this.replaced = false, this.month});
}

/// ملخص شهر لتليفون واحد
/// نتيجة ملف القوائم (معاينة أو دمج)
class ListsResult {
  final bool ok;
  final String error;
  final int people, categories, bills, places, missingPlaces, other;
  final String fromName;
  const ListsResult(this.ok, this.error,
      {this.people = 0,
      this.categories = 0,
      this.bills = 0,
      this.places = 0,
      this.missingPlaces = 0,
      this.other = 0,
      this.fromName = ''});
  int get total => people + categories + bills + places + other;

  /// «5 أفراد، 12 بند، 3 فواتير…»
  String describe({bool withPlaces = true}) {
    String n(int c, String one, String two, String many) =>
        c == 1 ? one : (c == 2 ? two : '$c $many');
    final parts = <String>[
      if (people > 0) n(people, 'فرد واحد', 'فردين', 'أفراد'),
      if (categories > 0) n(categories, 'بند واحد', 'بندين', 'بنود'),
      if (bills > 0) n(bills, 'فاتورة واحدة', 'فاتورتين', 'فواتير'),
      if (withPlaces && places > 0) n(places, 'مكان واحد', 'مكانين', 'أماكن'),
      if (other > 0) n(other, 'اختيار واحد', 'اختيارين', 'اختيارات (مصادر/أسباب/أسماء فواتير)'),
    ];
    return parts.isEmpty ? 'مفيش حاجة جديدة' : parts.join('، ');
  }
}

class PeerInfo {
  final String id, name, at;
  final bool partial; // نسخة قديمة (من غير صورة كاملة)
  const PeerInfo(this.id, this.name, this.at, this.partial);
  String get label => name.isEmpty ? 'التليفون التاني' : name;
}

class CopyResult {
  final bool ok;
  final String message;
  final int months, listsAdded, entries, confirmed;
  final String fromName, exportedAt;
  const CopyResult(this.ok, this.message,
      {this.months = 0, this.listsAdded = 0, this.fromName = '', this.exportedAt = '', this.entries = 0, this.confirmed = 0});
}

/// اللي «تحديث» هيعمله
class SyncPlan {
  final List<Map<String, dynamic>> copies, months, lists, transfers;
  const SyncPlan({required this.copies, required this.months, required this.lists, required this.transfers});
  bool get isEmpty => copies.isEmpty && months.isEmpty && lists.isEmpty && transfers.isEmpty;
}

class MonthSummary {
  int expenses = 0; // مصروفات (من غير الفواتير)
  int bills = 0;
  int withdraws = 0;
  int added = 0;
  int advancesGiven = 0;
  int advancesBack = 0;
  int transfers = 0;
  int toPhone = 0; // اتحول للتليفون التاني (مش صرف)
  int fromPhone = 0; // اتاستلم من الأساسي (مش صرف ولا دخل جديد)
  // v9 (كلها مش صرف)
  int trustIn = 0, trustPay = 0, trustBack = 0, saved = 0, unsaved = 0, jamPaid = 0, jamGot = 0;
  final Map<String, int> byGroup = {};
  final Map<String, int> byCategory = {}; // «المجموعة • البند»
  final Map<String, int> byPerson = {}; // اسم الفرد ← المصروف
  final Map<String, int> byPlaceOut = {};
  int get totalSpend => expenses + bills + withdraws;
  int count = 0;

  void addAll(MonthSummary o) {
    expenses += o.expenses;
    bills += o.bills;
    withdraws += o.withdraws;
    added += o.added;
    advancesGiven += o.advancesGiven;
    advancesBack += o.advancesBack;
    transfers += o.transfers;
    toPhone += o.toPhone;
    fromPhone += o.fromPhone;
    trustIn += o.trustIn;
    trustPay += o.trustPay;
    trustBack += o.trustBack;
    saved += o.saved;
    unsaved += o.unsaved;
    jamPaid += o.jamPaid;
    jamGot += o.jamGot;
    count += o.count;
    void mrg(Map<String, int> a, Map<String, int> b) =>
        b.forEach((k, v) => a[k] = (a[k] ?? 0) + v);
    mrg(byGroup, o.byGroup);
    mrg(byCategory, o.byCategory);
    mrg(byPerson, o.byPerson);
    mrg(byPlaceOut, o.byPlaceOut);
  }
}

MonthSummary summarize(
  Iterable<Txn> txns,
  String mk, {
  required String Function(String id) personName,
  required String Function(String id) placeName,
}) {
  final s = MonthSummary();
  for (final t in txns) {
    if (!inMonth(t.date, mk)) continue;
    s.count++;
    switch (t.type) {
      case tExpense:
        s.expenses += t.amount;
        break;
      case tBill:
        s.bills += t.amount;
        break;
      case tWithdraw:
        s.withdraws += t.amount;
        break;
      case tAdd:
        // «إضافة رصيد» مصدرها «من التليفون الأساسي» = استلام تحويل، مش فلوس جديدة
        if (isPhoneSource(t.note)) {
          s.fromPhone += t.amount;
        } else {
          s.added += t.amount;
        }
        break;
      case tToPhone:
        s.toPhone += t.amount;
        break;
      case tFromPhone:
        s.fromPhone += t.amount;
        break;
      case tAdvance:
        s.advancesGiven += t.amount;
        break;
      case tRepay:
        s.advancesBack += t.amount;
        break;
      case tTransfer:
        s.transfers += t.amount;
        break;
      case tTrustIn:
        s.trustIn += t.amount;
        break;
      case tTrustPay:
        s.trustPay += t.amount;
        break;
      case tTrustBack:
        s.trustBack += t.amount;
        break;
      case tSave:
        s.saved += t.amount;
        break;
      case tUnsave:
        s.unsaved += t.amount;
        break;
      case tJamPay:
        s.jamPaid += t.amount;
        break;
      case tJamGet:
        s.jamGot += t.amount;
        break;
    }
    if (t.isSpend) {
      final g = t.group.isNotEmpty
          ? t.group
          : t.type == tWithdraw
              ? 'سحب بدون بند'
              : 'من غير نوع';
      s.byGroup[g] = (s.byGroup[g] ?? 0) + t.amount;
      final cat = t.type == tBill
          ? 'فواتير • ${t.category.isEmpty ? 'فاتورة' : t.category}'
          : t.category.isNotEmpty
              ? '$g • ${t.category}'
              : t.type == tWithdraw
                  ? 'سحب بدون بند'
                  : '$g • بدون بند';
      s.byCategory[cat] = (s.byCategory[cat] ?? 0) + t.amount;
      if (t.personId.isNotEmpty) {
        final n = personName(t.personId);
        s.byPerson[n] = (s.byPerson[n] ?? 0) + t.amount;
      }
      final pn = placeName(t.placeId);
      s.byPlaceOut[pn] = (s.byPlaceOut[pn] ?? 0) + t.amount;
    }
  }
  return s;
}

class MoneyData {
  String phoneId;
  String phoneName;
  String role; // main | second | '' (لسه متحددش)
  List<Place> places;
  List<Person> people;
  List<Bill> bills;
  List<Txn> txns;
  Map<String, List<String>> categories;
  Map<String, ImportedMonth> imported;
  Map<String, String> copySeen; // تليفون ← وقت آخر نسخة كاملة اتاستلمت منه
  String lastPlaceId;
  String lastInPlaceId;
  List<String> sources; // مصادر الفلوس اللي بتدخل (إضافة رصيد)
  List<String> reasons; // أسباب السحب
  List<String> billNames; // أسماء الفواتير اللي اتكتبت قبل كده
  List<String> itemNames; // أسماء الأصناف («تفاصيل الصرف») اللي اتكتبت قبل كده
  String peerName; // اسم التليفون التاني (من آخر ملف جه منه)
  String syncFolder; // فولدر الاستلام اللي اتحدد مرة واحدة ('' = لسه)
  /// آخر صورة كاملة من كل تليفون تاني (عشان تتفرج عليه): تليفون ← {name, at, data}
  Map<String, Map<String, dynamic>> peers;
  // v6: إخفاء الأرصدة برقم سري (hash بملح — عمره ما بيتبعت للتليفون التاني)
  String pinSalt;
  String pinHash;
  int pinLen;
  int pinFails;
  String pinLockUntil;
  /// v6: مصروفات سجّلتها انا لتليفون تاني (لسه ماتأكدش إنها وصلت): رقم العملية ← {to, toName, txn}
  Map<String, Map<String, dynamic>> outbox;
  /// v6: أرقام المصروفات اللي جاتلي من تليفون تاني واتسجلت عندي (عشان ماتتسجلش مرتين أبدًا)
  List<String> peerSeen;
  // ---------- v9 (كلها اختيارية: النسخ القديمة بتفتح عادي) ----------
  /// ميزانية الشهر لكل بند: «النوع • البند» ← قروش
  Map<String, int> budgets;
  /// آخر تنبيه ميزانية اتبعت: «شهر|بند» ← 80 أو 100 (على التليفون ده بس)
  Map<String, int> budgetSent;
  List<Recurring> recurring;
  /// المتكرر اللي قلت عليه «مش الشهر ده»: «id|شهر» ← skip (على التليفون ده بس)
  Map<String, String> recurDone;
  List<Goal> goals;
  List<Jamiya> jamiyas;
  List<Debt> debts;
  /// الناس اللي بيدّوني فلوس أمانة (أرقام من قايمة الناس) — مفيش أسامي جاهزة
  List<String> trustPeople;
  /// آخر الشهر: «شخص|شهر» ← carry (يترحّل) أو back (رجّعته)
  Map<String, String> trustEnd;
  bool remindersOn; // التنبيهات (على التليفون ده بس)
  /// v12: فلوس المشتريات النهارده (يوم واحد بس — بتتصفّر لوحدها تاني يوم)
  String shopDate;
  int shopAmount;
  String transferInPlaceId; // المكان اللي التحويلات بتدخله على طول ('' = اسأل)

  MoneyData({
    required this.phoneId,
    this.phoneName = '',
    this.role = '',
    List<Place>? places,
    List<Person>? people,
    List<Bill>? bills,
    List<Txn>? txns,
    Map<String, List<String>>? categories,
    Map<String, ImportedMonth>? imported,
    Map<String, String>? copySeen,
    this.lastPlaceId = '',
    this.lastInPlaceId = '',
    List<String>? sources,
    List<String>? reasons,
    List<String>? billNames,
    List<String>? itemNames,
    this.peerName = '',
    this.syncFolder = '',
    Map<String, Map<String, dynamic>>? peers,
    this.pinSalt = '',
    this.pinHash = '',
    this.pinLen = 0,
    this.pinFails = 0,
    this.pinLockUntil = '',
    Map<String, Map<String, dynamic>>? outbox,
    List<String>? peerSeen,
    Map<String, int>? budgets,
    Map<String, int>? budgetSent,
    List<Recurring>? recurring,
    Map<String, String>? recurDone,
    List<Goal>? goals,
    List<Jamiya>? jamiyas,
    List<Debt>? debts,
    List<String>? trustPeople,
    Map<String, String>? trustEnd,
    this.remindersOn = false,
    this.shopDate = '',
    this.shopAmount = 0,
    this.transferInPlaceId = '',
  })  : budgets = budgets ?? {},
        budgetSent = budgetSent ?? {},
        recurring = recurring ?? [],
        recurDone = recurDone ?? {},
        goals = goals ?? [],
        jamiyas = jamiyas ?? [],
        debts = debts ?? [],
        trustPeople = trustPeople ?? [],
        trustEnd = trustEnd ?? {},
        peers = peers ?? {},
        outbox = outbox ?? {},
        peerSeen = peerSeen ?? [],
        sources = sources ?? [],
        reasons = reasons ?? [],
        itemNames = itemNames ?? [],
        billNames = billNames ?? List<String>.from(kDefaultBillNames),
        places = places ?? [],
        people = people ?? [],
        bills = bills ?? [],
        txns = txns ?? [],
        categories = categories ??
            kDefaultCategories.map((k, v) => MapEntry(k, List<String>.from(v))),
        imported = imported ?? {},
        copySeen = copySeen ?? {};

  /// تسطيبة جديدة: فاضية (مفيش أي بيانات شخصية) — بس الأماكن التلاتة الأساسية برصيد صفر
  factory MoneyData.fresh() => MoneyData(
        phoneId: newId('ph'),
        places: [
          Place(id: newId('pl'), name: 'كاش', kind: kPlaceCash),
          Place(id: newId('pl'), name: 'بنك', kind: kPlaceBank),
          Place(id: newId('pl'), name: 'محفظة', kind: kPlaceWallet),
        ],
      );

  bool get isMain => role != 'second';

  /// اسم التليفون ده (لو فاضي ← الكلام القديم حسب الدور، للنسخ القديمة بس)
  String get badgeName {
    final n = cleanLabel(phoneName);
    return n.isEmpty ? (isMain ? 'الأساسي' : 'التليفون التاني') : n;
  }

  /// اسم التليفون التاني (اتعرف من آخر ملف جه منه)
  String get otherName {
    final n = cleanLabel(peerName);
    return n.isEmpty ? 'التليفون التاني' : n;
  }

  void learnPeer(dynamic name) {
    final n = cleanLabel('${name ?? ''}');
    if (n.isNotEmpty && n.length <= 60) peerName = n;
  }
  bool get hasAnyData =>
      txns.isNotEmpty || people.isNotEmpty || bills.isNotEmpty || imported.isNotEmpty ||
      places.any((p) => p.opening != 0);

  Map<String, dynamic> toJson() => {
        'app': kAppName,
        'format': 1,
        'phoneId': phoneId,
        'phoneName': phoneName,
        'role': role,
        'places': places.map((e) => e.toJson()).toList(),
        'people': people.map((e) => e.toJson()).toList(),
        'bills': bills.map((e) => e.toJson()).toList(),
        'txns': txns.map((e) => e.toJson()).toList(),
        'categories': categories,
        'imported': imported.map((k, v) => MapEntry(k, v.toJson())),
        'copySeen': copySeen,
        'lastPlaceId': lastPlaceId,
        'lastInPlaceId': lastInPlaceId,
        'sources': sources,
        'reasons': reasons,
        'billNames': billNames,
        'itemNames': itemNames,
        'peerName': peerName,
        'syncFolder': syncFolder,
        'peers': peers,
        if (pinHash.isNotEmpty) 'pinSalt': pinSalt,
        if (pinHash.isNotEmpty) 'pinHash': pinHash,
        if (pinHash.isNotEmpty) 'pinLen': pinLen,
        if (pinFails > 0) 'pinFails': pinFails,
        if (pinLockUntil.isNotEmpty) 'pinLockUntil': pinLockUntil,
        if (outbox.isNotEmpty) 'outbox': outbox,
        if (peerSeen.isNotEmpty) 'peerSeen': peerSeen,
        if (budgets.isNotEmpty) 'budgets': budgets,
        if (budgetSent.isNotEmpty) 'budgetSent': budgetSent,
        if (recurring.isNotEmpty) 'recurring': recurring.map((e) => e.toJson()).toList(),
        if (recurDone.isNotEmpty) 'recurDone': recurDone,
        if (goals.isNotEmpty) 'goals': goals.map((e) => e.toJson()).toList(),
        if (jamiyas.isNotEmpty) 'jamiyas': jamiyas.map((e) => e.toJson()).toList(),
        if (debts.isNotEmpty) 'debts': debts.map((e) => e.toJson()).toList(),
        if (trustPeople.isNotEmpty) 'trustPeople': trustPeople,
        if (trustEnd.isNotEmpty) 'trustEnd': trustEnd,
        if (remindersOn) 'remindersOn': true,
        if (shopAmount > 0 && shopDate.isNotEmpty) 'shopDate': shopDate,
        if (shopAmount > 0 && shopDate.isNotEmpty) 'shopAmount': shopAmount,
        if (transferInPlaceId.isNotEmpty) 'transferInPlaceId': transferInPlaceId,
        if (trIgnored.isNotEmpty) 'trIgnored': trIgnored,
      };

  factory MoneyData.fromJson(Map<String, dynamic> j) {
    List<T> l<T>(String k, T Function(Map<String, dynamic>) f) =>
        ((j[k] as List?) ?? [])
            .whereType<Map>()
            .map((e) => f(Map<String, dynamic>.from(e)))
            .toList();
    List<String> sl(String k) {
      final out = <String>[];
      if (j[k] is List) {
        for (final e in j[k] as List) {
          addChoice(out, '$e');
        }
      }
      return out;
    }

    final cats = <String, List<String>>{};
    if (j['categories'] is Map) {
      (j['categories'] as Map).forEach((k, v) {
        if (v is List) {
          final l = <String>[];
          for (final e in v) {
            addChoice(l, '$e');
          }
          cats['$k'] = l;
        }
      });
    }
    for (final g in kGroups) {
      cats.putIfAbsent(g, () => List<String>.from(kDefaultCategories[g]!));
    }
    final imp = <String, ImportedMonth>{};
    if (j['imported'] is Map) {
      (j['imported'] as Map).forEach((k, v) {
        if (v is Map) {
          final m = ImportedMonth.fromJson(Map<String, dynamic>.from(v));
          imp[m.key] = m;
        }
      });
    }
    return MoneyData(
      phoneId: '${j['phoneId'] ?? newId('ph')}',
      phoneName: '${j['phoneName'] ?? ''}',
      role: '${j['role'] ?? ''}',
      places: l('places', Place.fromJson),
      people: l('people', Person.fromJson),
      bills: l('bills', Bill.fromJson),
      txns: l('txns', Txn.fromJson),
      categories: cats,
      imported: imp,
      copySeen: (j['copySeen'] is Map) ? (j['copySeen'] as Map).map((k, v) => MapEntry('$k', '$v')) : null,
      lastPlaceId: '${j['lastPlaceId'] ?? ''}',
      lastInPlaceId: '${j['lastInPlaceId'] ?? ''}',
      sources: sl('sources'),
      reasons: sl('reasons'),
      billNames: j['billNames'] is List ? sl('billNames') : null,
      itemNames: sl('itemNames'),
      peerName: '${j['peerName'] ?? ''}',
      syncFolder: '${j['syncFolder'] ?? ''}',
      peers: _peersFrom(j['peers']),
      pinSalt: '${j['pinSalt'] ?? ''}',
      pinHash: '${j['pinHash'] ?? ''}',
      pinLen: (j['pinLen'] as num?)?.toInt() ?? 0,
      pinFails: (j['pinFails'] as num?)?.toInt() ?? 0,
      pinLockUntil: '${j['pinLockUntil'] ?? ''}',
      outbox: _outboxFrom(j['outbox']),
      peerSeen: (j['peerSeen'] is List) ? [for (final e in j['peerSeen'] as List) '$e'] : null,
      budgets: _intMap(j['budgets']),
      budgetSent: _intMap(j['budgetSent']),
      recurring: l('recurring', Recurring.fromJson),
      recurDone: (j['recurDone'] is Map) ? (j['recurDone'] as Map).map((k, v) => MapEntry('$k', '$v')) : null,
      goals: l('goals', Goal.fromJson),
      jamiyas: l('jamiyas', Jamiya.fromJson),
      debts: l('debts', Debt.fromJson),
      trustPeople: (j['trustPeople'] is List) ? [for (final e in j['trustPeople'] as List) '$e'] : null,
      trustEnd: (j['trustEnd'] is Map) ? (j['trustEnd'] as Map).map((k, v) => MapEntry('$k', '$v')) : null,
      remindersOn: j['remindersOn'] == true,
      shopDate: '${j['shopDate'] ?? ''}',
      shopAmount: _i(j['shopAmount']),
      transferInPlaceId: '${j['transferInPlaceId'] ?? ''}',
    )..trIgnored = (j['trIgnored'] is List) ? [for (final e in j['trIgnored'] as List) '$e'] : [];
  }

  static Map<String, int> _intMap(dynamic raw) {
    final out = <String, int>{};
    if (raw is Map) {
      raw.forEach((k, v) {
        if (v is num) out['$k'] = v.toInt();
      });
    }
    return out;
  }

  static Map<String, Map<String, dynamic>> _outboxFrom(dynamic raw) {
    final out = <String, Map<String, dynamic>>{};
    if (raw is Map) {
      raw.forEach((k, v) {
        if (v is Map && v['txn'] is Map && '${v['to'] ?? ''}'.isNotEmpty) out['$k'] = Map<String, dynamic>.from(v);
      });
    }
    return out;
  }

  // ---------- v6: الرقم السري ----------
  bool get hasPin => pinHash.isNotEmpty && pinSalt.isNotEmpty;

  void setPin(String pin) {
    if (!validPin(pin)) throw ArgumentError('pin');
    pinSalt = newSalt();
    pinHash = pinHashOf(pinSalt, pin);
    pinLen = pin.length;
    pinFails = 0;
    pinLockUntil = '';
  }

  void clearPin() {
    pinSalt = '';
    pinHash = '';
    pinLen = 0;
    pinFails = 0;
    pinLockUntil = '';
  }

  /// ثواني الانتظار الباقية بعد 5 مرات غلط (0 = مفتوح)
  int pinWaitSeconds(DateTime now) {
    final u = DateTime.tryParse(pinLockUntil);
    if (u == null) return 0;
    final left = u.difference(now).inMilliseconds;
    return left <= 0 ? 0 : (left / 1000).ceil();
  }

  /// تجربة الرقم: صح / غلط (فاضل كام) / مقفول (استنى كام ثانية). 5 مرات غلط ← 30 ثانية.
  PinTry tryPin(String pin, DateTime now) {
    final wait = pinWaitSeconds(now);
    if (wait > 0) return PinTry(PinState.locked, waitSeconds: wait);
    if (hasPin && pinHashOf(pinSalt, pin) == pinHash) {
      pinFails = 0;
      pinLockUntil = '';
      return const PinTry(PinState.ok);
    }
    pinFails++;
    if (pinFails >= kPinMaxTries) {
      pinFails = 0;
      pinLockUntil = now.add(const Duration(seconds: kPinLockSeconds)).toIso8601String();
      return const PinTry(PinState.locked, waitSeconds: kPinLockSeconds);
    }
    return PinTry(PinState.wrong, triesLeft: kPinMaxTries - pinFails);
  }

  // ---------- v6: مصروفات بسجّلها لتليفون تاني ----------
  /// بتتحفظ عندي «لسه ماوصلتش» وبتتبعت جوه «ابعت نسختي» لحد ما التليفون التاني يأكد إنها وصلت
  Txn addPeerEntry(String peerId, String peerName, Txn t) {
    final x = t.copy()
      ..authorId = phoneId
      ..authorName = badgeName
      ..pending = false;
    outbox[x.id] = {'to': peerId, 'toName': cleanLabel(peerName), 'at': DateTime.now().toIso8601String(), 'txn': x.toJson()};
    return x;
  }

  /// اللي لسه ماوصلش للتليفون ده
  List<Txn> pendingFor(String peerId) => [
        for (final v in outbox.values)
          if ('${v['to']}' == peerId) Txn.fromJson(Map<String, dynamic>.from(v['txn'] as Map))..pending = true
      ];

  /// مسح مصروف سجّلته لتليفون تاني (قبل ما يوصله بس)
  bool removePeerEntry(String id) => outbox.remove(id) != null;

  static Map<String, Map<String, dynamic>> _peersFrom(dynamic raw) {
    final out = <String, Map<String, dynamic>>{};
    if (raw is Map) {
      raw.forEach((k, v) {
        if (v is Map && v['data'] is Map) out['$k'] = Map<String, dynamic>.from(v);
      });
    }
    return out;
  }

  // ---------- الفُرجة على التليفون التاني ----------
  /// صورة كاملة من التليفون ده (أماكن + أرصدة البداية + كل العمليات + السلف + الفواتير + القوايم)
  /// من غير اللي جاله من تليفونات تانية ومن غير إعدادات الاستلام.
  Map<String, dynamic> snapshotJson() {
    final j = toJson();
    for (final k in ['imported', 'copySeen', 'syncFolder', 'peers', 'lastPlaceId', 'lastInPlaceId',
      'pinSalt', 'pinHash', 'pinLen', 'pinFails', 'pinLockUntil', 'outbox', 'peerSeen']) {
      j.remove(k);
    }
    j['phoneName'] = badgeName;
    // v9: صور الإيصالات مش بتتبعت (عشان النسخة تفضل صغيرة) + إعدادات التليفون ده بس
    if (j['txns'] is List) {
      for (final t in (j['txns'] as List).whereType<Map>()) {
        t.remove('photo');
      }
    }
    for (final k in ['budgetSent', 'remindersOn', 'transferInPlaceId', 'recurDone', 'trIgnored', 'shopDate', 'shopAmount']) {
      j.remove(k);
    }
    // v6: المصروفات اللي جاتلي من التليفون التاني واتسجلت (عشان يعرف إنها وصلت حتى لو مسحتها بعدين)
    if (peerSeen.isNotEmpty) j['gotEntries'] = List<String>.from(peerSeen);
    j['balances'] = {for (final p in places) p.id: balanceOf(p.id)};
    return j;
  }

  /// التليفونات التانية اللي أقدر أتفرج عليها (من الصور الكاملة أو من الشهور القديمة)
  List<PeerInfo> knownPeers() {
    final m = <String, PeerInfo>{};
    peers.forEach((pid, v) {
      m[pid] = PeerInfo(pid, cleanLabel('${v['name'] ?? ''}'), '${v['at'] ?? ''}', false);
    });
    for (final im in imported.values) {
      if (m.containsKey(im.phoneId)) continue;
      m[im.phoneId] = PeerInfo(im.phoneId, cleanLabel(im.phoneName), lastCopyAt(im.phoneId), true);
    }
    final l = m.values.toList()..sort((a, b) => b.at.compareTo(a.at));
    return l;
  }

  /// بيانات التليفون التاني زي ما هي عنده (للفرجة بس — مش بتتحفظ ولا بتتعدل)
  MoneyData? peerView(String pid) {
    final v = peers[pid];
    if (v != null && v['data'] is Map) {
      final dj = Map<String, dynamic>.from(v['data'] as Map);
      for (final k in ['imported', 'peers', 'pinSalt', 'pinHash', 'pinLen', 'pinFails', 'pinLockUntil', 'outbox', 'peerSeen']) {
        dj.remove(k);
      }
      final pd = MoneyData.fromJson(dj);
      pd.phoneId = pid;
      if (cleanLabel(pd.phoneName).isEmpty) pd.phoneName = '${v['name'] ?? ''}';
      pd.peerName = badgeName;
      _addPending(pd, pid);
      return pd;
    }
    // نسخة قديمة (v3 أو ملف شهر): من الشهور اللي وصلت بس
    final ms = imported.values.where((m) => m.phoneId == pid).toList()..sort((a, b) => a.month.compareTo(b.month));
    if (ms.isEmpty) return null;
    final placeNames = <String, String>{}, personNames = <String, String>{}, bNames = <String, String>{};
    final txs = <Txn>[];
    final seen = <String>{};
    for (final m in ms) {
      placeNames.addAll(m.placeNames);
      personNames.addAll(m.personNames);
      bNames.addAll(m.billNames);
      for (final t in m.txns) {
        if (seen.add(t.id)) txs.add(t.copy());
      }
    }
    for (final t in txs) {
      if (t.placeId.isNotEmpty) placeNames.putIfAbsent(t.placeId, () => 'مكان');
      if (t.toPlaceId.isNotEmpty) placeNames.putIfAbsent(t.toPlaceId, () => 'مكان');
    }
    final pd = MoneyData(
      phoneId: pid,
      phoneName: ms.last.phoneName,
      places: [
        for (final e in placeNames.entries)
          Place(id: e.key, name: e.value, kind: _guessKind(e.value)),
      ],
      people: [for (final e in personNames.entries) Person(id: e.key, name: e.value)],
      bills: [for (final e in bNames.entries) Bill(id: e.key, name: e.value)],
      txns: txs,
      billNames: [],
      peerName: badgeName,
    );
    // رصيد البداية: من رصيد آخر الشهر اللي في آخر ملف (عشان الأرصدة تطلع صح لحد الشهر ده)
    final last = ms.last;
    final lastDay = isoDate(monthLast(last.month));
    for (final p in pd.places) {
      final eb = last.endBalances[p.name];
      if (eb == null) continue;
      p.opening = eb - pd.balanceOf(p.id, upTo: lastDay);
    }
    _addPending(pd, pid);
    return pd;
  }

  /// v6: المصروفات اللي سجّلتها للتليفون ده ولسه ماوصلتش ← بتظهر في الفرجة وبتأثر على رصيده (معاينة)
  void _addPending(MoneyData pd, String pid) {
    final have = {for (final t in pd.txns) t.id};
    for (final t in pendingFor(pid)) {
      if (have.contains(t.id)) continue;
      pd.txns.add(t);
    }
  }

  static String _guessKind(String name) {
    if (name.contains('كاش')) return kPlaceCash;
    if (name.contains('بنك')) return kPlaceBank;
    if (name.contains('محفظ')) return kPlaceWallet;
    return kPlaceOther;
  }

  // ---------- الاختيارات اللي بتتكتب مرة وتفضل ----------
  /// بند جديد تحت النوع ده (من غير تكرار)
  String addCategory(String group, String raw) => addChoice(categories.putIfAbsent(group, () => []), raw);
  String addSource(String raw) => addChoice(sources, raw);
  String addReason(String raw) => addChoice(reasons, raw);
  String addBillName(String raw) => addChoice(billNames, raw);
  String addItemName(String raw) => addChoice(itemNames, raw);

  /// بيحفظ أسماء أصناف العملية كاختيارات (ويوحّد الاسم مع الموجود: «عيش» = «عيش»)
  void learnItems(Txn t) {
    final keep = <TxnItem>[];
    for (final it in t.items) {
      final n = addItemName(it.name);
      if (n.isEmpty) continue;
      it.name = n;
      keep.add(it);
    }
    t.items = keep;
  }

  /// بحث بالاسم في الأصناف والملاحظات والبنود. [month] = null ← كل الشهور.
  /// الإجمالي = مجموع مبالغ الأصناف المطابقة بس. اللي من غير مبلغ بيتعدّ لوحده.
  ItemSearch searchByName(String q, {String? month}) {
    final nq = normalizeAr(cleanLabel(q));
    if (nq.isEmpty) return const ItemSearch([], 0, 0, 0, {});
    final words = nq.split(' ');
    bool hit(String s) {
      final h = normalizeAr(s);
      return words.every(h.contains);
    }

    final out = <Txn>[];
    final matched = <String, List<TxnItem>>{};
    var total = 0, withAmt = 0, noAmt = 0;
    for (final t in txns) {
      if (month != null && !inMonth(t.date, month)) continue;
      final its = t.items.where((e) => hit(e.name)).toList();
      final other = hit(t.note) || hit(t.category);
      if (its.isEmpty && !other) continue;
      out.add(t);
      matched[t.id] = its;
      if (its.isNotEmpty) {
        for (final e in its) {
          if (e.amount != null) {
            total += e.amount!;
            withAmt++;
          } else {
            noAmt++;
          }
        }
      } else if (t.isSpend) {
        noAmt++;
      }
    }
    out.sort((a, b) {
      final c = b.date.compareTo(a.date);
      return c != 0 ? c : b.createdAt.compareTo(a.createdAt);
    });
    return ItemSearch(out, total, withAmt, noAmt, matched);
  }

  /// شخص بالاسم: لو موجود (نفس الاسم بعد التنضيف) بيرجّعه، لو لأ بيضيفه
  Person? findOrAddPerson(String raw, {bool family = false, bool child = false}) {
    final c = cleanLabel(raw);
    if (c.isEmpty) return null;
    for (final p in people) {
      if (sameLabel(p.name, c)) return p;
    }
    final p = Person(id: newId('pe'), name: c, family: family, child: child);
    people.add(p);
    return p;
  }

  // ---------- أسماء ----------
  Place? placeById(String id) {
    for (final p in places) {
      if (p.id == id) return p;
    }
    return null;
  }

  Person? personById(String id) {
    for (final p in people) {
      if (p.id == id) return p;
    }
    return null;
  }

  Bill? billById(String id) {
    for (final b in bills) {
      if (b.id == id) return b;
    }
    return null;
  }

  String placeName(String id) => placeById(id)?.name ?? (id.isEmpty ? '—' : 'مكان اتمسح');
  String personName(String id) => personById(id)?.name ?? (id.isEmpty ? '' : 'شخص اتمسح');

  List<Place> get activePlaces => places.where((p) => !p.archived).toList();

  // ---------- الأرصدة ----------
  /// رصيد المكان = رصيد البداية + اللي دخل − اللي خرج (كل الأوقات).
  /// [upTo] لو موجود: لحد اليوم ده (شامل).
  int balanceOf(String placeId, {String? upTo, String? excludeTxnId}) {
    final p = placeById(placeId);
    var b = p?.opening ?? 0;
    for (final t in txns) {
      if (excludeTxnId != null && t.id == excludeTxnId) continue;
      if (upTo != null && t.date.compareTo(upTo) > 0) continue;
      b += deltaFor(t, placeId);
    }
    return b;
  }

  static int deltaFor(Txn t, String placeId) {
    var d = 0;
    if (t.placeId == placeId) {
      if (isOut(t.type)) {
        d -= t.amount;
      } else {
        d += t.amount; // add, repay
      }
    }
    if (t.type == tTransfer && t.toPlaceId == placeId) d += t.amount;
    return d;
  }

  int get totalBalance =>
      places.fold(0, (s, p) => s + balanceOf(p.id));

  /// الرصيد بعد العملية دي (لو اتسجلت/اتعدلت) — للتحذير من السالب
  int balanceAfter(Txn t, String placeId, {String? replacingId}) =>
      balanceOf(placeId, excludeTxnId: replacingId) + deltaFor(t, placeId);

  /// الأماكن اللي هتبقى بالسالب بعد العملية دي (تحذير بس، مش منع)
  List<String> negativeWarnings(Txn t, {String? replacingId, bool hideAmounts = false}) {
    final out = <String>[];
    final ids = {t.placeId, if (t.type == tTransfer) t.toPlaceId}..remove('');
    for (final id in ids) {
      if (deltaFor(t, id) >= 0) continue;
      final after = balanceAfter(t, id, replacingId: replacingId);
      if (after < 0) out.add(hideAmounts ? '${placeName(id)} هيبقى بالسالب' : '${placeName(id)} هيبقى ${egp(after)}');
    }
    return out;
  }

  // ---------- العمليات ----------
  /// تسجيل أو تعديل (نفس الـ id = تعديل)
  void upsert(Txn t) {
    final i = txns.indexWhere((e) => e.id == t.id);
    if (i >= 0) {
      txns[i] = t;
    } else {
      txns.add(t);
    }
    if (t.placeId.isNotEmpty) {
      if (isOut(t.type)) {
        lastPlaceId = t.placeId;
      } else {
        lastInPlaceId = t.placeId;
      }
    }
  }

  bool removeTxn(String id) {
    final n = txns.length;
    txns.removeWhere((e) => e.id == id);
    return txns.length != n;
  }

  List<Txn> monthTxns(String mk) =>
      txns.where((t) => inMonth(t.date, mk)).toList()
        ..sort((a, b) {
          final c = b.date.compareTo(a.date);
          return c != 0 ? c : b.createdAt.compareTo(a.createdAt);
        });

  // ---------- السلف ----------
  int advanceRemaining(String personId) {
    var r = 0;
    for (final t in txns) {
      if (t.personId != personId) continue;
      if (t.type == tAdvance) r += t.amount;
      if (t.type == tRepay) r -= t.amount;
    }
    return r;
  }

  /// كل الناس اللي عليهم أو كان عليهم سلف
  List<Person> get advancePeople {
    final ids = txns
        .where((t) => t.type == tAdvance || t.type == tRepay)
        .map((t) => t.personId)
        .toSet();
    return people.where((p) => ids.contains(p.id)).toList();
  }

  int get totalAdvancesOut =>
      advancePeople.fold(0, (s, p) => s + max(0, advanceRemaining(p.id)));

  // ---------- الفواتير ----------
  Txn? billPayment(String billId, String mk) {
    for (final t in txns) {
      if ((t.type == tBill || t.type == tTrustPay) && t.billId == billId && t.billMonth == mk) return t;
    }
    return null;
  }

  /// دفع فاتورة شهر: بيعمل مصروف «فاتورة» من المكان المختار
  Txn payBill(Bill b, String mk,
      {required int amount, required String placeId, String? date, String note = ''}) {
    final old = billPayment(b.id, mk);
    final t = Txn(
      id: old?.id ?? newId('tx'),
      type: tBill,
      amount: amount,
      date: date ?? isoDate(DateTime.now()),
      placeId: placeId,
      group: kGroupHome,
      category: b.name,
      billId: b.id,
      billMonth: mk,
      note: note,
    );
    upsert(t);
    return t;
  }

  /// فواتير الشهر اللي لسه متدفعتش ومعادها قرب (خلال [days] أيام) أو عدّى
  List<Bill> dueBills(String mk, DateTime today, {int days = 3}) {
    final out = <Bill>[];
    for (final b in bills.where((b) => b.active)) {
      if (billPayment(b.id, mk) != null) continue;
      final due = b.dueIn(mk);
      final diff = due.difference(DateTime(today.year, today.month, today.day)).inDays;
      if (diff <= days) out.add(b);
    }
    return out;
  }

  // ==================== v9 ====================

  // ---------- (A) التحويل جوه النسخة العادية ----------
  /// التحويلات اللي التليفون التاني عملها لي وموجودة جوه نسخته (snapshot أو الشهور).
  /// بترجع نفس شكل ملف التحويل، ومن غير اللي اتسجل قبل كده (بالرقم) أو اللي قلت «تجاهله».
  /// من أول الشهر اللي فات بس (عشان التحويلات القديمة اللي اتسجلت بالطريقة القديمة ماتطلعش).
  List<Map<String, dynamic>> transfersFromCopy(Map j, {DateTime? today}) {
    final pid = '${j['phoneId'] ?? ''}';
    if (pid.isEmpty || pid == phoneId) return const [];
    final name = cleanLabel('${j['phoneName'] ?? ''}');
    final from = isoDate(monthFirst(addMonths(monthKeyOf(today ?? DateTime.now()), -1)));
    final lists = <List>[];
    if (j['snapshot'] is Map && (j['snapshot'] as Map)['txns'] is List) lists.add((j['snapshot'] as Map)['txns'] as List);
    if (j['data'] is Map && (j['data'] as Map)['txns'] is List) lists.add((j['data'] as Map)['txns'] as List);
    if (j['months'] is List) {
      for (final m in (j['months'] as List).whereType<Map>()) {
        if (m['txns'] is List) lists.add(m['txns'] as List);
      }
    }
    if (j['txns'] is List) lists.add(j['txns'] as List);
    final out = <String, Map<String, dynamic>>{};
    for (final l in lists) {
      for (final t in l.whereType<Map>()) {
        if (t['type'] != tToPhone) continue;
        final id = '${t['id'] ?? ''}';
        final amt = (t['amount'] as num?)?.toInt() ?? 0;
        final date = '${t['date'] ?? ''}';
        if (id.isEmpty || amt <= 0 || !RegExp(r'^\d{4}-\d{2}-\d{2}$').hasMatch(date)) continue;
        if (date.compareTo(from) < 0) continue;
        if (hasReceivedTransfer(id) || trIgnored.contains(id) || out.containsKey(id)) continue;
        out[id] = {
          'app': kAppName,
          'type': 'transfer',
          'format': 1,
          'id': id,
          'amount': amt,
          'date': date,
          'note': '${t['note'] ?? ''}',
          'fromPhoneId': pid,
          'fromPhoneName': name.isEmpty ? otherName : name,
          'createdAt': '${t['createdAt'] ?? ''}',
          'viaCopy': true,
        };
      }
    }
    return out.values.toList();
  }

  /// التحويلات اللي لسه مستنية من النسخ اللي اتحفظت عندي قبل كده
  List<Map<String, dynamic>> pendingCopyTransfers({DateTime? today}) {
    final out = <Map<String, dynamic>>[];
    peers.forEach((pid, v) {
      if (v['data'] is Map) {
        out.addAll(transfersFromCopy({'phoneId': pid, 'phoneName': v['name'], 'data': v['data']}, today: today));
      }
    });
    return out;
  }

  /// (A3) «إضافة رصيد» بإيدك من «من التليفون التاني» بنفس المبلغ وفي يوم قريب (±3 أيام) — ولسه مش متربطة
  Txn? manualMatchFor(Map j) {
    final amt = (j['amount'] as num?)?.toInt() ?? 0;
    final date = DateTime.tryParse('${j['date'] ?? ''}');
    if (amt <= 0 || date == null) return null;
    Txn? best;
    var bestDiff = 99;
    for (final t in txns) {
      if (t.type != tAdd || t.refId.isNotEmpty || t.amount != amt || !isPhoneSource(t.note)) continue;
      final dd = (parseIso(t.date).difference(date).inHours / 24).round().abs();
      if (dd <= 3 && dd < bestDiff) {
        best = t;
        bestDiff = dd;
      }
    }
    return best;
  }

  /// «آه ده هو»: بنربط الإضافة اللي بإيدك بالتحويل (فمايتسجلش مرتين)
  void linkManualTransfer(Txn t, Map j) {
    t.refId = '${j['id']}';
    learnPeer(j['fromPhoneName']);
  }

  /// تحويلات قلت عليها «تجاهله» (على التليفون ده بس)
  List<String> trIgnored = [];

  // ---------- (B) الميزانية ----------
  List<BudgetState> budgetStates(String mk) {
    final by = combinedSummary(mk).byCategory;
    final out = <BudgetState>[];
    budgets.forEach((k, v) {
      if (v > 0) out.add(BudgetState(k, v, by[k] ?? 0));
    });
    out.sort((a, b) => b.pct.compareTo(a.pct));
    return out;
  }

  /// البنود اللي عدّت 80% أو 100% لأول مرة الشهر ده (وبتتعلّم إنها اتنبهت)
  List<BudgetState> budgetCrossings(String mk) {
    final out = <BudgetState>[];
    for (final b in budgetStates(mk)) {
      final k = '$mk|${b.key}';
      if (b.level > 0 && b.level > (budgetSent[k] ?? 0)) {
        budgetSent[k] = b.level;
        out.add(b);
      }
    }
    return out;
  }

  /// كل البنود اللي ينفع يتعملها ميزانية
  List<String> budgetKeys() {
    final s = <String>{};
    for (final g in kGroups) {
      for (final c in categories[g] ?? const <String>[]) {
        s.add('$g • $c');
      }
    }
    for (final b in bills.where((b) => b.ownerId.isEmpty)) {
      s.add('فواتير • ${b.name}');
    }
    s.addAll(budgets.keys);
    return s.toList();
  }

  // ---------- (D) المتكرر ----------
  bool recurringDone(Recurring r, String mk) =>
      recurDone['${r.id}|$mk'] != null || txns.any((t) => t.refId == r.refFor(mk));

  /// اللي جه يومه الشهر ده ولسه ماوافقتش عليه (ولا قلت «مش الشهر ده»)
  List<Recurring> recurringDue(DateTime today) {
    final mk = monthKeyOf(today);
    final t0 = DateTime(today.year, today.month, today.day);
    return recurring
        .where((r) => r.active && !dayIn(mk, r.day).isAfter(t0) && !recurringDone(r, mk))
        .toList()
      ..sort((a, b) => a.day.compareTo(b.day));
  }

  /// عملية جاهزة للمراجعة (مش بتتسجل غير لما تدوس «سجّل»)
  Txn recurringDraft(Recurring r, DateTime today) => Txn(
        id: newId('tx'),
        type: r.type,
        amount: r.amount,
        date: isoDate(today),
        placeId: placeById(r.placeId) != null ? r.placeId : '',
        group: r.group,
        category: r.category.isEmpty ? r.name : r.category,
        personId: r.personId,
        note: r.note,
        refId: r.refFor(monthKeyOf(today)),
      );

  // ---------- (F) التحويش ----------
  int goalSaved(String goalId) {
    var s = 0;
    for (final t in txns) {
      if (t.refId != goalId) continue;
      if (t.type == tSave) s += t.amount;
      if (t.type == tUnsave) s -= t.amount;
    }
    return s;
  }

  Goal? goalById(String id) => goals.where((g) => g.id == id).firstOrNull;
  Jamiya? jamiyaById(String id) => jamiyas.where((g) => g.id == id).firstOrNull;
  Debt? debtById(String id) => debts.where((g) => g.id == id).firstOrNull;

  // ---------- (F) الجمعية ----------
  Txn? jamPayment(String jamId, String mk) =>
      txns.where((t) => t.type == tJamPay && t.refId == jamId && t.billMonth == mk).firstOrNull;
  int jamPaidCount(String jamId) => txns.where((t) => t.type == tJamPay && t.refId == jamId).map((t) => t.billMonth).toSet().length;
  Txn? jamPayout(String jamId) => txns.where((t) => t.type == tJamGet && t.refId == jamId).firstOrNull;

  // ---------- (G) الأقساط والديون عليا ----------
  int debtPaid(String debtId) =>
      txns.where((t) => t.type == tExpense && t.billId == debtId).fold(0, (s, t) => s + t.amount);
  int debtRemaining(Debt x) => max(0, x.total - debtPaid(x.id));
  int debtMonthsLeft(Debt x) {
    final r = debtRemaining(x);
    if (r <= 0) return 0;
    if (x.installment <= 0) return 1;
    return (r + x.installment - 1) ~/ x.installment;
  }

  Txn? debtPayment(String debtId, String mk) =>
      txns.where((t) => t.type == tExpense && t.billId == debtId && t.billMonth == mk).firstOrNull;

  /// قسط الشهر ده مستحق؟ (شغال + لسه في باقي + الشهر بعد البداية + لسه ماتدفعش)
  bool debtDueIn(Debt x, String mk) =>
      x.active && debtRemaining(x) > 0 && monthsBetween(x.startMonth, mk) >= 0 && debtPayment(x.id, mk) == null;

  Txn debtDraft(Debt x, String mk) => Txn(
        id: newId('tx'),
        type: tExpense,
        amount: min(x.installment > 0 ? x.installment : debtRemaining(x), debtRemaining(x)),
        date: isoDate(DateTime.now()),
        placeId: '',
        group: kGroupPersonal,
        category: kInstCategory,
        billId: x.id,
        billMonth: mk,
        note: x.name,
      );

  // ---------- (J) فلوس أمانة / فواتير لغيري ----------
  bool isTrustPerson(String pid) => trustPeople.contains(pid);
  List<Person> get trustPersons =>
      [for (final id in trustPeople) if (personById(id) != null) personById(id)!];

  /// اسم من القايمة أو اسم جديد (بيتحفظ كاختيار) ← يبقى من ناس الأمانة
  Person? addTrustPerson(String name) {
    final p = findOrAddPerson(name, family: true);
    if (p == null) return null;
    if (!trustPeople.contains(p.id)) trustPeople.add(p.id);
    return p;
  }

  static int trustDelta(Txn t) {
    switch (t.type) {
      case tTrustIn:
        return t.amount;
      case tTrustPay:
      case tTrustBack:
        return -t.amount;
    }
    return 0;
  }

  /// رصيد أمانة الشخص (كل الأوقات): موجب = معايا من فلوسه • سالب = «ليا عنده»
  int trustBalance(String pid, {String? upTo, String? excludeTxnId}) {
    var b = 0;
    for (final t in txns) {
      if (t.personId != pid) continue;
      if (excludeTxnId != null && t.id == excludeTxnId) continue;
      if (upTo != null && t.date.compareTo(upTo) > 0) continue;
      b += trustDelta(t);
    }
    return b;
  }

  /// الشهر: اللي اترحّل من قبل + استلمت + دفعت + رجّعت. «ليا عنده» بيترحّل لوحده.
  TrustMonth trustMonth(String pid, String mk) {
    final before = isoDate(monthFirst(mk).subtract(const Duration(days: 1)));
    var rec = 0, paid = 0, back = 0;
    for (final t in txns) {
      if (t.personId != pid || !inMonth(t.date, mk)) continue;
      if (t.type == tTrustIn) rec += t.amount;
      if (t.type == tTrustPay) paid += t.amount;
      if (t.type == tTrustBack) back += t.amount;
    }
    return TrustMonth(trustBalance(pid, upTo: before), rec, paid, back);
  }

  /// فلوس جاية من الشخص: الأول بتغطي اللي ليا عنده، والباقي رصيد
  ({int covers, int rest}) trustInSplit(String pid, int amount, {String? excludeTxnId}) {
    final owes = max(0, -trustBalance(pid, excludeTxnId: excludeTxnId));
    final c = min(owes, amount);
    return (covers: c, rest: amount - c);
  }

  List<Bill> trustBills(String pid) =>
      bills.where((b) => b.active && b.ownerId == pid).toList()..sort((a, b) => a.dueDay.compareTo(b.dueDay));
  List<Bill> trustBillsLeft(String pid, String mk) => trustBills(pid).where((b) => billPayment(b.id, mk) == null).toList();
  List<Txn> trustTxns(String pid, String mk) =>
      monthTxns(mk).where((t) => t.personId == pid && trustDelta(t) != 0).toList();

  /// شهر خلص وفاضل معايا من فلوسه ولسه ماقررتش (ترحّله ولا ترجّعه)
  bool trustNeedsEndChoice(String pid, String mk, DateTime today) =>
      monthsBetween(mk, monthKeyOf(today)) > 0 && trustMonth(pid, mk).remaining > 0 && trustEnd['$pid|$mk'] == null;

  // ---------- (C) التنبيهات ----------
  /// كل التنبيهات اللي المفروض تتجدول (يوم قبل الساعة 8 بالليل + يوم الاستحقاق الساعة 10 الصبح)
  List<ReminderItem> reminderPlan(DateTime now) {
    final out = <ReminderItem>[];
    final t0 = DateTime(now.year, now.month, now.day);
    void add(String key, DateTime due, String what) {
      final before = DateTime(due.year, due.month, due.day - 1, 20);
      final on = DateTime(due.year, due.month, due.day, 10);
      if (before.isAfter(now)) out.add(ReminderItem(stableId('$key|b'), before, 'بكرة: $what', 'A2R Money — متنساش'));
      if (on.isAfter(now)) out.add(ReminderItem(stableId('$key|o'), on, 'النهارده: $what', 'A2R Money — متنساش'));
    }

    final cur = monthKeyOf(now);
    for (final mk in [cur, addMonths(cur, 1)]) {
      for (final b in bills.where((b) => b.active)) {
        if (billPayment(b.id, mk) != null) continue;
        final due = b.dueIn(mk);
        if (due.isBefore(t0)) continue;
        final who = b.ownerId.isEmpty ? '' : ' (${personName(b.ownerId)})';
        add('bill|${b.id}|$mk', due, 'فاتورة ${b.name}$who${b.usual > 0 ? ' ${egp(b.usual)}' : ''}');
      }
      for (final x in debts) {
        if (!debtDueIn(x, mk)) continue;
        final due = dayIn(mk, x.dueDay);
        if (due.isBefore(t0)) continue;
        add('debt|${x.id}|$mk', due, 'قسط ${x.name}${x.installment > 0 ? ' ${egp(x.installment)}' : ''}');
      }
      for (final x in jamiyas) {
        if (!x.active || !x.covers(mk) || jamPayment(x.id, mk) != null) continue;
        final due = dayIn(mk, x.payDay);
        if (due.isBefore(t0)) continue;
        add('jam|${x.id}|$mk', due, 'قسط جمعية ${x.name} ${egp(x.installment)}');
      }
      for (final r in recurring.where((r) => r.active)) {
        if (recurringDone(r, mk)) continue;
        final due = dayIn(mk, r.day);
        final on = DateTime(due.year, due.month, due.day, 10);
        if (on.isAfter(now)) {
          out.add(ReminderItem(stableId('rec|${r.id}|$mk'), on, 'مستني موافقتك: ${r.name}', 'افتح A2R Money ووافق عشان يتسجل'));
        }
      }
    }
    out.sort((a, b) => a.when.compareTo(b.when));
    return out.take(60).toList();
  }

  // ---------- الملخص ----------
  MonthSummary ownSummary(String mk) =>
      summarize(txns, mk, personName: personName, placeName: placeName);

  MonthSummary importedSummary(ImportedMonth m) => summarize(m.txns, m.month,
      personName: (id) => m.personNames[id] ?? (id.isEmpty ? '' : 'شخص'),
      placeName: (id) => m.placeNames[id] ?? 'مكان');

  List<ImportedMonth> importedFor(String mk) =>
      imported.values.where((m) => m.month == mk).toList()
        ..sort((a, b) => a.phoneName.compareTo(b.phoneName));

  MonthSummary combinedSummary(String mk) {
    final s = ownSummary(mk);
    for (final m in importedFor(mk)) {
      s.addAll(importedSummary(m));
    }
    return s;
  }

  /// أول مرة: مفيش أرصدة ولا عمليات ← «ابدأ بأرصدتك»
  // ---------- v12: فلوس المشتريات النهارده ----------
  /// المبلغ اللي واخده للمشتريات النهارده (0 = مش متحدد)
  int get shopToday => shopDate == isoDate(DateTime.now()) ? shopAmount : 0;
  void setShopToday(int v) {
    shopDate = v > 0 ? isoDate(DateTime.now()) : '';
    shopAmount = v > 0 ? v : 0;
  }

  /// مصروفات النهارده (المصروفات بس) — [excludeTxnId] = العملية اللي بتتعدل
  int spentToday({String? excludeTxnId}) {
    final today = isoDate(DateTime.now());
    var sum = 0;
    for (final t in txns) {
      if (t.type != tExpense || t.date != today) continue;
      if (excludeTxnId != null && t.id == excludeTxnId) continue;
      sum += t.amount;
    }
    return sum;
  }

  bool get isEmptyStart => txns.isEmpty && places.every((p) => p.opening == 0);

  /// أرصدة البداية لكل الأماكن مرة واحدة (null = سيبه زي ما هو)
  void setOpenings(Map<String, int?> byPlaceId) {
    byPlaceId.forEach((id, v) {
      final p = placeById(id);
      if (p != null && v != null) p.opening = v;
    });
  }

  // ---------- تحويل للتليفون التاني ----------
  /// ملف التحويل (صغير) اللي بيتبعت للتليفون التاني
  Map<String, dynamic> transferPayload(Txn t) => {
        'app': kAppName,
        'type': 'transfer',
        'format': 1,
        'id': t.id,
        'amount': t.amount,
        'date': t.date,
        'note': t.note,
        'fromPhoneId': phoneId,
        'fromPhoneName': badgeName,
        'toPhoneName': peerName,
        'createdAt': t.createdAt,
      };

  /// v9: كمان «إضافة رصيد» بإيدك اللي اتربطت بالتحويل («ده نفس اللي سجلته بإيدك؟» ← آه)
  bool hasReceivedTransfer(String transferId) =>
      transferId.isNotEmpty && txns.any((t) => (t.type == tFromPhone || t.type == tAdd) && t.refId == transferId);

  /// استلام ملف تحويل: بيعمل «استلام» في المكان المختار. نفس الملف مرتين = مرفوض. (الاتجاهين)
  TransferResult importTransferJson(dynamic raw, String placeId) {
    if (raw is! Map) return const TransferResult(false, 'الملف ده مش ملف تحويل من A2R Money');
    final j = Map<String, dynamic>.from(raw);
    if (j['app'] != kAppName || j['type'] != 'transfer') {
      return const TransferResult(false, 'الملف ده مش ملف تحويل من A2R Money');
    }
    final id = '${j['id'] ?? ''}';
    final amt = (j['amount'] as num?)?.toInt() ?? 0;
    final date = '${j['date'] ?? ''}';
    if (id.isEmpty || amt <= 0 || !RegExp(r'^\d{4}-\d{2}-\d{2}$').hasMatch(date)) {
      return const TransferResult(false, 'ملف التحويل ناقص أو بايظ');
    }
    if ('${j['fromPhoneId'] ?? ''}' == phoneId) {
      return const TransferResult(false, 'التحويل ده طالع من التليفون ده نفسه — افتحه على التليفون التاني');
    }
    if (hasReceivedTransfer(id)) return const TransferResult(false, 'التحويل ده اتسجل قبل كده');
    if (placeById(placeId) == null) return const TransferResult(false, 'اختار المكان اللي الفلوس هتدخله');
    final note = '${j['note'] ?? ''}'.trim();
    final t = Txn(
      id: newId('tx'),
      type: tFromPhone,
      amount: amt,
      date: date,
      placeId: placeId,
      note: note,
      refId: id,
    );
    upsert(t);
    learnPeer(j['fromPhoneName']);
    return TransferResult(true, 'اتسجل ${balanceGuard.text(amt)} من «${j['fromPhoneName'] ?? otherName}» في ${placeName(placeId)}', txn: t);
  }

  /// مقارنة التحويلات في شهر (الاتجاهين): اللي حوّلته ← اللي التاني استلمه، واللي التاني حوّله ← اللي انا استلمته
  ({int sent, int received, int otherSent, int ownReceived, bool hasOther}) transferCheck(String mk) {
    final own = ownSummary(mk);
    var rec = 0, os = 0;
    final others = importedFor(mk);
    for (final m in others) {
      final x = importedSummary(m);
      rec += x.fromPhone;
      os += x.toPhone;
    }
    return (sent: own.toPhone, received: rec, otherSent: os, ownReceived: own.fromPhone, hasOther: others.isNotEmpty);
  }

  // ---------- ملف القوائم (الأسرة، البنود، الفواتير…) — من غير أي فلوس ----------
  /// القوائم بس: أسماء الناس، البنود، الفواتير (كقالب)، المصادر، الأسباب، أسماء الأماكن.
  /// مفيش فيه: عمليات، أرصدة، رصيد بداية، سلف، دور التليفون.
  Map<String, dynamic> exportLists() => {
        'app': kAppName,
        'type': 'lists',
        'format': 1,
        'phoneId': phoneId,
        'phoneName': badgeName,
        'exportedAt': DateTime.now().toIso8601String(),
        'people': [
          for (final p in people) {'name': p.name, 'family': p.family, 'child': p.child}
        ],
        'categories': {for (final e in categories.entries) e.key: List<String>.from(e.value)},
        'bills': [
          for (final b in bills)
            {'name': b.name, 'kind': b.kind, 'dueDay': b.dueDay, 'usual': b.usual, 'active': b.active}
        ],
        'billNames': List<String>.from(billNames),
        'sources': List<String>.from(sources),
        'reasons': List<String>.from(reasons),
        'itemNames': List<String>.from(itemNames),
        'places': [
          for (final p in places.where((p) => !p.archived)) {'name': p.name, 'kind': p.kind}
        ],
      };

  /// دمج ملف قوائم: بيضيف الناقص بس (نفس مطابقة الأسماء: همزات/ة-ه/ى-ي/مسافات)،
  /// عمره ما بيمسح أو يغيّر اسم موجود، ومش بيلمس الأرصدة ولا العمليات.
  /// [apply] = false ← حساب بس (للمعاينة) من غير أي تغيير.
  ListsResult mergeListsJson(dynamic raw, {bool addPlaces = true, bool apply = true}) {
    if (raw is! Map) return const ListsResult(false, 'الملف ده مش ملف قوائم من A2R Money');
    final j = Map<String, dynamic>.from(raw);
    if (j['app'] != kAppName || j['type'] != 'lists') {
      return const ListsResult(false, 'الملف ده مش ملف قوائم من A2R Money');
    }
    final pid = '${j['phoneId'] ?? ''}';
    if (pid.isEmpty) return const ListsResult(false, 'ملف القوائم ناقص أو بايظ');
    if (pid == phoneId) {
      return const ListsResult(false, 'الملف ده طالع من التليفون ده نفسه — افتحه على التليفون التاني');
    }
    // المعاينة بتشتغل على نسخة، عشان الحساب يبقى هو هو اللي هيحصل فعلاً
    final t = apply ? this : MoneyData.fromJson(jsonDecode(jsonEncode(toJson())) as Map<String, dynamic>);
    const cap = 1000;
    List<Map<String, dynamic>> maps(String k) => ((j[k] is List) ? j[k] as List : const [])
        .whereType<Map>()
        .take(cap)
        .map((e) => Map<String, dynamic>.from(e))
        .toList();
    List<String> strs(dynamic v) =>
        ((v is List) ? v : const []).take(cap).map((e) => cleanLabel('$e')).where((e) => e.isNotEmpty && e.length <= 80).toList();
    int addAll(List<String> target, List<String> items) {
      var n = 0;
      for (final x in items) {
        final before = target.length;
        addChoice(target, x);
        if (target.length > before) n++;
      }
      return n;
    }

    var nPeople = 0, nCats = 0, nBills = 0, nPlaces = 0, nOther = 0;
    for (final m in maps('people')) {
      final name = cleanLabel('${m['name'] ?? ''}');
      if (name.isEmpty || name.length > 80) continue;
      if (t.people.any((p) => sameLabel(p.name, name))) continue;
      t.people.add(Person(id: newId('pe'), name: name, family: m['family'] != false, child: m['child'] == true));
      nPeople++;
    }
    if (j['categories'] is Map) {
      (j['categories'] as Map).forEach((k, v) {
        final g = cleanLabel('$k');
        if (g.isEmpty || g.length > 40) return;
        nCats += addAll(t.categories.putIfAbsent(g, () => []), strs(v));
      });
    }
    for (final m in maps('bills')) {
      final name = cleanLabel('${m['name'] ?? ''}');
      if (name.isEmpty || name.length > 80) continue;
      t.addBillName(name);
      if (t.bills.any((b) => sameLabel(b.name, name))) continue;
      final kind = cleanLabel('${m['kind'] ?? ''}');
      t.bills.add(Bill(
        id: newId('bi'),
        name: name,
        kind: kind.isEmpty ? 'بيت' : kind,
        dueDay: ((m['dueDay'] as num?)?.toInt() ?? 1).clamp(1, 31),
        usual: max(0, (m['usual'] as num?)?.toInt() ?? 0),
        active: m['active'] != false,
      ));
      nBills++;
    }
    nOther += addAll(t.billNames, strs(j['billNames']));
    nOther += addAll(t.sources, strs(j['sources']));
    nOther += addAll(t.reasons, strs(j['reasons']));
    nOther += addAll(t.itemNames, strs(j['itemNames']));
    final missingPlaces = <Map<String, dynamic>>[];
    for (final m in maps('places')) {
      final name = cleanLabel('${m['name'] ?? ''}');
      if (name.isEmpty || name.length > 60) continue;
      if (t.places.any((p) => sameLabel(p.name, name))) continue;
      if (missingPlaces.any((x) => sameLabel('${x['name']}', name))) continue;
      missingPlaces.add({'name': name, 'kind': m['kind']});
    }
    if (addPlaces) {
      for (final m in missingPlaces) {
        final k = '${m['kind'] ?? ''}';
        t.places.add(Place(
            id: newId('pl'),
            name: '${m['name']}',
            kind: const [kPlaceCash, kPlaceBank, kPlaceWallet, kPlaceOther].contains(k) ? k : kPlaceOther));
        nPlaces++;
      }
    }
    return ListsResult(true, '',
        people: nPeople,
        categories: nCats,
        bills: nBills,
        places: nPlaces,
        missingPlaces: missingPlaces.length,
        other: nOther,
        fromName: '${j['phoneName'] ?? 'التليفون التاني'}');
  }

  // ---------- نسخة كاملة (أي وقت، من أي تليفون للتاني) ----------
  /// شهور التليفون ده اللي فيها عمليات
  List<String> ownMonths() {
    final m = <String>{for (final t in txns) if (t.date.length >= 7) t.date.substring(0, 7)};
    return m.toList()..sort();
  }

  /// نسختي: عملياتي (شهر واحد أو كل الشهور) + القوايم. مفيش فيها أي حاجة جاتلي من تليفون تاني.
  Map<String, dynamic> exportCopy({String? month}) {
    final months = month == null ? ownMonths() : [month];
    return {
      'app': kAppName,
      'type': 'copy',
      'format': 1,
      'phoneId': phoneId,
      'phoneName': badgeName,
      'exportedAt': DateTime.now().toIso8601String(),
      'scope': month ?? 'all',
      'months': [for (final mk in months) exportMonth(mk)],
      'lists': exportLists(),
      // v4: صورة كاملة عشان التليفون التاني يقدر يتفرج على أرصدتك وعملياتك
      'snapshot': snapshotJson(),
      // v6: مصروفات سجّلتها للتليفون التاني (بتتبعت لحد ما يأكد إنها وصلت؛ هو بيمنع التكرار)
      if (outbox.isNotEmpty) 'forPeers': [for (final e in outbox.entries) {'id': e.key, 'to': e.value['to'], 'txn': e.value['txn']}],
    };
  }

  /// آخر نسخة استلمتها من تليفون (عشان «تحديث» يعرف لو في أحدث)
  String lastCopyAt(String fromPhoneId) {
    var best = '';
    for (final m in imported.values) {
      if (m.phoneId == fromPhoneId && m.exportedAt.compareTo(best) > 0) best = m.exportedAt;
    }
    final c = copySeen[fromPhoneId] ?? '';
    return c.compareTo(best) > 0 ? c : best;
  }

  /// استلام نسخة: بتبدّل اللي جه قبل كده من نفس التليفون (نفس الشهر — أو كل الشهور لو النسخة كاملة).
  /// أرصدة وعمليات التليفون ده مابتتلمسش. القوايم بيتضاف الناقص منها بس (من غير أماكن).
  CopyResult importCopyJson(dynamic raw) {
    if (raw is! Map) return const CopyResult(false, 'الملف ده مش نسخة من A2R Money');
    final j = Map<String, dynamic>.from(raw);
    if (j['app'] != kAppName) return const CopyResult(false, 'الملف ده مش نسخة من A2R Money');
    if (j['type'] == 'month') {
      final r = importMonthJson(j);
      return CopyResult(r.ok, r.message, months: r.ok ? 1 : 0, fromName: r.month?.phoneName ?? '', exportedAt: r.month?.exportedAt ?? '');
    }
    if (j['type'] != 'copy') return const CopyResult(false, 'الملف ده مش نسخة من A2R Money');
    final pid = '${j['phoneId'] ?? ''}';
    if (pid.isEmpty) return const CopyResult(false, 'النسخة ناقصة أو بايظة');
    if (pid == phoneId) return const CopyResult(false, 'النسخة دي طالعة من التليفون ده نفسه — افتحها على التليفون التاني');
    final name = cleanLabel('${j['phoneName'] ?? ''}');
    final at = '${j['exportedAt'] ?? ''}';
    final scope = '${j['scope'] ?? 'all'}';
    final ms = ((j['months'] is List) ? j['months'] as List : const []).whereType<Map>().toList();
    final good = <Map<String, dynamic>>[];
    for (final m in ms) {
      final mm = Map<String, dynamic>.from(m);
      if ('${mm['phoneId']}' != pid || !RegExp(r'^\d{4}-\d{2}$').hasMatch('${mm['month']}')) continue;
      good.add({...mm, 'app': kAppName, 'type': 'month', 'exportedAt': at, 'phoneName': name.isEmpty ? mm['phoneName'] : name});
    }
    if (scope == 'all') {
      // نسخة كاملة: اللي كان جاي من التليفون ده ومش موجود فيها يتشال (اتمسح عنده)
      imported.removeWhere((k, v) => v.phoneId == pid);
    }
    var n = 0;
    for (final mm in good) {
      if (importMonthJson(mm).ok) n++;
    }
    var listsAdded = 0;
    if (j['lists'] is Map) {
      final lr = mergeListsJson(j['lists'], addPlaces: false);
      if (lr.ok) listsAdded = lr.total;
    }
    if (j['snapshot'] is Map && '${(j['snapshot'] as Map)['phoneId']}' == pid) {
      final old = '${peers[pid]?['at'] ?? ''}';
      if (old.isEmpty || at.compareTo(old) >= 0) {
        peers[pid] = {'name': name, 'at': at, 'data': Map<String, dynamic>.from(j['snapshot'] as Map)};
      }
    }
    copySeen[pid] = at;
    learnPeer(name);
    final who = name.isEmpty ? otherName : name;
    // v6: المصروفات اللي التليفون التاني سجّلها لي ← تتسجل عندي مرة واحدة بس
    final got = importPeerEntries(j['forPeers'], pid, who);
    // v6: اللي انا سجّلته له ووصله ← خلاص مش «لسه ماوصلتش»
    final confirmed = confirmPeerEntries(j['snapshot'], pid);
    return CopyResult(
        true,
        'اتحدث من «$who» — $n شهر${listsAdded > 0 ? ' • اتضاف $listsAdded من القوايم' : ''}'
        '${got > 0 ? ' • اتسجل $got مصروف سجّلهم $who' : ''}${confirmed > 0 ? ' • $confirmed مصروف سجّلتهم وصلوا' : ''}',
        months: n,
        listsAdded: listsAdded,
        fromName: who,
        exportedAt: at,
        entries: got,
        confirmed: confirmed);
  }

  /// v6: استيراد المصروفات اللي اتسجلت لي من تليفون تاني. التكرار ممنوع برقم العملية (حتى بعد ما أمسحها أو أرجّع نسخة احتياطية).
  int importPeerEntries(dynamic raw, String fromPid, String fromName) {
    if (raw is! List) return 0;
    var n = 0;
    for (final e in raw.whereType<Map>()) {
      if ('${e['to'] ?? ''}' != phoneId || e['txn'] is! Map) continue;
      final Txn t;
      try {
        t = Txn.fromJson(Map<String, dynamic>.from(e['txn'] as Map));
      } catch (_) {
        continue;
      }
      if (t.id.isEmpty || t.id == 'null' || '${e['id'] ?? t.id}' != t.id) continue;
      if (peerSeen.contains(t.id) || txns.any((x) => x.id == t.id)) continue;
      if (t.type != tExpense || t.amount <= 0 || !RegExp(r'^\d{4}-\d{2}-\d{2}$').hasMatch(t.date)) continue;
      if (t.authorId != fromPid) continue;
      final pl = placeById(t.placeId);
      if (pl == null) {
        final fb = activePlaces.isNotEmpty ? activePlaces.first : (places.isNotEmpty ? places.first : null);
        if (fb == null) continue;
        t.note = [t.note, '(المكان اللي اتختار اتمسح — اتسجلت على ${fb.name})'].where((x) => x.isNotEmpty).join(' ');
        t.placeId = fb.id;
      }
      if (t.personId.isNotEmpty && personById(t.personId) == null) t.personId = '';
      if (t.authorName.isEmpty) t.authorName = fromName;
      t.pending = false;
      if (t.category.isNotEmpty) t.category = addCategory(t.group, t.category);
      learnItems(t);
      txns.add(t); // مش upsert: عشان مايغيرش «آخر مكان» عندي
      peerSeen.add(t.id);
      n++;
    }
    return n;
  }

  /// v6: اللي سجّلته لتليفون تاني وظهر في نسخته (أو في قايمة اللي وصله) ← يتشال من «لسه ماوصلتش»
  int confirmPeerEntries(dynamic snap, String pid) {
    if (snap is! Map || outbox.isEmpty) return 0;
    final ids = <String>{};
    if (snap['txns'] is List) {
      for (final t in (snap['txns'] as List).whereType<Map>()) {
        ids.add('${t['id']}');
      }
    }
    if (snap['gotEntries'] is List) {
      for (final x in snap['gotEntries'] as List) {
        ids.add('$x');
      }
    }
    final before = outbox.length;
    outbox.removeWhere((k, v) => '${v['to']}' == pid && ids.contains(k));
    return before - outbox.length;
  }

  /// «تحديث»: من كل الملفات اللي في فولدر الاستلام بيختار الأحدث (بالوقت اللي جوه الملف، مش الاسم)
  SyncPlan planSync(List<Map<String, dynamic>> files) {
    DateTime? when(Map<String, dynamic> j) => DateTime.tryParse('${j['exportedAt'] ?? j['createdAt'] ?? ''}');
    final newestCopy = <String, Map<String, dynamic>>{}; // تليفون ← أحدث نسخة كاملة/شهر
    final newestMonth = <String, Map<String, dynamic>>{}; // تليفون|شهر ← أحدث ملف شهر قديم (v1/v2)
    final newestLists = <String, Map<String, dynamic>>{};
    final transfers = <String, Map<String, dynamic>>{};
    bool newer(Map<String, dynamic> a, Map<String, dynamic>? b) {
      if (b == null) return true;
      final wa = when(a), wb = when(b);
      if (wa == null) return false;
      if (wb == null) return true;
      return wa.isAfter(wb);
    }

    for (final j in files) {
      if (j['app'] != kAppName) continue;
      final t = '${j['type']}';
      if (t == 'transfer') {
        if ('${j['fromPhoneId']}' == phoneId) continue;
        final id = '${j['id'] ?? ''}';
        if (id.isEmpty || hasReceivedTransfer(id)) continue;
        transfers[id] = j;
        continue;
      }
      final pid = '${j['phoneId'] ?? ''}';
      if (pid.isEmpty || pid == phoneId || when(j) == null) continue;
      if (t == 'copy') {
        if (newer(j, newestCopy[pid])) newestCopy[pid] = j;
      } else if (t == 'month') {
        final k = '$pid|${j['month']}';
        if (newer(j, newestMonth[k])) newestMonth[k] = j;
      } else if (t == 'lists') {
        if (newer(j, newestLists[pid])) newestLists[pid] = j;
      }
    }
    final copies = <Map<String, dynamic>>[];
    newestCopy.forEach((pid, j) {
      final seen = DateTime.tryParse(lastCopyAt(pid));
      final w = when(j)!;
      if (seen == null || w.isAfter(seen)) copies.add(j);
    });
    final months = <Map<String, dynamic>>[];
    newestMonth.forEach((k, j) {
      final pid = '${j['phoneId']}';
      final w = when(j)!;
      // لو في نسخة كاملة أحدث منه هتغطيه
      final c = newestCopy[pid];
      if (c != null && !when(c)!.isBefore(w)) return;
      final old = imported[k];
      final seen = DateTime.tryParse(old?.exportedAt ?? '');
      final cs = DateTime.tryParse(copySeen[pid] ?? '');
      if ((seen == null || w.isAfter(seen)) && (cs == null || w.isAfter(cs))) months.add(j);
    });
    final lists = <Map<String, dynamic>>[];
    newestLists.forEach((pid, j) {
      if (mergeListsJson(j, apply: false, addPlaces: false).total > 0) lists.add(j);
    });
    // v9: التحويلات اللي جوه النسخ العادية (حتى لو الملف الصغير ماوصلش) — نفس الرقم = مرة واحدة بس
    for (final j in [...newestCopy.values, ...newestMonth.values]) {
      for (final x in transfersFromCopy(j)) {
        transfers.putIfAbsent('${x['id']}', () => x);
      }
    }
    for (final x in pendingCopyTransfers()) {
      transfers.putIfAbsent('${x['id']}', () => x);
    }
    transfers.removeWhere((id, _) => trIgnored.contains(id));
    final tr = transfers.values.toList()..sort((a, b) => '${a['date']}'.compareTo('${b['date']}'));
    return SyncPlan(copies: copies, months: months, lists: lists, transfers: tr);
  }

  // ---------- ملف الشهر (من التليفون التاني) ----------
  Map<String, dynamic> exportMonth(String mk) {
    final ts = monthTxns(mk);
    final last = isoDate(monthLast(mk));
    return {
      'app': kAppName,
      'type': 'month',
      'format': 1,
      'phoneId': phoneId,
      'phoneName': badgeName,
      'month': mk,
      'exportedAt': DateTime.now().toIso8601String(),
      'txns': ts.map((e) => e.toJson()..remove('photo')).toList(),
      'placeNames': {for (final p in places) p.id: p.name},
      'personNames': {for (final p in people) p.id: p.name},
      'billNames': {for (final b in bills) b.id: b.name},
      'endBalances': {for (final p in places) p.name: balanceOf(p.id, upTo: last)},
    };
  }

  /// استيراد ملف شهر: لو نفس التليفون ونفس الشهر اتضاف قبل كده ← بيتبدل (مفيش تكرار).
  /// مش بيلمس أرصدة التليفون ده خالص.
  ImportResult importMonthJson(dynamic raw) {
    if (raw is! Map) return const ImportResult(false, 'الملف ده مش ملف شهر من A2R Money');
    final j = Map<String, dynamic>.from(raw);
    if (j['app'] != kAppName || j['type'] != 'month') {
      return const ImportResult(false, 'الملف ده مش ملف شهر من A2R Money');
    }
    final mk = '${j['month'] ?? ''}';
    if (!RegExp(r'^\d{4}-\d{2}$').hasMatch(mk)) {
      return const ImportResult(false, 'الملف مافيهوش شهر صحيح');
    }
    final pid = '${j['phoneId'] ?? ''}';
    if (pid.isEmpty) return const ImportResult(false, 'الملف ناقص (مافيهوش رقم التليفون)');
    if (pid == phoneId) {
      return const ImportResult(false, 'الملف ده طالع من التليفون ده نفسه — افتحه على التليفون التاني');
    }
    final m = ImportedMonth.fromJson(j);
    // نتأكد إن العمليات كلها في نفس الشهر، ومفيش id متكرر جوه الملف
    final seen = <String>{};
    final clean = <Txn>[];
    for (final t in m.txns) {
      if (!inMonth(t.date, mk)) continue;
      if (!seen.add(t.id)) continue;
      clean.add(t);
    }
    final fixed = ImportedMonth(
      phoneId: m.phoneId,
      phoneName: m.phoneName,
      month: m.month,
      exportedAt: m.exportedAt,
      txns: clean,
      placeNames: m.placeNames,
      personNames: m.personNames,
      billNames: m.billNames,
      endBalances: m.endBalances,
    );
    final replaced = imported.containsKey(fixed.key);
    imported[fixed.key] = fixed;
    learnPeer(fixed.phoneName);
    return ImportResult(
        true,
        replaced
            ? 'اتحدّث شهر ${monthLabel(mk)} من «${fixed.phoneName}» (اتبدل القديم، مفيش تكرار)'
            : 'اتضاف شهر ${monthLabel(mk)} من «${fixed.phoneName}»',
        replaced: replaced,
        month: fixed);
  }
}

// ==================== Excel (نفس تنضيف A2R Team عشان يفتح بسرعة في WPS) ====================

String colIndexToLetters(int col1Based) {
  int n = col1Based;
  String s = '';
  while (n > 0) {
    int rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = (n - 1) ~/ 26;
  }
  return s;
}

int colLettersToIndex(String cellRef) {
  final letters = cellRef.replaceAll(RegExp(r'[0-9]'), '');
  int res = 0;
  for (int i = 0; i < letters.length; i++) {
    res = res * 26 + (letters.codeUnitAt(i) - 64);
  }
  return res;
}
List<int> tidyExcelPackageXlsx(List<int> bytes) {
  try {
    final input = ZipDecoder().decodeBytes(bytes);
    final files = <String, List<int>>{};
    for (final f in input.files) {
      if (f.isFile) files[f.name] = f.content as List<int>;
    }
    String? txt(String n) => files[n] == null ? null : utf8.decode(files[n]!);
    void put(String n, String v) => files[n] = utf8.encode(v);

    var ct = txt('[Content_Types].xml') ?? '';
    // 1) الرسم الفاضي
    final emptyDrawings = <String>[];
    for (final n in files.keys.toList()) {
      if (!n.startsWith('xl/drawings/') || !n.endsWith('.xml')) continue;
      final d = txt(n)!;
      if (RegExp(r'<xdr:wsDr[^>]*/>\s*$').hasMatch(d.trim())) {
        emptyDrawings.add(n.substring('xl/'.length));
      }
    }
    for (final n in files.keys.toList()) {
      if (!RegExp(r'^xl/worksheets/sheet\d+\.xml$').hasMatch(n)) continue;
      var sheet = txt(n)!;
      final relName =
          'xl/worksheets/_rels/${n.split('/').last}.rels';
      final rels = txt(relName);
      if (rels != null && emptyDrawings.isNotEmpty) {
        var newRels = rels;
        for (final m in RegExp(r'<Relationship [^>]*?/>').allMatches(rels)) {
          final rel = m.group(0)!;
          final tgt = RegExp(r'Target="\.\./([^"]+)"').firstMatch(rel)?.group(1);
          final id = RegExp(r'Id="([^"]+)"').firstMatch(rel)?.group(1);
          if (tgt != null && id != null && emptyDrawings.contains(tgt)) {
            newRels = newRels.replaceFirst(rel, '');
            sheet = sheet.replaceAll(RegExp('<drawing r:id="$id"\\s*/>'), '');
          }
        }
        if (!newRels.contains('<Relationship ')) {
          files.remove(relName);
        } else {
          put(relName, newRels);
        }
      }
      // 2) حجم الجدول
      if (!sheet.contains('<dimension')) {
        var maxR = 1, maxC = 1;
        for (final m in RegExp(r'<c r="([A-Z]+)(\d+)"').allMatches(sheet)) {
          final c = colLettersToIndex(m.group(1)!);
          final r = int.parse(m.group(2)!);
          if (c > maxC) maxC = c;
          if (r > maxR) maxR = r;
        }
        final dim = '<dimension ref="A1:${colIndexToLetters(maxC)}$maxR"/>';
        if (sheet.contains('</sheetPr>')) {
          sheet = sheet.replaceFirst('</sheetPr>', '</sheetPr>$dim');
        } else {
          sheet = sheet.replaceFirst('<sheetViews>', '$dim<sheetViews>');
        }
      }
      put(n, sheet);
    }
    for (final d in emptyDrawings) {
      files.remove('xl/$d');
      ct = ct.replaceAll(
          RegExp('<Override [^>]*PartName="/xl/$d"[^>]*/>'), '');
    }
    // 3) أبعاد نافذة الملف (bookViews) زي ملفات Excel العادية
    final wb = txt('xl/workbook.xml');
    if (wb != null && !wb.contains('<bookViews')) {
      put('xl/workbook.xml',
          wb.replaceFirst('<sheets>', '<bookViews><workbookView activeTab="0"/></bookViews><sheets>'));
    }
    // \r بعد سطر <?xml ...?> في ورقة الشيت (من مكتبة excel) ← سطر عادي.
    // ملفات Excel الأصلية (القوالب، فيها docProps) بتفضل زي ما هي بالظبط.
    final fromExcelPackage = !files.containsKey('docProps/app.xml');
    for (final n in fromExcelPackage ? files.keys.toList() : const <String>[]) {
      if (!RegExp(r'^xl/worksheets/sheet\d+\.xml$').hasMatch(n)) continue;
      final t = txt(n)!;
      final k = t.indexOf('?>\r');
      if (k >= 0 && k < 100 && !t.startsWith('?>\r\n', k)) {
        put(n, t.replaceFirst('?>\r', '?>\n'));
      }
    }
    // 4) بيانات الملف
    if (!files.containsKey('docProps/app.xml')) {
      final now = DateTime.now().toUtc().toIso8601String().split('.').first;
      put('docProps/app.xml',
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
          '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
          'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
          '<Application>Microsoft Excel</Application></Properties>');
      put('docProps/core.xml',
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
          '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
          'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
          'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
          '<dc:creator>A2R Money</dc:creator>'
          '<dcterms:created xsi:type="dcterms:W3CDTF">${now}Z</dcterms:created>'
          '<dcterms:modified xsi:type="dcterms:W3CDTF">${now}Z</dcterms:modified>'
          '</cp:coreProperties>');
      ct = ct.replaceFirst(
          '</Types>',
          '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
              '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>');
      final root = txt('_rels/.rels');
      if (root != null && !root.contains('docProps/core.xml')) {
        put(
            '_rels/.rels',
            root.replaceFirst(
                '</Relationships>',
                '<Relationship Id="rId90" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
                    '<Relationship Id="rId91" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>'));
      }
    }
    put('[Content_Types].xml', ct);
    final out = Archive();
    // [Content_Types].xml الأول زي ملفات Excel العادية
    final order = files.keys.toList()
      ..sort((a, b) => a == '[Content_Types].xml'
          ? -1
          : b == '[Content_Types].xml'
              ? 1
              : 0);
    for (final n in order) {
      out.addFile(ArchiveFile(n, files[n]!.length, files[n]!));
    }
    return ZipEncoder().encode(out) ?? bytes;
  } catch (_) {
    return bytes; // أي مشكلة: الملف الأصلي زي ما هو
  }
}

/// شيت الشهر: ملخص + كل العمليات (التليفونين) + الأسرة + السلف
List<int>? buildMonthExcel(MoneyData d, String mk) {
  final ex = xls.Excel.createExcel();
  final def = ex.getDefaultSheet() ?? 'Sheet1';
  xls.CellValue tv(Object? v) => v is int
      ? xls.IntCellValue(v)
      : v is double
          ? xls.DoubleCellValue(v)
          : xls.TextCellValue('${v ?? ''}');
  double pounds(int p) => p / 100.0;
  void rows(String name, List<List<Object?>> data) {
    final sh = ex[name];
    sh.isRTL = true;
    for (final r in data) {
      sh.appendRow(r.map(tv).toList());
    }
    for (var c = 0; c < (data.isEmpty ? 0 : data.first.length); c++) {
      sh.setColumnWidth(c, c == 0 ? 30.0 : 16.0);
    }
  }

  final own = d.ownSummary(mk);
  final ownName = d.phoneName.isEmpty ? 'التليفون ده' : d.phoneName;
  final all = d.combinedSummary(mk);
  final sum = <List<Object?>>[
    ['A2R Money — ملخص ${monthLabel(mk)}', ''],
    ['', ''],
    ['البند', 'الإجمالي (جنيه)'],
    ['إجمالي الصرف (مصروفات + فواتير + سحب)', pounds(all.totalSpend)],
    ['المصروفات', pounds(all.expenses)],
    ['الفواتير', pounds(all.bills)],
    ['السحب', pounds(all.withdraws)],
    ['الفلوس اللي اتضافت', pounds(all.added)],
    ['سلف اتدفعت', pounds(all.advancesGiven)],
    ['سلف رجعت', pounds(all.advancesBack)],
    ['اتحول لتليفون تاني (مش صرف)', pounds(own.toPhone)],
    ['اتاستلم من تليفون تاني (مش صرف)', pounds(all.fromPhone)],
    ['فلوس أمانة اتاستلمت (مش دخل) — التليفون ده', pounds(own.trustIn)],
    ['فواتير اتدفعت من أمانات (مش صرف) — التليفون ده', pounds(own.trustPay)],
    ['اتحوّش (مش صرف)', pounds(own.saved - own.unsaved)],
    ['أقساط جمعيات (مش صرف)', pounds(own.jamPaid)],
    ['', ''],
    ['حسب التليفون', ''],
    [ownName, pounds(own.totalSpend)],
    for (final m in d.importedFor(mk)) [m.phoneName, pounds(d.importedSummary(m).totalSpend)],
    ['', ''],
    ['حسب النوع', ''],
    for (final e in (all.byGroup.entries.toList()..sort((a, b) => b.value.compareTo(a.value))))
      [e.key, pounds(e.value)],
    ['', ''],
    ['حسب البند', ''],
    for (final e in (all.byCategory.entries.toList()..sort((a, b) => b.value.compareTo(a.value))))
      [e.key, pounds(e.value)],
  ];
  rows('الملخص', sum);

  final ops = <List<Object?>>[
    ['التليفون', 'التاريخ', 'النوع', 'المبلغ (جنيه)', 'المكان', 'لـ مكان', 'المجموعة', 'البند', 'الشخص', 'ملاحظة', 'تفاصيل الصرف'],
  ];
  void addOps(String phone, List<Txn> ts, String Function(String) pl, String Function(String) pe) {
    for (final t in ts) {
      ops.add([
        phone,
        t.date,
        kTypeLabels[t.type] ?? t.type,
        pounds(t.amount),
        pl(t.placeId),
        t.type == tTransfer ? pl(t.toPlaceId) : '',
        t.group,
        t.category,
        t.personId.isEmpty ? '' : pe(t.personId),
        t.note,
        t.items.isEmpty ? '' : '${t.itemsLine}${t.itemsRemainder > 0 ? ' • من غير تفصيل ${money(t.itemsRemainder)}' : ''}',
      ]);
    }
  }

  addOps(ownName, d.monthTxns(mk), d.placeName, d.personName);
  for (final m in d.importedFor(mk)) {
    final ts = List<Txn>.from(m.txns)..sort((a, b) => b.date.compareTo(a.date));
    addOps(m.phoneName, ts, (id) => m.placeNames[id] ?? 'مكان', (id) => m.personNames[id] ?? 'شخص');
  }
  rows('العمليات', ops);

  rows('الأسرة', [
    ['الفرد', 'صرف الشهر (جنيه)'],
    for (final e in (all.byPerson.entries.toList()..sort((a, b) => b.value.compareTo(a.value))))
      [e.key, pounds(e.value)],
  ]);
  rows('السلف', [
    ['الشخص', 'الباقي عليه (جنيه) — التليفون ده'],
    for (final p in d.advancePeople) [p.name, pounds(d.advanceRemaining(p.id))],
  ]);
  rows('الأرصدة', [
    ['التليفون', 'المكان', 'الرصيد آخر الشهر (جنيه)'],
    for (final p in d.places) [ownName, p.name, pounds(d.balanceOf(p.id, upTo: isoDate(monthLast(mk))))],
    for (final m in d.importedFor(mk))
      for (final e in m.endBalances.entries) [m.phoneName, e.key, pounds(e.value)],
  ]);
  // v9: سكشن لكل شخص من الأمانات
  if (d.trustPersons.isNotEmpty) {
    final tr = <List<Object?>>[];
    for (final p in d.trustPersons) {
      final tm = d.trustMonth(p.id, mk);
      tr.addAll([
        ['أمانة ${p.name} — ${monthLabel(mk)}', '', '', ''],
        [tm.opening >= 0 ? 'مترحّل من اللي فات' : 'ليا عنده من اللي فات', pounds(tm.opening.abs()), '', ''],
        ['استلمت منه', pounds(tm.received), '', ''],
        ['دفعتله', pounds(tm.paid), '', ''],
        ['رجّعتله', pounds(tm.returned), '', ''],
        [tm.owesMe > 0 ? 'ليا عنده' : 'الباقي معايا', pounds(tm.owesMe > 0 ? tm.owesMe : tm.remaining), '', ''],
        ['التاريخ', 'العملية', 'المبلغ (جنيه)', 'المكان'],
        for (final t in d.trustTxns(p.id, mk).reversed)
          [t.date, t.type == tTrustPay ? 'فاتورة ${t.category}' : (kTypeLabels[t.type] ?? t.type), pounds(t.amount), d.placeName(t.placeId)],
        for (final b in d.trustBillsLeft(p.id, mk)) [isoDate(b.dueIn(mk)), 'لسه: ${b.name}', pounds(b.usual), ''],
        ['', '', '', ''],
      ]);
    }
    rows('الأمانات', tr);
  }
  if (d.debts.isNotEmpty || d.jamiyas.isNotEmpty || d.goals.isNotEmpty || d.budgets.isNotEmpty) {
    rows('الخطط', [
      ['البند', 'تفاصيل', 'المبلغ (جنيه)'],
      for (final x in d.debts) ['قسط: ${x.name}', 'فاضل ${d.debtMonthsLeft(x)} شهر • القسط ${money(x.installment)}', pounds(d.debtRemaining(x))],
      for (final x in d.jamiyas)
        ['جمعية: ${x.name}', 'دفعت ${d.jamPaidCount(x.id)} من ${x.members} • دوري ${monthLabel(x.turnMonth)}', pounds(x.payout)],
      for (final g in d.goals) ['تحويش: ${g.name}', g.target > 0 ? 'الهدف ${money(g.target)}' : '', pounds(d.goalSaved(g.id))],
      for (final b in d.budgetStates(mk)) ['ميزانية: ${b.key}', 'اتصرف ${money(b.spent)} (${b.pct}%)', pounds(b.limit)],
    ]);
  }
  if (def != 'الملخص') ex.delete(def);
  ex.setDefaultSheet('الملخص');
  final bytes = ex.save();
  if (bytes == null) return null;
  return tidyExcelPackageXlsx(bytes);
}

// ==================== الملفات والنسخ الاحتياطي ====================

Future<Directory> getAppFolder({bool requestPermissions = true}) async {
  if (Platform.isAndroid) {
    if (requestPermissions) {
      final ok = await Permission.manageExternalStorage.isGranted;
      if (!ok) {
        await Permission.storage.request();
        await Permission.manageExternalStorage.request();
      }
    }
    final ext = Directory('/storage/emulated/0/$kFolder');
    try {
      if (!await ext.exists()) await ext.create(recursive: true);
      return ext;
    } catch (_) {}
  }
  final appDir = await getApplicationDocumentsDirectory();
  final f = Directory('${appDir.path}/$kFolder');
  if (!await f.exists()) await f.create(recursive: true);
  return f;
}

Future<bool> hasSharedStorageAccess() async {
  if (!Platform.isAndroid) return true;
  try {
    if (await Permission.manageExternalStorage.isGranted) return true;
    if (await Permission.storage.isGranted) {
      final d = Directory('/storage/emulated/0/$kFolder');
      if (!await d.exists()) await d.create(recursive: true);
      final t = File('${d.path}/.write_test');
      await t.writeAsString('ok');
      await t.delete();
      return true;
    }
  } catch (_) {}
  return false;
}

const String kBackupsFolder = 'Backups';
const String kAutoPrefix = 'A2R_Money_Auto_';
const String kBeforeRestorePrefix = 'A2R_Money_BeforeRestore_';
const String kManualBackupName = 'A2R_Money_Backup.json';
const String kMonthFilePrefix = 'A2R_Money_Month_';
const int kKeepAutoBackups = 14;
const int kKeepSafetyBackups = 5;

const List<String> kExtraFolders = [
  '/storage/emulated/0/Download',
  '/storage/emulated/0/Documents',
  '/storage/emulated/0/Android/media/com.whatsapp/WhatsApp/Media/WhatsApp Documents',
  '/storage/emulated/0/Android/media/com.whatsapp/WhatsApp/Media/WhatsApp Documents/Sent',
  '/storage/emulated/0/Android/media/com.whatsapp.w4b/WhatsApp Business/Media/WhatsApp Business Documents',
  '/storage/emulated/0/WhatsApp/Media/WhatsApp Documents',
];

/// فولدرات مستندات واتساب الموجودة فعلاً على الموبايل — الشكلين:
///  • العادي: Android/media/com.whatsapp/WhatsApp/Media/WhatsApp Documents
///  • الجديد (أكتر من حساب): Android/media/com.whatsapp/WhatsApp/accounts/<رقم>/Media/WhatsApp Documents
/// ونفس الكلام لواتساب بيزنس. الأول في القايمة = الاقتراح الأساسي ([path, الاسم]).
Future<List<List<String>>> discoverWhatsAppFolders({String root = '/storage/emulated/0'}) async {
  final out = <List<String>>[];
  final seen = <String>{};
  Future<void> add(String path, String label) async {
    if (seen.contains(path)) return;
    try {
      if (await Directory(path).exists()) {
        seen.add(path);
        out.add([path, label]);
      }
    } catch (_) {}
  }

  for (final a in const [
    ['com.whatsapp', 'WhatsApp', 'WhatsApp Documents', 'واتساب'],
    ['com.whatsapp.w4b', 'WhatsApp Business', 'WhatsApp Business Documents', 'واتساب بيزنس'],
  ]) {
    final base = '$root/Android/media/${a[0]}/${a[1]}';
    // الشكل الجديد: accounts/<أي رقم>/Media/...
    final accs = <String>[];
    try {
      final ad = Directory('$base/accounts');
      if (await ad.exists()) {
        await for (final e in ad.list()) {
          if (e is Directory) accs.add(e.uri.pathSegments.where((x) => x.isNotEmpty).last);
        }
      }
    } catch (_) {}
    accs.sort();
    for (final id in accs) {
      await add('$base/accounts/$id/Media/${a[2]}', accs.length > 1 ? '${a[3]} — مستندات (حساب $id)' : '${a[3]} — مستندات');
    }
    // الشكل العادي
    await add('$base/Media/${a[2]}', accs.isEmpty ? '${a[3]} — مستندات' : '${a[3]} — مستندات (الفولدر العادي)');
  }
  // موبايلات قديمة (قبل أندرويد 11)
  await add('$root/WhatsApp/Media/WhatsApp Documents', 'واتساب — مستندات (موبايل قديم)');
  await add('$root/WhatsApp Business/Media/WhatsApp Business Documents', 'واتساب بيزنس — مستندات (موبايل قديم)');
  return out;
}

/// كل الفولدرات اللي بندوّر فيها بإيد: القايمة القديمة + فولدرات واتساب اللي اتلقت (بالشكلين) + Sent و Private جواها
Future<List<String>> scanFolders({String root = '/storage/emulated/0'}) async {
  final out = <String>[];
  void add(String p) {
    if (!out.contains(p)) out.add(p);
  }

  for (final w in await discoverWhatsAppFolders(root: root)) {
    add(w[0]);
    add('${w[0]}/Sent');
    add('${w[0]}/Private');
  }
  for (final p in kExtraFolders) {
    add(root == '/storage/emulated/0' ? p : p.replaceFirst('/storage/emulated/0', root));
  }
  return out;
}

class FoundFile {
  final File file;
  final DateTime when;
  final String label;
  final Map<String, dynamic> json;
  FoundFile(this.file, this.when, this.label, this.json);
}

Future<Map<String, dynamic>?> _readJson(File f) async {
  try {
    final raw = jsonDecode(await f.readAsString());
    if (raw is Map) return Map<String, dynamic>.from(raw);
  } catch (_) {}
  return null;
}

/// نسخ احتياطية (التلقائية + اليدوية + اللي اتنقلت لـ Download/واتساب)
Future<List<FoundFile>> listBackups() async {
  final out = <FoundFile>[];
  final seen = <String>{};
  Future<void> consider(File f, String kind) async {
    if (!seen.add(f.path)) return;
    final j = await _readJson(f);
    if (j == null || j['app'] != kAppName || j['places'] is! List || j['type'] != null) return;
    final when = DateTime.tryParse('${j['savedAt'] ?? ''}') ?? await f.lastModified();
    final n = (j['txns'] as List?)?.length ?? 0;
    out.add(FoundFile(f, when, '$kind • ${arDate(when)} ${two(when.hour)}:${two(when.minute)} • $n عملية', j));
  }

  try {
    final dir = await getAppFolder(requestPermissions: false);
    final manual = File('${dir.path}/$kManualBackupName');
    if (await manual.exists()) await consider(manual, 'يدوي');
    final b = Directory('${dir.path}/$kBackupsFolder');
    if (await b.exists()) {
      await for (final e in b.list()) {
        if (e is File && e.path.endsWith('.json')) {
          final n = e.uri.pathSegments.last;
          await consider(e, n.startsWith(kBeforeRestorePrefix) ? 'قبل الاسترجاع' : 'تلقائي');
        }
      }
    }
  } catch (_) {}
  for (final p in await scanFolders()) {
    try {
      final d = Directory(p);
      if (!await d.exists()) continue;
      await for (final e in d.list()) {
        if (e is! File) continue;
        final n = e.uri.pathSegments.last;
        if (!n.endsWith('.json') || !n.startsWith('A2R_Money') || n.startsWith(kMonthFilePrefix)) continue;
        await consider(e, 'ملف ($n)');
      }
    } catch (_) {}
  }
  out.sort((a, b) => b.when.compareTo(a.when));
  return out;
}

/// ملفات الشهر اللي جاية من التليفون التاني (واتساب / Download / فولدر التطبيق)
Future<List<FoundFile>> listMonthFiles(String ownPhoneId) async {
  final out = <FoundFile>[];
  final seen = <String>{};
  final dirs = <String>[...await scanFolders()];
  try {
    final dir = await getAppFolder(requestPermissions: false);
    dirs.insert(0, '${dir.path}/Months');
  } catch (_) {}
  for (final p in dirs) {
    try {
      final d = Directory(p);
      if (!await d.exists()) continue;
      await for (final e in d.list()) {
        if (e is! File || !seen.add(e.path)) continue;
        final n = e.uri.pathSegments.last;
        if (!n.endsWith('.json') || !n.startsWith('A2R_Money')) continue;
        final j = await _readJson(e);
        if (j == null || j['app'] != kAppName || (j['type'] != 'month' && j['type'] != 'copy')) continue;
        if ('${j['phoneId']}' == ownPhoneId) continue;
        final when = DateTime.tryParse('${j['exportedAt'] ?? ''}') ?? await e.lastModified();
        if (j['type'] == 'copy') {
          final ms = (j['months'] as List?) ?? const [];
          var cnt = 0;
          for (final m in ms) {
            if (m is Map) cnt += (m['txns'] as List?)?.length ?? 0;
          }
          out.add(FoundFile(e, when,
              '${j['phoneName']} • نسخة ${j['scope'] == 'all' ? 'كل الشهور' : monthLabel('${j['scope']}')} • $cnt عملية', j));
          continue;
        }
        final mk = '${j['month']}';
        final cnt = (j['txns'] as List?)?.length ?? 0;
        out.add(FoundFile(e, when,
            '${j['phoneName']} • ${RegExp(r'^\d{4}-\d{2}$').hasMatch(mk) ? monthLabel(mk) : mk} • $cnt عملية', j));
      }
    } catch (_) {}
  }
  out.sort((a, b) => b.when.compareTo(a.when));
  return out;
}

const String kTransferFilePrefix = 'A2R_Money_Transfer_';

const String kListsFilePrefix = 'A2R_Money_Lists_';
const String kCopyFilePrefix = 'A2R_Money_Copy_';

/// فولدرات الاستلام المقترحة (أول واحد = واتساب، هو الاقتراح الأساسي)
const List<List<String>> kSyncFolderChoices = [
  ['/storage/emulated/0/Download', 'التنزيلات (Download)'],
  ['/storage/emulated/0/Documents', 'المستندات (Documents)'],
];

/// كل ملفات A2R Money (JSON) اللي في فولدر — بالمحتوى مش بالاسم (واتساب ساعات بيزوّد «(1)» للاسم)
Future<List<Map<String, dynamic>>> readSyncFolder(String path) async {
  final out = <Map<String, dynamic>>[];
  final d = Directory(path);
  if (!await d.exists()) return out;
  // الفولدر نفسه + Private و Sent جواه (واتساب الجديد ساعات بيحط الملفات فيهم)
  final ents = <FileSystemEntity>[];
  for (final dd in [d, Directory('$path/Private'), Directory('$path/Sent')]) {
    try {
      if (await dd.exists()) ents.addAll(await dd.list().toList());
    } catch (_) {}
  }
  for (final e in ents) {
    if (e is! File) continue;
    final n = e.uri.pathSegments.last.toLowerCase();
    if (!n.endsWith('.json')) continue;
    try {
      if (await e.length() > 8 * 1024 * 1024) continue;
    } catch (_) {
      continue;
    }
    final j = await _readJson(e);
    if (j != null && j['app'] == kAppName && j['type'] != null) out.add(j);
  }
  return out;
}

/// عدد ملفات A2R Money في فولدر (للاختيار)
Future<int> countSyncFiles(String path) async {
  try {
    final d = Directory(path);
    if (!await d.exists()) return -1;
    var n = 0;
    await for (final e in d.list()) {
      if (e is File && e.uri.pathSegments.last.startsWith('A2R_Money') && e.path.endsWith('.json')) n++;
    }
    return n;
  } catch (_) {
    return -1;
  }
}

/// اختيار فولدر الاستلام (مرة واحدة، ويتغير من الإعدادات)
class FolderPickerScreen extends StatefulWidget {
  final String current;
  final String root; // جذر التخزين (للاختبار بس بيتغير)
  const FolderPickerScreen({super.key, this.current = '', this.root = '/storage/emulated/0'});
  @override
  State<FolderPickerScreen> createState() => _FolderPickerScreenState();
}

class _FolderPickerScreenState extends State<FolderPickerScreen> {
  Map<String, int> counts = {};
  List<List<String>> choices = []; // فولدرات واتساب اللي اتلقت الأول، وبعدين Download/Documents
  bool loaded = false;
  String? browse; // لو بيتصفح: الفولدر الحالي
  List<Directory> subs = [];

  @override
  void initState() {
    super.initState();
    () async {
      final r = widget.root;
      String fix(String x) => x.replaceFirst('/storage/emulated/0', r);
      final wa = await discoverWhatsAppFolders(root: r);
      final list = <List<String>>[
        ...wa,
        if (wa.isEmpty) [fix('/storage/emulated/0/Android/media/com.whatsapp/WhatsApp/Media/WhatsApp Documents'), 'واتساب — مستندات'],
        for (final c in kSyncFolderChoices) [fix(c[0]), c[1]],
      ];
      final m = <String, int>{};
      for (final c in list) {
        m[c[0]] = await countSyncFiles(c[0]);
      }
      if (mounted) {
        setState(() {
          choices = list;
          counts = m;
          loaded = true;
        });
      }
    }();
  }

  Future<void> open(String path) async {
    final l = <Directory>[];
    try {
      await for (final e in Directory(path).list()) {
        if (e is Directory && !e.uri.pathSegments.where((x) => x.isNotEmpty).last.startsWith('.')) l.add(e);
      }
    } catch (_) {}
    l.sort((a, b) => a.path.toLowerCase().compareTo(b.path.toLowerCase()));
    setState(() {
      browse = path;
      subs = l;
    });
  }

  String nameOf(String path) => path.split('/').where((x) => x.isNotEmpty).last;

  @override
  Widget build(BuildContext context) {
    if (browse != null) {
      final b = browse!;
      final atRoot = b == '/storage/emulated/0';
      return Scaffold(
        appBar: AppBar(title: Text(atRoot ? 'ذاكرة الموبايل' : nameOf(b))),
        body: ListView(padding: const EdgeInsets.fromLTRB(12, 4, 12, 100), children: [
          Text(b, style: const TextStyle(color: C.muted, fontSize: 11.5), textDirection: TextDirection.ltr),
          const SizedBox(height: 6),
          if (!atRoot)
            ListTile(
              leading: const Icon(Icons.arrow_upward_rounded),
              title: const Text('رجوع لفوق'),
              onTap: () => open(b.substring(0, b.lastIndexOf('/'))),
            ),
          if (subs.isEmpty) const Padding(padding: EdgeInsets.all(16), child: Text('مفيش فولدرات جوه ده', style: TextStyle(color: C.muted))),
          for (final d in subs)
            ListTile(
              leading: const Icon(Icons.folder_rounded, color: C.gold),
              title: Text(nameOf(d.path), textDirection: TextDirection.ltr, textAlign: TextAlign.start),
              onTap: () => open(d.path),
            ),
        ]),
        bottomNavigationBar: SafeArea(
          child: Padding(
            padding: const EdgeInsets.fromLTRB(16, 6, 16, 12),
            child: FilledButton.icon(
              style: FilledButton.styleFrom(padding: const EdgeInsets.symmetric(vertical: 14)),
              onPressed: () => Navigator.pop(context, b),
              icon: const Icon(Icons.check_rounded),
              label: const Text('اختار الفولدر ده'),
            ),
          ),
        ),
      );
    }
    return Scaffold(
      appBar: AppBar(title: const Text('فولدر الاستلام')),
      body: ListView(padding: const EdgeInsets.fromLTRB(16, 4, 16, 40), children: [
        const Text('اختار الفولدر اللي بتنزل فيه الملفات اللي جاية من التليفون التاني. بيتحفظ مرة واحدة، '
            'وبعد كده زرار «تحديث» بياخد أحدث نسخة منه لوحده. (لازم تفتح الملف في شات واتساب مرة عشان يتنزل)',
            style: TextStyle(color: C.muted, fontSize: 12.5)),
        const SizedBox(height: 10),
        if (!loaded) const Padding(padding: EdgeInsets.all(20), child: Center(child: CircularProgressIndicator())),
        for (final c in choices)
          Padding(
            padding: const EdgeInsets.only(bottom: 8),
            child: ListTile(
              tileColor: C.card,
              shape: RoundedRectangleBorder(
                  borderRadius: BorderRadius.circular(14),
                  side: BorderSide(color: widget.current == c[0] ? C.gold : C.line, width: widget.current == c[0] ? 1.6 : 1)),
              leading: Icon(c[1].startsWith('واتساب') ? Icons.chat_rounded : Icons.folder_rounded,
                  color: (counts[c[0]] ?? -1) < 0 ? C.muted : C.emerald),
              title: Text(c[1] + (c == choices.first ? ' (مقترح)' : ''), style: const TextStyle(fontWeight: FontWeight.w700)),
              subtitle: Text(
                  !counts.containsKey(c[0])
                      ? '…'
                      : counts[c[0]]! < 0
                          ? 'مش موجود على الموبايل ده'
                          : counts[c[0]] == 0
                              ? 'موجود • لسه مفيش ملفات A2R Money'
                              : 'موجود • فيه ${counts[c[0]]} ملف A2R Money',
                  style: const TextStyle(color: C.muted, fontSize: 12)),
              trailing: widget.current == c[0] ? const Icon(Icons.check_circle_rounded, color: C.gold) : null,
              onTap: () => Navigator.pop(context, c[0]),
            ),
          ),
        const SizedBox(height: 6),
        OutlinedButton.icon(
          style: OutlinedButton.styleFrom(padding: const EdgeInsets.symmetric(vertical: 14)),
          onPressed: () => open('/storage/emulated/0'),
          icon: const Icon(Icons.folder_open_rounded),
          label: const Text('فولدر تاني… (تصفّح)'),
        ),
        if (widget.current.isNotEmpty && !choices.any((c) => c[0] == widget.current)) ...[
          const SizedBox(height: 10),
          Text('الفولدر الحالي: ${widget.current}', style: const TextStyle(color: C.muted, fontSize: 12), textDirection: TextDirection.ltr),
        ],
      ]),
    );
  }
}

/// ملفات القوايم اللي جاية من تليفون تاني (واتساب / Download / فولدر التطبيق)
Future<List<FoundFile>> listListsFiles(MoneyData d) async {
  final out = <FoundFile>[];
  final seen = <String>{};
  final dirs = <String>[...await scanFolders()];
  try {
    final dir = await getAppFolder(requestPermissions: false);
    dirs.insert(0, '${dir.path}/Lists');
  } catch (_) {}
  for (final p in dirs) {
    try {
      final dd = Directory(p);
      if (!await dd.exists()) continue;
      await for (final e in dd.list()) {
        if (e is! File || !seen.add(e.path)) continue;
        final n = e.uri.pathSegments.last;
        if (!n.endsWith('.json') || !n.startsWith(kListsFilePrefix)) continue;
        final j = await _readJson(e);
        if (j == null || j['app'] != kAppName || j['type'] != 'lists') continue;
        if ('${j['phoneId']}' == d.phoneId) continue;
        final when = DateTime.tryParse('${j['exportedAt'] ?? ''}') ?? await e.lastModified();
        final np = (j['people'] as List?)?.length ?? 0;
        var nc = 0;
        if (j['categories'] is Map) {
          for (final v in (j['categories'] as Map).values) {
            if (v is List) nc += v.length;
          }
        }
        final nb = (j['bills'] as List?)?.length ?? 0;
        out.add(FoundFile(e, when,
            '${j['phoneName'] ?? 'تليفون تاني'} • ${arDateShort(isoDate(when))} ${when.hour.toString().padLeft(2, '0')}:${when.minute.toString().padLeft(2, '0')} • $np فرد • $nc بند • $nb فاتورة',
            j));
      }
    } catch (_) {}
  }
  out.sort((a, b) => b.when.compareTo(a.when));
  return out;
}

/// ملف القوايم ← واتساب (أو أي برنامج)
Future<void> sendListsFile(BuildContext context, MoneyData d) async {
  try {
    Directory out;
    try {
      final dir = await getAppFolder();
      out = Directory('${dir.path}/Lists');
      if (!await out.exists()) await out.create(recursive: true);
    } catch (_) {
      out = await getTemporaryDirectory();
    }
    final now = DateTime.now();
    final stamp = '${isoDate(now)}_${now.hour.toString().padLeft(2, '0')}${now.minute.toString().padLeft(2, '0')}';
    final f = File('${out.path}/$kListsFilePrefix$stamp.json');
    await f.writeAsString(jsonEncode(d.exportLists()), flush: true);
    await Share.shareXFiles([XFile(f.path, mimeType: 'application/json')],
        text: 'A2R Money — القوايم (الأسرة والبنود والفواتير) من غير أي فلوس');
  } catch (e) {
    if (context.mounted) toast(context, 'الملف ماتبعتش: $e', bad: true);
  }
}

/// استلام القوايم: اختار ملف ← معاينة («هيتضاف: …») ← دمج من غير تكرار.
/// بيرجّع true لو اتضاف حاجة (لازم تحفظ بعدها).
Future<bool> receiveListsFlow(BuildContext context, MoneyData d) async {
  await getAppFolder(requestPermissions: true);
  final files = await listListsFiles(d);
  if (!context.mounted) return false;
  final pick = await showModalBottomSheet<FoundFile>(
    context: context,
    isScrollControlled: true,
    builder: (c) => SafeArea(
      child: Padding(
        padding: const EdgeInsets.fromLTRB(16, 18, 16, 12),
        child: Column(mainAxisSize: MainAxisSize.min, crossAxisAlignment: CrossAxisAlignment.stretch, children: [
          const Text('ملفات القوايم', style: TextStyle(fontSize: 18, fontWeight: FontWeight.w800)),
          const Text('من واتساب و Download — افتح الملف في الشات مرة الأول عشان يتنزل', style: TextStyle(color: C.muted, fontSize: 12)),
          const SizedBox(height: 10),
          if (files.isEmpty)
            const Padding(
              padding: EdgeInsets.all(16),
              child: Text('مفيش ملفات قوايم. على التليفون التاني: الإعدادات ← «ابعت القوايم لتليفون تاني» وابعته على واتساب.',
                  style: TextStyle(color: C.muted)),
            ),
          Flexible(
            child: ListView(shrinkWrap: true, children: [
              for (final f in files)
                ListTile(
                  leading: const Icon(Icons.playlist_add_check_rounded, color: C.emerald),
                  title: Text(f.label, style: const TextStyle(fontWeight: FontWeight.w700, fontSize: 13.5)),
                  onTap: () => Navigator.pop(c, f),
                ),
            ]),
          ),
        ]),
      ),
    ),
  );
  if (pick == null || !context.mounted) return false;
  final preview = d.mergeListsJson(pick.json, apply: false, addPlaces: true);
  if (!preview.ok) {
    toast(context, preview.error, bad: true);
    return false;
  }
  if (preview.total == 0) {
    toast(context, 'كل اللي في الملف موجود عندك — مفيش حاجة جديدة تتضاف');
    return false;
  }
  var addPlaces = true;
  final go = await showDialog<bool>(
    context: context,
    builder: (c) => StatefulBuilder(
      builder: (c, set) => AlertDialog(
        title: const Text('تضيف القوايم دي؟', style: TextStyle(fontWeight: FontWeight.w800, fontSize: 18)),
        content: Column(mainAxisSize: MainAxisSize.min, crossAxisAlignment: CrossAxisAlignment.start, children: [
          Text('من «${preview.fromName}»', style: const TextStyle(color: C.muted, fontSize: 12.5)),
          const SizedBox(height: 8),
          Text('هيتضاف: ${preview.describe(withPlaces: addPlaces)}', style: const TextStyle(fontWeight: FontWeight.w700)),
          if (preview.missingPlaces > 0)
            CheckboxListTile(
              contentPadding: EdgeInsets.zero,
              value: addPlaces,
              onChanged: (v) => set(() => addPlaces = v ?? true),
              title: Text('ضيف الأماكن كمان (${preview.missingPlaces}) برصيد صفر', style: const TextStyle(fontSize: 13.5)),
            ),
          const SizedBox(height: 6),
          const Text('بيتضاف الناقص بس — مفيش حاجة عندك هتتمسح أو تتغير، والأرصدة والعمليات زي ما هي.',
              style: TextStyle(color: C.muted, fontSize: 12)),
        ]),
        actions: [
          TextButton(onPressed: () => Navigator.pop(c, false), child: const Text('لأ')),
          FilledButton(onPressed: () => Navigator.pop(c, true), child: const Text('ضيفهم')),
        ],
      ),
    ),
  );
  if (go != true || !context.mounted) return false;
  final r = d.mergeListsJson(pick.json, addPlaces: addPlaces);
  if (!r.ok) {
    toast(context, r.error, bad: true);
    return false;
  }
  toast(context, r.total == 0 ? 'مفيش حاجة جديدة' : 'اتضاف: ${r.describe()}');
  return r.total > 0;
}


/// ملفات التحويل اللي جاية من الأساسي (واتساب / Download / فولدر التطبيق)
Future<List<FoundFile>> listTransferFiles(MoneyData d) async {
  final out = <FoundFile>[];
  final seen = <String>{};
  final ids = <String>{};
  final dirs = <String>[...await scanFolders()];
  try {
    final dir = await getAppFolder(requestPermissions: false);
    dirs.insert(0, '${dir.path}/Transfers');
  } catch (_) {}
  for (final p in dirs) {
    try {
      final dd = Directory(p);
      if (!await dd.exists()) continue;
      await for (final e in dd.list()) {
        if (e is! File || !seen.add(e.path)) continue;
        final n = e.uri.pathSegments.last;
        if (!n.endsWith('.json') || !n.startsWith(kTransferFilePrefix)) continue;
        final j = await _readJson(e);
        if (j == null || j['app'] != kAppName || j['type'] != 'transfer') continue;
        if ('${j['fromPhoneId']}' == d.phoneId) continue;
        final id = '${j['id']}';
        if (!ids.add(id)) continue; // نفس التحويل في فولدرين
        final when = DateTime.tryParse('${j['createdAt'] ?? ''}') ?? await e.lastModified();
        final amt = (j['amount'] as num?)?.toInt() ?? 0;
        final done = d.hasReceivedTransfer(id);
        out.add(FoundFile(e, when,
            '${balanceGuard.text(amt)} • ${arDateShort('${j['date']}')}${done ? ' • اتسجل قبل كده' : ''}', j));
      }
    } catch (_) {}
  }
  out.sort((a, b) => b.when.compareTo(a.when));
  return out;
}

Future<void> _prune(Directory b, String prefix, int keep) async {
  final files = <File>[];
  await for (final e in b.list()) {
    if (e is File && e.uri.pathSegments.last.startsWith(prefix)) files.add(e);
  }
  files.sort((x, y) => y.path.compareTo(x.path));
  for (final f in files.skip(keep)) {
    try {
      await f.delete();
    } catch (_) {}
  }
}

String currentInstallId = '';

Map<String, dynamic> backupPayload(MoneyData d) => {
      ...d.toJson(),
      'savedAt': DateTime.now().toIso8601String(),
      'appVersion': kAppVersion,
      'installId': currentInstallId,
    };

/// نسخة تلقائية لكل يوم (بتتحدث طول اليوم)، وبنحتفظ بآخر ١٤ يوم
Future<File?> writeAutoBackup(MoneyData d) async {
  try {
    if (!await hasSharedStorageAccess()) return null;
    final dir = await getAppFolder(requestPermissions: false);
    final b = Directory('${dir.path}/$kBackupsFolder');
    if (!await b.exists()) await b.create(recursive: true);
    final f = File('${b.path}/$kAutoPrefix${isoDate(DateTime.now())}.json');
    if (await f.exists()) {
      final old = await _readJson(f);
      if (old != null && '${old['installId'] ?? ''}' != currentInstallId) {
        final n = DateTime.now();
        await f.rename('${b.path}/$kAutoPrefix${isoDate(n)}_old${n.hour}${n.minute}${n.second}.json');
      }
    }
    final tmp = File('${f.path}.tmp');
    await tmp.writeAsString(jsonEncode(backupPayload(d)), flush: true);
    if (await f.exists()) await f.delete();
    await tmp.rename(f.path);
    await _prune(b, kAutoPrefix, kKeepAutoBackups);
    return f;
  } catch (_) {
    return null;
  }
}

Future<File?> writeSafetyBackup(MoneyData d) async {
  try {
    final dir = await getAppFolder(requestPermissions: false);
    final b = Directory('${dir.path}/$kBackupsFolder');
    if (!await b.exists()) await b.create(recursive: true);
    final n = DateTime.now();
    final f = File('${b.path}/$kBeforeRestorePrefix${isoDate(n)}_${two(n.hour)}${two(n.minute)}${two(n.second)}.json');
    await f.writeAsString(jsonEncode(backupPayload(d)), flush: true);
    await _prune(b, kBeforeRestorePrefix, kKeepSafetyBackups);
    return f;
  } catch (_) {
    return null;
  }
}

// ==================== v9: التنبيهات (فواتير/أقساط/جمعية/متكرر/ميزانية) ====================
// كلها على الموبايل نفسه — مفيش إنترنت ولا سيرفر. مش بالمعاد بالظبط (Android ممكن يأخرها شوية لتوفير البطارية).
class Notifier {
  static final FlutterLocalNotificationsPlugin _p = FlutterLocalNotificationsPlugin();
  static bool _ready = false;
  static Timer? _debounce;

  static const _details = NotificationDetails(
    android: AndroidNotificationDetails('a2r_money_due', 'مواعيد الدفع',
        channelDescription: 'فواتير وأقساط وجمعيات ومتكرر', importance: Importance.high, priority: Priority.high),
  );

  static Future<bool> init() async {
    if (_ready) return true;
    if (!Platform.isAndroid) return false;
    try {
      tzdata.initializeTimeZones();
      await _p.initialize(settings: const InitializationSettings(android: AndroidInitializationSettings('@mipmap/ic_launcher')));
      _ready = true;
    } catch (_) {
      _ready = false;
    }
    return _ready;
  }

  /// بتطلب الإذن (Android 13+ بس) — بتتنده لما تشغّل التنبيهات بنفسك
  static Future<bool> requestPermission() async {
    if (!await init()) return false;
    try {
      final a = _p.resolvePlatformSpecificImplementation<AndroidFlutterLocalNotificationsPlugin>();
      final ok = await a?.requestNotificationsPermission();
      return ok ?? true;
    } catch (_) {
      return false;
    }
  }

  /// بنمسح القديم ونجدول من جديد (بعد أي حفظ — بتأخير ثانيتين)
  static void scheduleSoon(MoneyData d) {
    _debounce?.cancel();
    _debounce = Timer(const Duration(seconds: 2), () => reschedule(d));
  }

  static Future<void> reschedule(MoneyData d) async {
    if (!await init()) return;
    try {
      await _p.cancelAllPendingNotifications();
      if (!d.remindersOn) return;
      for (final r in d.reminderPlan(DateTime.now())) {
        await _p.zonedSchedule(
          id: r.id,
          scheduledDate: tz.TZDateTime.from(r.when, tz.UTC),
          notificationDetails: _details,
          androidScheduleMode: AndroidScheduleMode.inexactAllowWhileIdle,
          title: r.title,
          body: r.body,
        );
      }
    } catch (_) {}
  }

  static Future<void> showNow(String key, String title, String body) async {
    if (!await init()) return;
    try {
      await _p.show(id: stableId(key), title: title, body: body, notificationDetails: _details);
    } catch (_) {}
  }
}

// ==================== v9: صورة الإيصال ====================
// بتتحفظ نسخة مضغوطة في فولدر «A2R Money/Photos» على التليفون ده بس — مش بتتبعت في النسخة.
Future<Directory> photosDir() async {
  Directory base;
  try {
    base = await getAppFolder(requestPermissions: false);
  } catch (_) {
    base = await getApplicationDocumentsDirectory();
  }
  final d = Directory('${base.path}/Photos');
  if (!await d.exists()) await d.create(recursive: true);
  return d;
}

Future<File?> photoFileOf(String name) async {
  if (name.isEmpty) return null;
  try {
    final f = File('${(await photosDir()).path}/$name');
    return await f.exists() ? f : null;
  } catch (_) {
    return null;
  }
}

/// كاميرا أو معرض ← نسخة مضغوطة (1600 بكسل، جودة 70) باسم العملية
Future<String?> pickReceiptPhoto(ImageSource src, String txnId) async {
  final x = await ImagePicker().pickImage(source: src, maxWidth: 1600, maxHeight: 1600, imageQuality: 70);
  if (x == null) return null;
  final name = '${txnId}_${DateTime.now().millisecondsSinceEpoch}.jpg';
  final dir = await photosDir();
  await File(x.path).copy('${dir.path}/$name');
  return name;
}

class ReceiptPhoto extends StatelessWidget {
  final String name;
  final double height;
  const ReceiptPhoto({super.key, required this.name, this.height = 160});
  @override
  Widget build(BuildContext context) => FutureBuilder<File?>(
        future: photoFileOf(name),
        builder: (c, s) {
          final f = s.data;
          if (f == null) {
            return Text(s.connectionState == ConnectionState.done ? 'الصورة مش موجودة على التليفون ده' : '…',
                style: const TextStyle(color: C.muted, fontSize: 12));
          }
          return InkWell(
            onTap: () => Navigator.push(
                context,
                MaterialPageRoute(
                    builder: (_) => Scaffold(
                        appBar: AppBar(title: const Text('صورة الإيصال')),
                        body: Center(child: InteractiveViewer(maxScale: 6, child: Image.file(f)))))),
            child: ClipRRect(
                borderRadius: BorderRadius.circular(14),
                child: Image.file(f, height: height, fit: BoxFit.cover, width: double.infinity)),
          );
        },
      );
}

class Store {
  static Future<MoneyData?> load() async {
    final sp = await SharedPreferences.getInstance();
    currentInstallId = sp.getString('installId') ?? '';
    if (currentInstallId.isEmpty) {
      currentInstallId = newId('in');
      await sp.setString('installId', currentInstallId);
    }
    final s = sp.getString(kPrefsKey);
    if (s == null) return null;
    try {
      return MoneyData.fromJson(Map<String, dynamic>.from(jsonDecode(s) as Map));
    } catch (_) {
      return null;
    }
  }

  static Future<void> save(MoneyData d) async {
    final sp = await SharedPreferences.getInstance();
    await sp.setString(kPrefsKey, jsonEncode(d.toJson()));
  }
}

const String kXlsxMime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

Future<void> openOrShareFile(BuildContext context, String path, String mime) async {
  OpenResult res;
  try {
    res = await OpenFilex.open(path, type: mime);
  } catch (e) {
    res = OpenResult(type: ResultType.error, message: '$e');
  }
  if (res.type == ResultType.done) return;
  if (context.mounted) {
    ScaffoldMessenger.of(context).showSnackBar(const SnackBar(
        content: Text('مفيش برنامج فتح الملف — هنفتحلك المشاركة (نزّل WPS أو Excel لو عايز تفتحه)')));
  }
  try {
    await Share.shareXFiles([XFile(path, mimeType: mime)]);
  } catch (_) {}
}

// ==================== عناصر الشكل ====================

IconData placeIcon(String kind) {
  switch (kind) {
    case kPlaceCash:
      return Icons.payments_rounded;
    case kPlaceBank:
      return Icons.account_balance_rounded;
    case kPlaceWallet:
      return Icons.account_balance_wallet_rounded;
    default:
      return Icons.savings_rounded;
  }
}

Color placeColor(String kind) {
  switch (kind) {
    case kPlaceCash:
      return C.emerald;
    case kPlaceBank:
      return C.blue;
    case kPlaceWallet:
      return C.gold;
    default:
      return C.violet;
  }
}

IconData typeIcon(String t) {
  switch (t) {
    case tExpense:
      return Icons.shopping_bag_rounded;
    case tAdd:
      return Icons.add_card_rounded;
    case tWithdraw:
      return Icons.outbox_rounded;
    case tTransfer:
      return Icons.swap_horiz_rounded;
    case tAdvance:
      return Icons.handshake_rounded;
    case tRepay:
      return Icons.keyboard_return_rounded;
    case tBill:
      return Icons.receipt_long_rounded;
    case tToPhone:
      return Icons.send_to_mobile_rounded;
    case tFromPhone:
      return Icons.install_mobile_rounded;
    case tTrustIn:
      return Icons.volunteer_activism_rounded;
    case tTrustPay:
      return Icons.receipt_rounded;
    case tTrustBack:
      return Icons.reply_rounded;
    case tSave:
    case tUnsave:
      return Icons.savings_rounded;
    case tJamPay:
    case tJamGet:
      return Icons.groups_rounded;
  }
  return Icons.circle;
}

Color typeColor(String t) {
  switch (t) {
    case tAdd:
    case tRepay:
    case tFromPhone:
    case tUnsave:
    case tJamGet:
      return C.emerald;
    case tTransfer:
    case tToPhone:
    case tSave:
    case tJamPay:
      return C.blue;
    case tTrustIn:
    case tTrustPay:
    case tTrustBack:
      return C.mine;
    case tAdvance:
      return C.violet;
    case tBill:
      return C.gold;
    default:
      return C.red;
  }
}

class SectionTitle extends StatelessWidget {
  final String text;
  final Widget? trailing;
  const SectionTitle(this.text, {super.key, this.trailing});
  @override
  Widget build(BuildContext context) => Padding(
        padding: const EdgeInsets.fromLTRB(4, 18, 4, 8),
        child: Row(children: [
          Container(width: 4, height: 18, decoration: BoxDecoration(color: C.gold, borderRadius: BorderRadius.circular(4))),
          const SizedBox(width: 8),
          Expanded(child: Text(text, style: const TextStyle(fontSize: 16, fontWeight: FontWeight.w800, color: C.text))),
          if (trailing != null) trailing!,
        ]),
      );
}

/// البادج اللي فوق: اسم التليفون ده. الضغط عليه = تغيير الاسم.
class PhoneBadge extends StatelessWidget {
  final MoneyData data;
  final VoidCallback onTap;
  final bool viewing;
  const PhoneBadge({super.key, required this.data, required this.onTap, this.viewing = false});
  @override
  Widget build(BuildContext context) {
    final color = viewing ? C.blue : C.gold;
    return Tooltip(
      message: 'دوس عشان تبدّل بين التليفونين',
      child: InkWell(
        borderRadius: BorderRadius.circular(20),
        onTap: onTap,
        child: Container(
          constraints: const BoxConstraints(maxWidth: 150),
          padding: const EdgeInsets.symmetric(horizontal: 9, vertical: 4),
          decoration: BoxDecoration(
              color: color.withValues(alpha: 0.16),
              borderRadius: BorderRadius.circular(20),
              border: Border.all(color: color.withValues(alpha: 0.5))),
          child: Row(mainAxisSize: MainAxisSize.min, children: [
            Icon(viewing ? Icons.visibility_rounded : Icons.phone_android_rounded, size: 14, color: color),
            const SizedBox(width: 4),
            Flexible(
              child: Text(data.badgeName,
                  maxLines: 1,
                  overflow: TextOverflow.ellipsis,
                  style: TextStyle(fontSize: 11.5, color: color, fontWeight: FontWeight.w700)),
            ),
            const SizedBox(width: 3),
            Icon(Icons.swap_horiz_rounded, size: 15, color: color),
          ]),
        ),
      ),
    );
  }
}

/// شريط فوق في وضع الفرجة على التليفون التاني
class ViewBanner extends StatelessWidget {
  final String name, at;
  final bool partial;
  final VoidCallback onSync, onBack;
  const ViewBanner(
      {super.key, required this.name, required this.at, required this.partial, required this.onSync, required this.onBack});
  @override
  Widget build(BuildContext context) {
    return Container(
      width: double.infinity,
      margin: const EdgeInsets.fromLTRB(12, 4, 12, 6),
      padding: const EdgeInsets.fromLTRB(12, 8, 8, 8),
      decoration: BoxDecoration(
        color: C.blue.withValues(alpha: 0.16),
        borderRadius: BorderRadius.circular(16),
        border: Border.all(color: C.blue, width: 1.3),
      ),
      child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
        Row(children: [
          const Icon(Icons.visibility_rounded, color: C.blue, size: 20),
          const SizedBox(width: 6),
          Expanded(
            child: Text('بتتفرج على $name', maxLines: 1, overflow: TextOverflow.ellipsis,
                style: const TextStyle(fontWeight: FontWeight.w900, color: C.blue)),
          ),
        ]),
        Text('آخر نسخة ${fmtStamp(at)} • تقدر تسجّل مصروف ليه — الباقي فرجة بس', style: const TextStyle(color: C.muted, fontSize: 12)),
        if (partial)
          Text('نسخة قديمة — خلي $name يحدّث التطبيق ويبعت نسخة عشان الأرصدة تبان كاملة',
              style: const TextStyle(color: C.gold, fontSize: 11.5)),
        const SizedBox(height: 4),
        Wrap(spacing: 8, runSpacing: 4, children: [
          OutlinedButton.icon(
            style: OutlinedButton.styleFrom(visualDensity: VisualDensity.compact),
            onPressed: onSync,
            icon: const Icon(Icons.sync_rounded, size: 18),
            label: const Text('تحديث'),
          ),
          FilledButton.icon(
            style: FilledButton.styleFrom(visualDensity: VisualDensity.compact),
            onPressed: onBack,
            icon: const Icon(Icons.phone_android_rounded, size: 18),
            label: const Text('رجوع لتليفوني'),
          ),
        ]),
      ]),
    );
  }
}

/// «تليفون مدام» ← «تليفون مدام» ، «مدام» ← «تليفون مدام»
String phoneWord(String name) => name.startsWith('تليفون') || name.startsWith('التليفون') ? name : 'تليفون $name';

/// وقت نسخة: «27/11 00:38»
String fmtStamp(String at) {
  final w = DateTime.tryParse(at)?.toLocal();
  if (w == null) return '—';
  return '${arDateShort(isoDate(w))} ${two(w.hour)}:${two(w.minute)}';
}

class Pill extends StatelessWidget {
  final String text;
  final Color color;
  const Pill(this.text, {super.key, this.color = C.gold});
  @override
  Widget build(BuildContext context) => Container(
        padding: const EdgeInsets.symmetric(horizontal: 9, vertical: 3),
        decoration: BoxDecoration(
            color: color.withValues(alpha: 0.16),
            borderRadius: BorderRadius.circular(20),
            border: Border.all(color: color.withValues(alpha: 0.5))),
        child: Text(text, style: TextStyle(fontSize: 11.5, color: color, fontWeight: FontWeight.w700)),
      );
}

class MonthSwitcher extends StatelessWidget {
  final String month;
  final ValueChanged<String> onChanged;
  const MonthSwitcher({super.key, required this.month, required this.onChanged});
  @override
  Widget build(BuildContext context) {
    final now = monthKeyOf(DateTime.now());
    final f = monthFirst(month);
    return Container(
      margin: const EdgeInsets.only(bottom: 6),
      decoration: BoxDecoration(color: C.card, borderRadius: BorderRadius.circular(16), border: Border.all(color: C.line)),
      child: Row(children: [
        IconButton(tooltip: 'الشهر اللي فات', onPressed: () => onChanged(shiftMonth(month, -1)), icon: const Icon(Icons.chevron_right_rounded)),
        Expanded(
          child: InkWell(
            onTap: month == now ? null : () => onChanged(now),
            child: Column(children: [
              Text(monthLabel(month), style: const TextStyle(fontSize: 16, fontWeight: FontWeight.w800)),
              Text(month == now ? 'الشهر الحالي (من ١ لـ ${daysInMonth(f.year, f.month)})' : 'دوس هنا ترجع للشهر الحالي',
                  style: const TextStyle(fontSize: 11, color: C.muted)),
            ]),
          ),
        ),
        IconButton(tooltip: 'الشهر الجاي', onPressed: () => onChanged(shiftMonth(month, 1)), icon: const Icon(Icons.chevron_left_rounded)),
      ]),
    );
  }
}

Future<bool> confirmDialog(BuildContext context, String title, String body,
    {String yes = 'أيوه', String no = 'لأ', bool danger = false}) async {
  final r = await showDialog<bool>(
    context: context,
    builder: (c) => AlertDialog(
      title: Text(title, style: const TextStyle(fontWeight: FontWeight.w800, fontSize: 18)),
      content: body.isEmpty ? null : Text(body),
      actions: [
        TextButton(onPressed: () => Navigator.pop(c, false), child: Text(no)),
        FilledButton(
            style: danger ? FilledButton.styleFrom(backgroundColor: C.red, foregroundColor: Colors.white) : null,
            onPressed: () => Navigator.pop(c, true),
            child: Text(yes)),
      ],
    ),
  );
  return r == true;
}

void toast(BuildContext context, String m, {bool bad = false}) {
  ScaffoldMessenger.of(context).hideCurrentSnackBar();
  ScaffoldMessenger.of(context).showSnackBar(SnackBar(
    content: Text(m),
    backgroundColor: bad ? const Color(0xFF7F1D1D) : C.card2,
    duration: Duration(seconds: bad ? 5 : 3),
  ));
}

// ==================== v6: إخفاء الأرصدة (زي المحافظ الإلكترونية) ====================

/// حالة الإخفاء: الأرصدة بتبان «••••••» ولما تدوس على رقم واحد وتكتب الرقم السري يبان هو بس (30 ثانية).
class BalanceGuard extends ChangeNotifier {
  MoneyData? data;
  Future<void> Function()? save;

  /// v12: كل مكان بيتفتح لوحده (رصيده + عملياته) ويفضل باين لحد ما البرنامج يتقفل،
  /// أو لحد ما تدوس على رقم باين من المكان ده فيتخبّى هو بس. الأرقام اللي مش تبع مكان
  /// (الإجمالي، «اتضاف الشهر ده»…) بتتفتح لوحدها بنفس الطريقة.
  final Set<String> _keys = {};
  final Set<String> _places = {};

  /// التليفون اللي بتتفرج عليه ('' = التليفون ده) — عشان فتح «البنك» هنا مايفتحش «البنك» بتاع التاني
  String _scope = '';
  set scope(String v) {
    if (v == _scope) return;
    _scope = v;
    notifyListeners();
  }

  String _pk(String place) => '$_scope|$place';

  bool get enabled => data?.hasPin ?? false;
  bool isShown(String key, [List<String> places = const []]) {
    if (!enabled) return true;
    if (key.isNotEmpty && _keys.contains(key)) return true;
    return places.any((p) => p.isNotEmpty && _places.contains(_pk(p)));
  }

  void attach(MoneyData d, Future<void> Function() onSave) {
    if (!identical(data, d)) hideAll(notify: false, force: true);
    data = d;
    save = onSave;
  }

  void reveal(String key, [List<String> places = const []]) {
    if (places.isNotEmpty) {
      _places.add(_pk(places.first));
    } else if (key.isNotEmpty) {
      _keys.add(key);
    }
    notifyListeners();
  }

  /// دوسة على رقم باين ← يتخبّى المكان ده بس (أو الرقم ده لو مش تبع مكان)
  void hideOne(String key, [List<String> places = const []]) {
    _keys.remove(key);
    for (final p in places) {
      _places.remove(_pk(p));
    }
    notifyListeners();
  }

  /// التنقل والخروج للخلفية مابقوش بيخبّوا. [force] = تخبية كله (تغيير/إلغاء الرقم السري).
  void hideAll({bool notify = true, bool force = false}) {
    if (!force) return;
    if (_keys.isEmpty && _places.isEmpty) return;
    _keys.clear();
    _places.clear();
    if (notify) notifyListeners();
  }

  /// نص فيه مبلغ رصيد (رسالة/تحذير): لو الإخفاء شغال ← نجوم
  String text(int v) => enabled ? '•••••• جنيه' : egp(v);

  /// v10: نفس اللي فوق بس للأرقام من غير «جنيه»
  String num(int v) => enabled ? '••••' : money(v);

  /// v10: مبلغ عملية في رسالة/تأكيد: الصرف باين، الباقي نجوم لو الإخفاء شغال
  String txn(Txn t) => isBalanceTxn(t.type) ? text(t.amount) : egp(t.amount);
}

final balanceGuard = BalanceGuard();

/// يطلب الرقم السري. true = صح.
Future<bool> askPin(BuildContext context, {String title = 'اكتب الرقم السري'}) async {
  final d = balanceGuard.data;
  if (d == null || !d.hasPin) return true;
  final r = await showDialog<bool>(
    context: context,
    barrierDismissible: true,
    builder: (c) => PinPadDialog(title: title, verify: d),
  );
  await balanceGuard.save?.call();
  return r == true;
}

Future<void> revealWithPin(BuildContext context, String key, [List<String> places = const []]) async {
  if (await askPin(context)) balanceGuard.reveal(key, places);
}

/// رقم رصيد: مخفي «••••••» لحد ما تدوس عليه وتكتب الرقم السري (بيبان هو بس)
class MaskedAmount extends StatelessWidget {
  final String keyId;
  final String text;
  final TextStyle? style;
  final bool showIcon;
  /// v10: الأماكن اللي الرقم ده تبعها — فتح المكان بيفتحه، والدوس عليه بيفتح المكان كله
  final List<String> places;
  const MaskedAmount({super.key, required this.keyId, required this.text, this.style, this.showIcon = true, this.places = const []});

  @override
  Widget build(BuildContext context) {
    return ListenableBuilder(
      listenable: balanceGuard,
      builder: (context, _) {
        if (balanceGuard.isShown(keyId, places)) {
          if (!balanceGuard.enabled) return Text(text, style: style);
          return GestureDetector(
            behavior: HitTestBehavior.opaque,
            onTap: () => balanceGuard.hideOne(keyId, places),
            child: Row(mainAxisSize: MainAxisSize.min, children: [
              Text(text, style: style),
              if (showIcon) ...[
                const SizedBox(width: 4),
                Icon(Icons.visibility_off_rounded, size: (style?.fontSize ?? 14) * 0.7, color: C.muted),
              ],
            ]),
          );
        }
        return GestureDetector(
          behavior: HitTestBehavior.opaque,
          onTap: () => revealWithPin(context, keyId, places),
          child: Row(mainAxisSize: MainAxisSize.min, children: [
            Text('••••••', style: (style ?? const TextStyle()).copyWith(letterSpacing: 2)),
            if (showIcon) ...[
              const SizedBox(width: 4),
              Icon(Icons.visibility_rounded, size: (style?.fontSize ?? 14) * 0.7, color: C.gold),
            ],
          ]),
        );
      },
    );
  }
}

/// لوحة أرقام: [verify] = اتأكد من الرقم (بيرجع true)، أو من غيره = اكتب رقم جديد (بيرجع الرقم)
class PinPadDialog extends StatefulWidget {
  final String title;
  final String subtitle;
  final MoneyData? verify;
  const PinPadDialog({super.key, required this.title, this.subtitle = '', this.verify});
  @override
  State<PinPadDialog> createState() => _PinPadDialogState();
}

class _PinPadDialogState extends State<PinPadDialog> {
  String pin = '';
  String msg = '';
  bool bad = false;
  Timer? _tick;

  bool get verifying => widget.verify != null;
  int get maxLen => verifying ? (widget.verify!.pinLen >= 4 ? widget.verify!.pinLen : 6) : 6;

  @override
  void initState() {
    super.initState();
    _checkLock();
  }

  @override
  void dispose() {
    _tick?.cancel();
    super.dispose();
  }

  void _checkLock() {
    final d = widget.verify;
    if (d == null) return;
    final w = d.pinWaitSeconds(DateTime.now());
    _tick?.cancel();
    if (w > 0) {
      setState(() {
        msg = 'غلط 5 مرات — استنى $w ثانية';
        bad = true;
      });
      _tick = Timer.periodic(const Duration(seconds: 1), (_) {
        if (!mounted) return;
        final l = d.pinWaitSeconds(DateTime.now());
        setState(() {
          if (l <= 0) {
            _tick?.cancel();
            msg = '';
            bad = false;
          } else {
            msg = 'غلط 5 مرات — استنى $l ثانية';
          }
        });
      });
    }
  }

  bool get locked => verifying && widget.verify!.pinWaitSeconds(DateTime.now()) > 0;

  void _press(String k) {
    if (locked) return;
    setState(() {
      if (k == '<') {
        if (pin.isNotEmpty) pin = pin.substring(0, pin.length - 1);
      } else if (pin.length < maxLen) {
        pin += k;
      }
      if (!bad || pin.isNotEmpty) msg = locked ? msg : '';
      bad = false;
    });
    if (verifying && pin.length == maxLen) _submit();
  }

  void _submit() {
    if (!verifying) {
      if (!validPin(pin)) {
        setState(() {
          msg = 'الرقم السري من 4 لـ 6 أرقام';
          bad = true;
        });
        return;
      }
      Navigator.pop(context, pin);
      return;
    }
    final r = widget.verify!.tryPin(pin, DateTime.now());
    if (r.state == PinState.ok) {
      Navigator.pop(context, true);
      return;
    }
    HapticFeedback.vibrate();
    setState(() {
      pin = '';
      bad = true;
      msg = r.state == PinState.locked ? 'غلط 5 مرات — استنى ${r.waitSeconds} ثانية' : 'الرقم غلط — فاضل ${r.triesLeft} محاولة';
    });
    balanceGuard.save?.call();
    if (r.state == PinState.locked) _checkLock();
  }

  Widget _key(String k) {
    final icon = k == '<' ? Icons.backspace_outlined : (k == 'ok' ? Icons.check_rounded : null);
    return Padding(
      padding: const EdgeInsets.all(5),
      child: Material(
        color: k == 'ok' ? C.gold.withValues(alpha: 0.22) : C.bg2,
        shape: const CircleBorder(side: BorderSide(color: C.line)),
        child: InkWell(
          customBorder: const CircleBorder(),
          onTap: k.isEmpty ? null : () => k == 'ok' ? _submit() : _press(k),
          child: SizedBox(
            width: 62,
            height: 62,
            child: Center(
              child: icon != null
                  ? Icon(icon, color: k == 'ok' ? C.gold : C.muted)
                  : Text(k, style: const TextStyle(fontSize: 24, fontWeight: FontWeight.w800)),
            ),
          ),
        ),
      ),
    );
  }

  @override
  Widget build(BuildContext context) {
    final dots = verifying ? maxLen : max(4, pin.length);
    return Dialog(
      backgroundColor: C.card,
      shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(26), side: BorderSide(color: C.gold.withValues(alpha: 0.4))),
      child: Padding(
        padding: const EdgeInsets.fromLTRB(18, 20, 18, 14),
        child: Column(mainAxisSize: MainAxisSize.min, children: [
          const Icon(Icons.lock_rounded, color: C.gold, size: 30),
          const SizedBox(height: 6),
          Text(widget.title, textAlign: TextAlign.center, style: const TextStyle(fontSize: 18, fontWeight: FontWeight.w800)),
          if (widget.subtitle.isNotEmpty)
            Padding(
              padding: const EdgeInsets.only(top: 4),
              child: Text(widget.subtitle, textAlign: TextAlign.center, style: const TextStyle(color: C.muted, fontSize: 12.5)),
            ),
          const SizedBox(height: 14),
          Directionality(
            textDirection: TextDirection.ltr,
            child: Row(mainAxisAlignment: MainAxisAlignment.center, children: [
              for (var i = 0; i < dots; i++)
                Container(
                  margin: const EdgeInsets.symmetric(horizontal: 6),
                  width: 14,
                  height: 14,
                  decoration: BoxDecoration(
                    shape: BoxShape.circle,
                    color: i < pin.length ? (bad ? C.red : C.gold) : Colors.transparent,
                    border: Border.all(color: bad ? C.red : C.gold, width: 1.6),
                  ),
                ),
            ]),
          ),
          SizedBox(
            height: 26,
            child: Center(
              child: Text(msg, style: TextStyle(color: bad ? C.red : C.muted, fontSize: 12.5, fontWeight: FontWeight.w700)),
            ),
          ),
          Directionality(
            textDirection: TextDirection.ltr,
            child: Column(mainAxisSize: MainAxisSize.min, children: [
              for (final row in [
                ['1', '2', '3'],
                ['4', '5', '6'],
                ['7', '8', '9'],
                [verifying ? '' : 'ok', '0', '<'],
              ])
                Row(mainAxisSize: MainAxisSize.min, children: [for (final k in row) _key(k)]),
            ]),
          ),
          TextButton(onPressed: () => Navigator.pop(context), child: const Text('إلغاء')),
        ]),
      ),
    );
  }
}

/// رقم سري جديد: يتكتب مرتين. null = اتلغى.
Future<String?> askNewPin(BuildContext context) async {
  final a = await showDialog<String>(
      context: context, builder: (c) => const PinPadDialog(title: 'رقم سري جديد', subtitle: 'من 4 لـ 6 أرقام'));
  if (a == null || !context.mounted) return null;
  final b = await showDialog<String>(
      context: context, builder: (c) => const PinPadDialog(title: 'اكتبه تاني للتأكيد'));
  if (b == null || !context.mounted) return null;
  if (a != b) {
    toast(context, 'الرقمين مش زي بعض — جرّب تاني', bad: true);
    return null;
  }
  return a;
}

Future<String?> askText(BuildContext context, String title, {String initial = '', String hint = '', bool allowEmpty = false}) async {
  final ctl = TextEditingController(text: initial);
  final r = await showDialog<String>(
    context: context,
    builder: (c) => AlertDialog(
      title: Text(title, style: const TextStyle(fontWeight: FontWeight.w800, fontSize: 18)),
      content: TextField(
        controller: ctl,
        autofocus: true,
        decoration: InputDecoration(hintText: hint),
        onSubmitted: (v) => Navigator.pop(c, v),
      ),
      actions: [
        TextButton(onPressed: () => Navigator.pop(c), child: const Text('إلغاء')),
        FilledButton(onPressed: () => Navigator.pop(c, ctl.text), child: const Text('حفظ')),
      ],
    ),
  );
  if (r == null) return null;
  if (!allowEmpty && r.trim().isEmpty) return null;
  return r.trim();
}

// ---------- التقويم العربي (السبت أول الأسبوع) ----------

const List<String> kCalHeads = ['سبت', 'حد', 'اتنين', 'تلات', 'أربع', 'خميس', 'جمعة'];

/// مكان اليوم الأول في الشهر لو السبت أول عمود (السبت=0 … الجمعة=6)
int saturdayFirstLead(DateTime firstOfMonth) => (firstOfMonth.weekday + 1) % 7;

Future<DateTime?> pickArabicDate(BuildContext context, DateTime initial, {bool Function(DateTime d)? hasRecords}) =>
    showDialog<DateTime>(context: context, builder: (_) => MoneyCalendar(initial: initial, hasRecords: hasRecords));

class MoneyCalendar extends StatefulWidget {
  final DateTime initial;
  final bool Function(DateTime d)? hasRecords;
  const MoneyCalendar({super.key, required this.initial, this.hasRecords});
  @override
  State<MoneyCalendar> createState() => _MoneyCalendarState();
}

class _MoneyCalendarState extends State<MoneyCalendar> {
  late DateTime picked;
  late DateTime month;
  @override
  void initState() {
    super.initState();
    picked = DateTime(widget.initial.year, widget.initial.month, widget.initial.day);
    month = DateTime(picked.year, picked.month);
  }

  @override
  Widget build(BuildContext context) {
    final now = DateTime.now();
    final today = DateTime(now.year, now.month, now.day);
    final dim = daysInMonth(month.year, month.month);
    final lead = saturdayFirstLead(DateTime(month.year, month.month, 1));
    final cells = <DateTime?>[
      for (var i = 0; i < lead; i++) null,
      for (var d = 1; d <= dim; d++) DateTime(month.year, month.month, d),
    ];
    while (cells.length % 7 != 0) {
      cells.add(null);
    }
    return Dialog(
      insetPadding: const EdgeInsets.symmetric(horizontal: 14, vertical: 24),
      child: SingleChildScrollView(
        padding: const EdgeInsets.fromLTRB(14, 16, 14, 10),
        child: Column(mainAxisSize: MainAxisSize.min, crossAxisAlignment: CrossAxisAlignment.stretch, children: [
          const Text('اختار اليوم', style: TextStyle(fontSize: 13, color: C.muted)),
          Text('${arabicWeekdays[picked.weekday - 1]} ${arDate(picked)}',
              style: const TextStyle(fontSize: 21, fontWeight: FontWeight.w800, color: C.gold)),
          const Divider(height: 20, color: C.line),
          Row(children: [
            IconButton(onPressed: () => setState(() => month = DateTime(month.year, month.month - 1)), icon: const Icon(Icons.chevron_right_rounded)),
            Expanded(
                child: Text('${arabicMonths[month.month - 1]} ${month.year}',
                    textAlign: TextAlign.center, style: const TextStyle(fontSize: 16, fontWeight: FontWeight.w800))),
            IconButton(onPressed: () => setState(() => month = DateTime(month.year, month.month + 1)), icon: const Icon(Icons.chevron_left_rounded)),
          ]),
          Row(
              children: kCalHeads
                  .map((h) => Expanded(
                      child: Center(
                          child: Text(h,
                              style: TextStyle(
                                  fontSize: 12, fontWeight: FontWeight.w700, color: h == 'جمعة' ? C.muted.withValues(alpha: 0.6) : C.muted)))))
                  .toList()),
          const SizedBox(height: 6),
          for (var w = 0; w < cells.length ~/ 7; w++)
            Row(children: [for (var i = 0; i < 7; i++) Expanded(child: _cell(cells[w * 7 + i], today))]),
          const SizedBox(height: 6),
          Row(children: [
            TextButton(
                onPressed: () => setState(() {
                      picked = today;
                      month = DateTime(today.year, today.month);
                    }),
                child: const Text('النهارده')),
            const Spacer(),
            TextButton(onPressed: () => Navigator.pop(context), child: const Text('إلغاء')),
            const SizedBox(width: 4),
            FilledButton(onPressed: () => Navigator.pop(context, picked), child: const Text('موافق')),
          ]),
        ]),
      ),
    );
  }

  Widget _cell(DateTime? d, DateTime today) {
    if (d == null) return const SizedBox(height: 44);
    final sel = d == picked;
    final isToday = d == today;
    final has = widget.hasRecords?.call(d) ?? false;
    return SizedBox(
      height: 44,
      child: Center(
        child: InkWell(
          customBorder: const CircleBorder(),
          onTap: () => setState(() => picked = d),
          child: Container(
            width: 38,
            height: 38,
            alignment: Alignment.center,
            decoration: BoxDecoration(
              shape: BoxShape.circle,
              color: sel ? C.gold : (has ? C.emerald.withValues(alpha: 0.18) : null),
              border: Border.all(
                  color: sel ? C.gold : (isToday ? C.text : (has ? C.emerald.withValues(alpha: 0.6) : Colors.transparent)),
                  width: isToday ? 2 : 1.2),
            ),
            child: Text('${d.day}',
                style: TextStyle(
                    fontSize: 15,
                    fontWeight: sel || isToday ? FontWeight.w800 : FontWeight.normal,
                    color: sel ? const Color(0xFF231A00) : C.text)),
          ),
        ),
      ),
    );
  }
}

// ---------- اختيار المكان (إجباري، وظاهر رصيده) ----------

class PlaceField extends StatelessWidget {
  final MoneyData data;
  final String? placeId;
  final String label;
  final bool incoming;
  final String? errorText;
  final String? excludeId;
  final String? replacingTxnId;
  final ValueChanged<String> onPicked;
  const PlaceField({
    super.key,
    required this.data,
    required this.placeId,
    required this.label,
    required this.onPicked,
    this.incoming = false,
    this.errorText,
    this.excludeId,
    this.replacingTxnId,
  });

  @override
  Widget build(BuildContext context) {
    final p = placeId == null ? null : data.placeById(placeId!);
    final bal = p == null ? 0 : data.balanceOf(p.id, excludeTxnId: replacingTxnId);
    final err = errorText != null;
    return Column(crossAxisAlignment: CrossAxisAlignment.stretch, children: [
      Row(children: [
        Icon(incoming ? Icons.south_west_rounded : Icons.north_east_rounded, size: 16, color: incoming ? C.emerald : C.red),
        const SizedBox(width: 4),
        Text(label, style: TextStyle(fontSize: 13.5, fontWeight: FontWeight.w800, color: err ? C.red : C.text)),
      ]),
      const SizedBox(height: 6),
      InkWell(
        borderRadius: BorderRadius.circular(16),
        onTap: () async {
          final id = await pickPlace(context, data, title: label, excludeId: excludeId, replacingTxnId: replacingTxnId);
          if (id != null) onPicked(id);
        },
        child: Container(
          padding: const EdgeInsets.symmetric(horizontal: 14, vertical: 12),
          decoration: BoxDecoration(
            color: C.bg2,
            borderRadius: BorderRadius.circular(16),
            border: Border.all(color: err ? C.red : (p == null ? C.line : placeColor(p.kind)), width: 1.4),
          ),
          child: Row(children: [
            Icon(p == null ? Icons.help_outline_rounded : placeIcon(p.kind), color: p == null ? C.muted : placeColor(p.kind)),
            const SizedBox(width: 10),
            Expanded(
              child: Text(p?.name ?? 'دوس واختار المكان',
                  style: TextStyle(fontSize: 16, fontWeight: FontWeight.w800, color: p == null ? C.muted : C.text)),
            ),
            if (p != null)
              Column(crossAxisAlignment: CrossAxisAlignment.end, children: [
                const Text('الرصيد دلوقتي', style: TextStyle(fontSize: 10.5, color: C.muted)),
                MaskedAmount(
                    keyId: 'field:${data.phoneId}:${p.id}',
                    places: [p.id],
                    text: egp(bal),
                    style: TextStyle(fontWeight: FontWeight.w800, color: bal < 0 ? C.red : C.emerald)),
              ]),
            const SizedBox(width: 6),
            const Icon(Icons.expand_more_rounded, color: C.muted),
          ]),
        ),
      ),
      if (err)
        Padding(padding: const EdgeInsets.only(top: 4, right: 6), child: Text(errorText!, style: const TextStyle(color: C.red, fontSize: 12))),
    ]);
  }
}

Future<String?> pickPlace(BuildContext context, MoneyData d, {required String title, String? excludeId, String? replacingTxnId}) {
  final list = d.activePlaces.where((p) => p.id != excludeId).toList();
  return showModalBottomSheet<String>(
    context: context,
    isScrollControlled: true,
    builder: (c) => SafeArea(
      child: Padding(
        padding: const EdgeInsets.fromLTRB(16, 18, 16, 12),
        child: Column(mainAxisSize: MainAxisSize.min, crossAxisAlignment: CrossAxisAlignment.stretch, children: [
          Text(title, style: const TextStyle(fontSize: 18, fontWeight: FontWeight.w800)),
          const SizedBox(height: 10),
          if (list.isEmpty)
            const Padding(padding: EdgeInsets.all(12), child: Text('مفيش أماكن — ضيف مكان من الإعدادات', style: TextStyle(color: C.muted))),
          Flexible(
            child: ListView(shrinkWrap: true, children: [
              for (final p in list)
                Padding(
                  padding: const EdgeInsets.only(bottom: 8),
                  child: ListTile(
                    shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(16), side: const BorderSide(color: C.line)),
                    tileColor: C.card,
                    leading: CircleAvatar(
                        backgroundColor: placeColor(p.kind).withValues(alpha: 0.18), child: Icon(placeIcon(p.kind), color: placeColor(p.kind))),
                    title: Text(p.name, style: const TextStyle(fontWeight: FontWeight.w800)),
                    trailing: Builder(builder: (_) {
                      final b = d.balanceOf(p.id, excludeTxnId: replacingTxnId);
                      return MaskedAmount(
                          keyId: 'pick:${d.phoneId}:${p.id}',
                          places: [p.id],
                          text: egp(b),
                          style: TextStyle(fontWeight: FontWeight.w800, color: b < 0 ? C.red : C.emerald));
                    }),
                    onTap: () => Navigator.pop(c, p.id),
                  ),
                ),
            ]),
          ),
        ]),
      ),
    ),
  );
}

// ---------- كارت عملية ----------

/// v6: «سجّلها <اسم التليفون>» (+ «لسه ماوصلتش» لو لسه ماوصلتش للتليفون التاني)
class AuthorChip extends StatelessWidget {
  final Txn t;
  const AuthorChip({super.key, required this.t});
  @override
  Widget build(BuildContext context) {
    final who = t.authorName.isEmpty ? 'التليفون التاني' : t.authorName;
    return Wrap(spacing: 6, runSpacing: 4, children: [
      Container(
        padding: const EdgeInsets.symmetric(horizontal: 8, vertical: 2),
        decoration: BoxDecoration(color: C.mine.withValues(alpha: 0.18), borderRadius: BorderRadius.circular(20), border: Border.all(color: C.mine)),
        child: Row(mainAxisSize: MainAxisSize.min, children: [
          const Icon(Icons.edit_rounded, size: 12, color: C.mine),
          const SizedBox(width: 4),
          Text('سجّلها $who', style: const TextStyle(fontSize: 11.5, color: C.mine, fontWeight: FontWeight.w800)),
        ]),
      ),
      if (t.pending)
        Container(
          padding: const EdgeInsets.symmetric(horizontal: 8, vertical: 2),
          decoration: BoxDecoration(borderRadius: BorderRadius.circular(20), border: Border.all(color: C.muted)),
          child: const Row(mainAxisSize: MainAxisSize.min, children: [
            Icon(Icons.schedule_rounded, size: 12, color: C.muted),
            SizedBox(width: 4),
            Text('لسه ماوصلتش', style: TextStyle(fontSize: 11.5, color: C.muted, fontWeight: FontWeight.w700)),
          ]),
        ),
    ]);
  }
}

class TxnTile extends StatelessWidget {
  final MoneyData data;
  final Txn t;
  final VoidCallback? onTap;
  final VoidCallback? onLongPress;
  final List<TxnItem>? hits; // في البحث: الأصناف اللي طابقت
  const TxnTile({super.key, required this.data, required this.t, this.onTap, this.onLongPress, this.hits});

  String title() {
    switch (t.type) {
      case tExpense:
        if (t.category.isNotEmpty) return t.category;
        if (t.items.isNotEmpty) return t.items.take(3).map((x) => x.name).join(' • ');
        return 'مصروف ${t.group}'.trim();
      case tBill:
        return 'فاتورة ${t.category}';
      case tWithdraw:
        return t.category.isNotEmpty ? 'سحب • ${t.category}' : 'سحب';
      case tAdd:
        return 'إضافة رصيد';
      case tTransfer:
        return 'تحويل';
      case tAdvance:
        return 'سلفة لـ ${data.personName(t.personId)}';
      case tRepay:
        return 'رد سلفة من ${data.personName(t.personId)}';
      case tToPhone:
        return 'اتحول لـ ${data.otherName}';
      case tFromPhone:
        return 'استلام من ${data.otherName}';
      case tTrustIn:
        return 'أمانة من ${data.personName(t.personId)}';
      case tTrustPay:
        return '${t.category.isEmpty ? 'دفع' : 'فاتورة ${t.category}'} • على ${data.personName(t.personId)}';
      case tTrustBack:
        return 'رجّعت باقي أمانة ${data.personName(t.personId)}';
      case tSave:
        return 'تحويش • ${data.goalById(t.refId)?.name ?? ''}';
      case tUnsave:
        return 'سحب من تحويش ${data.goalById(t.refId)?.name ?? ''}';
      case tJamPay:
        return 'قسط جمعية ${data.jamiyaById(t.refId)?.name ?? ''}';
      case tJamGet:
        return 'قبضت جمعية ${data.jamiyaById(t.refId)?.name ?? ''}';
    }
    return kTypeLabels[t.type] ?? t.type;
  }

  @override
  Widget build(BuildContext context) {
    final col = typeColor(t.type);
    final sub = <String>[
      arDateShort(t.date),
      if (t.type == tTransfer)
        '${data.placeName(t.placeId)} ← ${data.placeName(t.toPlaceId)}'
      else
        (isOut(t.type) ? 'من ${data.placeName(t.placeId)}' : 'لـ ${data.placeName(t.placeId)}'),
      if ((t.type == tExpense || t.type == tWithdraw) && t.group.isNotEmpty) t.group,
      if ((t.type == tExpense || t.type == tWithdraw || t.type == tBill) && t.personId.isNotEmpty) data.personName(t.personId),
    ];
    final inc = t.type == tAdd || t.type == tRepay || t.type == tFromPhone || t.type == tTrustIn || t.type == tUnsave || t.type == tJamGet;
    return Padding(
      padding: const EdgeInsets.only(bottom: 8),
      child: Material(
        color: C.card,
        borderRadius: BorderRadius.circular(18),
        child: InkWell(
          borderRadius: BorderRadius.circular(18),
          onTap: onTap,
          onLongPress: onLongPress,
          child: Container(
            padding: const EdgeInsets.all(12),
            decoration: BoxDecoration(
                borderRadius: BorderRadius.circular(18),
                color: t.byOther ? C.mine.withValues(alpha: t.pending ? 0.07 : 0.10) : null,
                border: Border.all(color: t.byOther ? C.mine.withValues(alpha: 0.85) : C.line, width: t.byOther ? 1.4 : 1)),
            child: Row(children: [
              Container(
                width: 42,
                height: 42,
                decoration: BoxDecoration(color: col.withValues(alpha: 0.16), borderRadius: BorderRadius.circular(13)),
                child: Icon(typeIcon(t.type), color: col),
              ),
              const SizedBox(width: 12),
              Expanded(
                child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
                  Text(title(), style: const TextStyle(fontSize: 15, fontWeight: FontWeight.w800), maxLines: 1, overflow: TextOverflow.ellipsis),
                  const SizedBox(height: 2),
                  Text(sub.join(' • '), style: const TextStyle(fontSize: 12, color: C.muted), maxLines: 1, overflow: TextOverflow.ellipsis),
                  if (hits != null && hits!.isNotEmpty)
                    Padding(
                      padding: const EdgeInsets.only(top: 2),
                      child: Text(
                        hits!.map((e) => e.amount == null ? '${e.name} (من غير مبلغ)' : '${e.name} ${egp(e.amount!)}').join(' • '),
                        style: const TextStyle(fontSize: 13, color: C.gold, fontWeight: FontWeight.w800),
                      ),
                    ),
                  if (t.items.isNotEmpty)
                    Padding(
                      padding: const EdgeInsets.only(top: 2),
                      child: Text(
                        'الأصناف: ${t.itemsLine}${t.itemsRemainder > 0 ? ' • من غير تفصيل ${money(t.itemsRemainder)}' : ''}',
                        style: const TextStyle(fontSize: 12, color: C.text),
                        maxLines: 3,
                        overflow: TextOverflow.ellipsis,
                      ),
                    ),
                  if (t.note.isNotEmpty) Text(t.note, style: const TextStyle(fontSize: 12, color: C.text), maxLines: 4, overflow: TextOverflow.ellipsis),
                  if (t.byOther) Padding(padding: const EdgeInsets.only(top: 4), child: AuthorChip(t: t)),
                  if (t.photo.isNotEmpty)
                    const Padding(
                        padding: EdgeInsets.only(top: 2),
                        child: Row(children: [
                          Icon(Icons.photo_rounded, size: 14, color: C.gold),
                          SizedBox(width: 4),
                          Text('فيه صورة إيصال', style: TextStyle(fontSize: 11.5, color: C.gold)),
                        ])),
                ]),
              ),
              const SizedBox(width: 8),
              Builder(builder: (context) {
                final txt = t.type == tTransfer ? money(t.amount) : (inc ? '+${money(t.amount)}' : '-${money(t.amount)}');
                final st = TextStyle(fontSize: 16, fontWeight: FontWeight.w900, color: t.type == tTransfer ? C.blue : (inc ? C.emerald : C.text));
                // v10: إضافة/سحب/تحويل/أمانة/تحويش… مخفية لحد ما تفتح مكانها بالرقم السري
                if (!isBalanceTxn(t.type)) return Text(txt, style: st);
                return MaskedAmount(keyId: 'txn:${t.id}', places: txnPlaces(t), text: txt, showIcon: false, style: st);
              }),
            ]),
          ),
        ),
      ),
    );
  }
}

// ==================== تسجيل / تعديل عملية ====================

// ==================== v7: تسجيل المصروف بالصوت — تحليل الكلام ====================
// الكلام بيتحول لكتابة بخدمة الكلام اللي على الموبايل (Google)، وهنا بنفهم منه
// المبلغ والمكان والنوع والبند والشخص والأصناف. مفيش أي حفظ لوحده:
// الخانات بتتملى بس، وانت تراجع وتدوس «سجّل» بنفسك. الصوت نفسه مش بيتحفظ.
// VOICE-PARSER-BEGIN

class VoiceItem {
  final String name;
  final int? amount; // بالقروش (null = من غير مبلغ)
  const VoiceItem(this.name, [this.amount]);
  @override
  String toString() => amount == null ? name : '$name=$amount';
}

class VoicePlace {
  final String id, name, kind;
  const VoicePlace(this.id, this.name, this.kind);
}

class VoicePerson {
  final String id, name;
  const VoicePerson(this.id, this.name);
}

class VoiceExpense {
  String text = '';
  int? amount; // بالقروش
  String? placeId;
  String? group;
  String? category;
  String? personId;
  int? dayOffset; // 0 النهارده، -1 امبارح، -2 أول امبارح
  final List<VoiceItem> items = [];
}

const Map<String, int> _vUnits = {
  'واحد': 1, 'واحده': 1, 'اتنين': 2, 'اثنين': 2, 'اتنان': 2, 'اثنان': 2,
  'تلاته': 3, 'ثلاثه': 3, 'تلات': 3, 'ثلاث': 3, 'اربعه': 4, 'اربع': 4,
  'خمسه': 5, 'خمس': 5, 'سته': 6, 'سبعه': 7, 'سبع': 7, 'تمانيه': 8, 'ثمانيه': 8, 'تمانه': 8,
  'تسعه': 9, 'تسع': 9, 'عشره': 10, 'عشر': 10,
  'حداشر': 11, 'احداشر': 11, 'اتناشر': 12, 'اطناشر': 12, 'تلتاشر': 13, 'تلطاشر': 13,
  'اربعتاشر': 14, 'اربعطاشر': 14, 'خمستاشر': 15, 'خمسطاشر': 15, 'ستاشر': 16, 'سطاشر': 16,
  'سبعتاشر': 17, 'سبعطاشر': 17, 'تمنتاشر': 18, 'تمنطاشر': 18, 'تسعتاشر': 19, 'تسعطاشر': 19,
  'عشرين': 20, 'تمنين': 80, 'عشرون': 20, 'تلاتين': 30, 'ثلاثين': 30, 'اربعين': 40, 'خمسين': 50,
  'ستين': 60, 'سبعين': 70, 'تمانين': 80, 'ثمانين': 80, 'تسعين': 90,
};
const Map<String, int> _vHundreds = {
  'ميه': 100, 'مايه': 100, 'مائه': 100, 'ميتين': 200, 'مئتين': 200, 'مايتين': 200,
  'تلتميه': 300, 'تلاتميه': 300, 'ثلاثمائه': 300, 'ثلاثميه': 300,
  'ربعميه': 400, 'اربعميه': 400, 'اربعمائه': 400, 'خمسميه': 500, 'خمسمائه': 500,
  'ستميه': 600, 'ستمائه': 600, 'سبعميه': 700, 'سبعمائه': 700,
  'تمنميه': 800, 'تمانميه': 800, 'ثمانمائه': 800, 'تسعميه': 900, 'تسعمائه': 900,
};
const Map<String, int> _vThousands = {
  'الفين': 2000, 'الفان': 2000, 'تلاتلاف': 3000, 'تلتلاف': 3000, 'تلات تلاف': 3000,
  'اربعتلاف': 4000, 'اربعةالاف': 4000, 'خمستلاف': 5000, 'ستلاف': 6000, 'سبعتلاف': 7000,
  'تمنتلاف': 8000, 'تسعتلاف': 9000, 'عشرتلاف': 10000,
};
const Set<String> _vThousandWord = {'الف', 'الاف', 'تلاف', 'آلاف'};
const Set<String> _vCurrency = {'جنيه', 'جنيهات', 'جنيها', 'الجنيه', 'ج', 'جم', 'جنية', 'جني', 'جنى', 'الجني', 'pound', 'pounds', 'egp', 'le'};
const Set<String> _vQtyUnits = {
  'كيلو', 'كيلوه', 'كيلوين', 'كيلوات', 'جرام', 'جرامات', 'لتر', 'لترات', 'علبه', 'علب', 'كرتونه', 'كراتين',
  'باكو', 'باكوات', 'رغيف', 'ارغفه', 'زجاجه', 'ازازه', 'ازايز', 'حته', 'حتت', 'كيس', 'اكياس', 'طبق', 'اطباق',
  'دسته', 'نص', 'ربع', 'قطعه', 'كوبايه', 'شريط', 'شرايط', 'عبوه', 'متر', 'وجبه', 'وجبات', 'فرخه', 'فراخ',
};
const Set<String> _vTotalWords = {'الكل', 'كله', 'كلهم', 'المجموع', 'مجموع', 'اجمالي', 'الاجمالي', 'حوالي', 'بحوالي', 'المبلغ', 'الحساب', 'حسابهم'};
const Set<String> _vPayVerbs = {'دفعت', 'دفعنا', 'صرفت', 'صرفنا', 'سحبت', 'حاسبت', 'ادفع', 'اتدفع'};
const Set<String> _vSkip = {
  'اشتريت', 'اشتريتلي', 'اشترينا', 'اشتري', 'شريت', 'شرينا', 'جبت', 'جبنا', 'جيبت', 'دفعت', 'دفعنا', 'صرفت', 'صرفنا',
  'سجل', 'سجلي', 'اديت', 'اديته', 'اديتها', 'ادفعت', 'اكتب', 'مصروف', 'مصاريف', 'صرف', 'يعني', 'كمان', 'برضه', 'بس', 'ده', 'دي', 'دول', 'حق', 'تمن', 'سعر',
  'يا', 'اه', 'ايوه', 'طيب', 'كده', 'حاجه', 'حاجات', 'شويه', 'العيال', 'الولاد', 'العيله', 'الاولاد', 'انا', 'ليا', 'لنفسي',
};
const Set<String> _vClose = {
  'من', 'في', 'على', 'علي', 'ع', 'عشان', 'علشان', 'ل', 'لل', 'عند', 'مع', 'و', 'بتوع', 'بتاع', 'بتاعه', 'بتاعت', 'ب', 'او', 'ولا',
};
const Set<String> _vKeepWaw = {'ورق', 'ورد', 'وقود', 'وجبه', 'وسط', 'ولاعه', 'وش', 'وسخ', 'ورنيش', 'وايت', 'وافل'};

String _vKey(String t) {
  var s = normalizeAr(t);
  if (s.startsWith('ال') && s.length > 3) s = s.substring(2);
  return s;
}

/// أشكال الكلمة من غير حروف الجر اللي بتلزق فيها (للبيت، بالكاش، لمحمد، والجبنه...)
List<String> _vVariants(String t) {
  final n = normalizeAr(t);
  final out = <String>{_vKey(n)};
  if (n.startsWith('لل') && n.length > 3) out.add(_vKey(n.substring(2)));
  if (n.startsWith('بال') && n.length > 4) out.add(_vKey(n.substring(3)));
  if (n.startsWith('وال') && n.length > 4) out.add(_vKey(n.substring(3)));
  if (n.startsWith('عال') && n.length > 4) out.add(_vKey(n.substring(3)));
  for (final p in ['ب', 'ل', 'و', 'ف']) {
    if (n.startsWith(p) && n.length > 2) out.add(_vKey(n.substring(1)));
  }
  return out.toList();
}

/// النص بعد التنضيف: أرقام عربي ← إنجليزي، «بـ85» ← «ب 85»، من غير علامات.
List<String> voiceTokens(String raw) {
  const ar = '٠١٢٣٤٥٦٧٨٩';
  const fa = '۰۱۲۳۴۵۶۷۸۹';
  final b = StringBuffer();
  for (final ch in raw.split('')) {
    final i = ar.indexOf(ch), j = fa.indexOf(ch);
    if (i >= 0) {
      b.write(i);
    } else if (j >= 0) {
      b.write(j);
    } else if (ch == '٫') {
      b.write('.');
    } else {
      b.write(ch);
    }
  }
  var s = b.toString().replaceAll(RegExp('[\u200e\u200f\u200b\u0640\u00a0]'), ' ');
  s = s.replaceAllMapped(RegExp(r'(\d),(\d{3})'), (m) => '${m[1]}${m[2]}');
  s = s.replaceAllMapped(RegExp(r'(\d)\.(?!\d)'), (m) => '${m[1]} ');
  s = s.replaceAll(RegExp(r'[،,؛;:!?؟«»"()\[\]\-–_/\\]'), ' ');
  s = s.replaceAll(RegExp(r'(?<!\d)\.|\.(?!\d)'), ' ');
  s = s.replaceAllMapped(RegExp(r'([^\d\s.])(\d)'), (m) => '${m[1]} ${m[2]}');
  s = s.replaceAllMapped(RegExp(r'(\d)([^\d\s.])'), (m) => '${m[1]} ${m[2]}');
  return s.trim().split(RegExp(r'\s+')).where((t) => t.isNotEmpty).toList();
}

bool _vIsDigits(String t) => RegExp(r'^\d+(\.\d+)?$').hasMatch(t);

bool _vIsNumWord(String n) =>
    _vUnits.containsKey(n) || _vHundreds.containsKey(n) || _vThousands.containsKey(n) || _vThousandWord.contains(n);

class _VNum {
  final double value;
  final int start, end; // end = أول كلمة بعد الرقم
  final bool words; // اتقال بالكلام مش أرقام
  final bool bPrefix; // «بعشرين» لازقة فيها الباء
  _VNum(this.value, this.start, this.end, this.words, this.bPrefix);
}

/// رقم بيبدأ عند i (أرقام أو كلام: «مية وخمسين»، «ألف ونص»، «2 ألف»)
_VNum? _vNumberAt(List<String> n, int i) {
  double total = 0, cur = 0;
  int lastMag = 1;
  var j = i;
  var any = false, words = false, bPre = false;
  while (j < n.length) {
    var t = n[j];
    var w = t;
    // v8: «وتلاتين جنيه جبنة» / «وبخمسة وستين» — الواو اللي بتوصل صنف بالتاني
    if (j == i && !_vIsDigits(t) && t.length > 2 && t.startsWith('و') &&
        (_vIsNumWord(t.substring(1)) || (t.startsWith('وب') && _vIsNumWord(t.substring(2))))) {
      t = t.substring(1);
      w = t;
    }
    if (j == i && !_vIsDigits(t) && t.startsWith('ب') && _vIsNumWord(t.substring(1))) {
      w = t.substring(1);
      bPre = true;
    }
    if (any) {
      // «و» بين الأرقام: «مية و خمسين» / «وخمسين» / «ونص»
      if (w == 'و' && j + 1 < n.length && (_vIsNumWord(n[j + 1]) || _vIsDigits(n[j + 1]) || n[j + 1] == 'نص' || n[j + 1] == 'ربع')) {
        j++;
        continue;
      }
      if (w.startsWith('و') && w.length > 1) {
        final r = w.substring(1);
        if (_vIsNumWord(r) || r == 'نص' || r == 'ربع') w = r;
      }
      if (w == 'نص' || w == 'ربع') {
        final f = w == 'نص' ? 0.5 : 0.25;
        if (lastMag >= 1000) {
          total += 1000 * f;
        } else if (lastMag >= 100) {
          cur += 100 * f;
        } else {
          cur += f;
        }
        j++;
        break;
      }
    }
    if (_vIsDigits(w)) {
      if (any && !words) break; // رقمين ورا بعض = حاجتين مختلفين
      cur += double.parse(w);
      any = true;
      lastMag = 1;
      j++;
      continue;
    }
    final u = _vUnits[w];
    if (u != null) {
      cur += u;
      any = true;
      words = true;
      lastMag = 1;
      j++;
      continue;
    }
    final h = _vHundreds[w];
    if (h != null) {
      if (h == 100 && cur > 0 && cur < 10) {
        cur = cur * 100; // «تلات مية»
      } else {
        cur += h;
      }
      any = true;
      words = true;
      lastMag = 100;
      j++;
      continue;
    }
    final th = _vThousands[w];
    if (th != null) {
      total += th;
      any = true;
      words = true;
      lastMag = 1000;
      j++;
      continue;
    }
    if (_vThousandWord.contains(w)) {
      total += (cur == 0 ? 1 : cur) * 1000;
      cur = 0;
      any = true;
      words = true;
      lastMag = 1000;
      j++;
      continue;
    }
    break;
  }
  if (!any) return null;
  return _VNum(total + cur, i, j, words, bPre);
}

/// يدوّر على اسم (كلمة أو أكتر) جوه الكلام — من غير ما يفرق في الهمزات/التاء المربوطة/«ال»/«لل»/«بال».
int _vMatchAt(List<String> toks, List<bool> used, int i, String name) {
  final parts = cleanLabel(name).split(' ').where((x) => x.isNotEmpty).map(_vKey).toList();
  if (parts.isEmpty || i + parts.length > toks.length) return 0;
  for (var k = 0; k < parts.length; k++) {
    if (used[i + k]) return 0;
    final vs = k == 0 ? _vVariants(toks[i + k]) : [_vKey(toks[i + k]), ..._vVariants(toks[i + k])];
    if (!vs.contains(parts[k])) return 0;
  }
  return parts.length;
}

/// أول مكان لأي اسم من الأسماء (الأطول الأول). بيرجّع (الاسم، البداية، الطول)
(String, int, int)? _vFind(List<String> toks, List<bool> used, Iterable<String> names) {
  final sorted = names.where((x) => cleanLabel(x).isNotEmpty).toList()
    ..sort((a, b) => cleanLabel(b).split(' ').length.compareTo(cleanLabel(a).split(' ').length) != 0
        ? cleanLabel(b).split(' ').length.compareTo(cleanLabel(a).split(' ').length)
        : cleanLabel(b).length.compareTo(cleanLabel(a).length));
  for (final nm in sorted) {
    for (var i = 0; i < toks.length; i++) {
      final l = _vMatchAt(toks, used, i, nm);
      if (l > 0) return (nm, i, l);
    }
  }
  return null;
}

void _vMark(List<bool> used, int s, int l) {
  for (var k = s; k < s + l && k < used.length; k++) {
    used[k] = true;
  }
}

/// كلمات بتدل على نوع المكان لو اسمه ما اتقالش («من المحفظة»، «بالفيزا»، «كاش»)
const List<(String, String, bool)> _vKindWords = [
  // (الكلمة، النوع، لازم قبلها «من/ب»)
  ('فودافون كاش', kPlaceWallet, false), ('اتصالات كاش', kPlaceWallet, false), ('اورنج كاش', kPlaceWallet, false),
  ('وي باي', kPlaceWallet, false), ('انستا باي', kPlaceWallet, false), ('انستاباي', kPlaceWallet, false),
  ('محفظه', kPlaceWallet, false), ('محفظتي', kPlaceWallet, false), ('instapay', kPlaceWallet, false),
  ('بنك', kPlaceBank, false), ('فيزا', kPlaceBank, false), ('ماستر كارد', kPlaceBank, false), ('الكريديت', kPlaceBank, false),
  ('كارت', kPlaceBank, true), ('حساب', kPlaceBank, true), ('ATM', kPlaceBank, false),
  ('كاش', kPlaceCash, false), ('نقدي', kPlaceCash, false), ('نقدا', kPlaceCash, false), ('كاشي', kPlaceCash, false),
];

/// تخمين البند من كلمات معروفة (بيتختار بس لو البند موجود عندك فعلًا)
const List<(List<String>, List<(String, String)>)> _vCatHints = [
  (['تاكسي', 'اوبر', 'كريم', 'ميكروباص', 'مشروع', 'اتوبيس', 'مترو', 'توكتوك', 'بنزين', 'سولار', 'ركنه', 'مواصلات'],
      [(kGroupPersonal, 'مواصلات'), (kGroupWork, 'مواصلات شغل')]),
  (['دوا', 'دواء', 'ادويه', 'صيدليه', 'دكتور', 'كشف', 'تحاليل', 'تحليل', 'علاج', 'اشعه'], [(kGroupPersonal, 'علاج ودوا')]),
  (['شحن', 'رصيد', 'باقه', 'كروت', 'فكه'], [(kGroupPersonal, 'موبايل وكروت')]),
  (['خضار', 'فاكهه', 'طماطم', 'بطاطس', 'خيار', 'بصل', 'موز', 'برتقال', 'تفاح', 'ليمون', 'جزر', 'كوسه', 'بتنجان', 'فلفل', 'عنب', 'مانجه'],
      [(kGroupHome, 'خضار وفاكهة')]),
  (['لحمه', 'فراخ', 'فرخه', 'سمك', 'كفته', 'كبده', 'بانيه', 'جمبري'], [(kGroupHome, 'لحمة وفراخ')]),
  (['عيش', 'جبنه', 'لبن', 'رز', 'سكر', 'زيت', 'شاي', 'مكرونه', 'بيض', 'منظفات', 'صابون', 'سمنه', 'دقيق', 'فول', 'عدس', 'زبادي', 'مسحوق'],
      [(kGroupHome, 'طلبات البيت'), (kGroupPersonal, 'أكل وشرب')]),
  (['اكل', 'غدا', 'عشا', 'فطار', 'سندوتش', 'سندوتشات', 'قهوه', 'ساقعه', 'بيتزا', 'كشري', 'شاورما', 'مشروب'],
      [(kGroupPersonal, 'أكل وشرب'), (kGroupWork, 'أكل في الشغل')]),
  (['درس', 'دروس', 'مدرسه', 'كتب', 'كراسات', 'سنتر'], [(kGroupHome, 'مدارس ودروس')]),
  (['قميص', 'بنطلون', 'جزمه', 'هدوم', 'لبس', 'تيشيرت', 'فستان', 'شوز'], [(kGroupPersonal, 'لبس')]),
  (['طباعه', 'ورق', 'حبر', 'ادوات'], [(kGroupWork, 'أدوات وطباعة')]),
];

/// يفهم جملة المصروف ويرجّع اللي اتفهم بس — الباقي بيفضل فاضي.
VoiceExpense parseVoiceExpense(
  String text, {
  required List<VoicePlace> places,
  required List<VoicePerson> people,
  required Map<String, List<String>> categories,
  List<String> itemNames = const [],
}) {
  final v = VoiceExpense()..text = cleanLabel(text);
  final disp = voiceTokens(text);
  if (disp.isEmpty) return v;
  final n = disp.map(normalizeAr).toList();
  final used = List<bool>.filled(n.length, false);

  bool markPrep(int i) {
    if (i >= 0 && !used[i] && (n[i] == 'من' || n[i] == 'ل' || n[i] == 'لل' || n[i] == 'عشان' || n[i] == 'علشان' || n[i] == 'ع' || n[i] == 'على' || n[i] == 'علي' || n[i] == 'ب' || n[i] == 'في')) {
      used[i] = true;
      return true;
    }
    return false;
  }

  // ١) اليوم
  for (var i = 0; i < n.length; i++) {
    final t = n[i];
    if ((t == 'اول' || t == 'أول') && i + 1 < n.length && (n[i + 1] == 'امبارح' || n[i + 1] == 'امس')) {
      v.dayOffset = -2;
      _vMark(used, i, 2);
    } else if (!used[i] && (t == 'امبارح' || t == 'امس' || t == 'بالامس')) {
      v.dayOffset = -1;
      used[i] = true;
    } else if (!used[i] && (t == 'النهارده' || t == 'انهارده' || t == 'النهاردة' || t == 'اليوم')) {
      v.dayOffset ??= 0;
      used[i] = true;
    }
  }

  // ٢) المكان بالاسم — الأسماء اللي أكتر من كلمة الأول، وبعدين الباقي
  // (من غير ما «كاش» في «فودافون كاش» تتفهم إنها الكاش)
  var f = _vFind(disp, used, places.map((p) => p.name).where((x) => cleanLabel(x).contains(' ')));
  if (f == null) {
    final masked = List<bool>.of(used);
    for (final kw in _vKindWords.where((k) => k.$1.contains(' '))) {
      final h = _vFind(disp, masked, [kw.$1]);
      if (h != null) _vMark(masked, h.$2, h.$3);
    }
    f = _vFind(disp, masked, places.map((p) => p.name));
  }
  final fp = f;
  if (fp != null) {
    final p = places.firstWhere((x) => sameLabel(x.name, fp.$1));
    v.placeId = p.id;
    _vMark(used, fp.$2, fp.$3);
    markPrep(fp.$2 - 1);
  } else {
    // ٣) المكان بنوعه (لو في مكان واحد بس من النوع ده)
    for (final kw in _vKindWords) {
      final hit = _vFind(disp, used, [kw.$1]);
      if (hit == null) continue;
      if (kw.$3) {
        final pre = hit.$2 > 0 ? n[hit.$2 - 1] : '';
        final glued = n[hit.$2].startsWith('ب');
        if (pre != 'من' && pre != 'ب' && !glued) continue;
      }
      final ofKind = places.where((p) => p.kind == kw.$2).toList();
      _vMark(used, hit.$2, hit.$3);
      markPrep(hit.$2 - 1);
      if (ofKind.length == 1) v.placeId = ofKind.first.id;
      break;
    }
  }

  // ٤) الشخص (فرد الأسرة)
  final pf = _vFind(disp, used, people.map((p) => p.name));
  if (pf != null) {
    v.personId = people.firstWhere((x) => sameLabel(x.name, pf.$1)).id;
    _vMark(used, pf.$2, pf.$3);
    markPrep(pf.$2 - 1);
  }

  // ٥) البند بالاسم (من البنود اللي عندك)
  String? catGroup;
  final allCats = <String, String>{}; // بند ← نوعه
  for (final g in kGroups) {
    for (final c in categories[g] ?? const <String>[]) {
      allCats.putIfAbsent(c, () => g);
    }
  }
  final generic = {'تانية', 'تانيه', 'اخرى', 'أخرى'};
  final cf = _vFind(disp, used, allCats.keys.where((c) => !generic.contains(normalizeAr(c))));
  if (cf != null) {
    v.category = cf.$1;
    catGroup = allCats[cf.$1];
    _vMark(used, cf.$2, cf.$3);
  }

  // ٦) النوع: شخصي / شغل / بيت
  for (var i = 0; i < n.length; i++) {
    if (used[i]) continue;
    final vs = _vVariants(n[i]);
    String? g;
    if (vs.contains('بيت')) g = kGroupHome;
    if (vs.contains('شغل')) g = kGroupWork;
    if (vs.contains('شخصي')) g = kGroupPersonal;
    if (g != null) {
      v.group = g;
      used[i] = true;
      markPrep(i - 1);
      break;
    }
  }
  if (v.category != null) {
    if (v.group == null) {
      v.group = catGroup;
    } else if (v.group != catGroup) {
      // البند ده مش في النوع اللي اتقال — دوّر على نفس الاسم جوه النوع ده
      String? same;
      for (final c in categories[v.group!] ?? const <String>[]) {
        if (sameLabel(c, v.category!)) same = c;
      }
      v.category = same;
    }
  }

  // ٧) المبالغ
  final spans = <(_VNum, bool total, bool hasB)>[];
  var i = 0;
  while (i < n.length) {
    if (used[i]) {
      i++;
      continue;
    }
    final num = _vNumberAt(n, i);
    if (num == null || num.end > n.length || List.generate(num.end - i, (k) => used[i + k]).any((x) => x)) {
      i++;
      continue;
    }
    var end = num.end;
    final next = end < n.length ? n[end] : '';
    if (_vQtyUnits.contains(next) || _vQtyUnits.contains(_vKey(next))) {
      i = end; // كمية (٢ كيلو) — جزء من اسم الصنف
      continue;
    }
    final prev = i > 0 && !used[i - 1] ? n[i - 1] : '';
    final hasB = num.bPrefix || prev == 'ب' || prev == 'بحوالي';
    final cur = _vCurrency.contains(next);
    final tot = _vTotalWords.contains(prev) || (i > 1 && _vTotalWords.contains(n[i - 2]) && prev == 'ب');
    final verb = _vPayVerbs.contains(prev);
    // v15: «عيش عشرين» — رقم بالكلام في آخر الجملة بعد صنف = المبلغ
    final lastWord = end >= n.length && i > 0 && num.value >= 5 && !_vSkip.contains(n[i - 1]);
    if (num.words && !hasB && !cur && !tot && !verb && !lastWord) {
      i = end; // رقم بالكلام من غير «بـ» ولا «جنيه» — غالبًا عدد مش فلوس
      continue;
    }
    var val = num.value;
    if (cur) {
      end++;
      // «خمسة جنيه ونص»
      if (end < n.length && (n[end] == 'ونص' || (n[end] == 'و' && end + 1 < n.length && n[end + 1] == 'نص'))) {
        val += 0.5;
        end += n[end] == 'و' ? 2 : 1;
      }
    }
    if (val <= 0) {
      i = end;
      continue;
    }
    _vMark(used, i, end - i);
    if (prev == 'ب' || prev == 'بحوالي') used[i - 1] = true;
    if (tot) {
      used[i - 1] = true;
      if (prev == 'ب' && i > 1) used[i - 2] = true;
    }
    spans.add((_VNum(val, i, end, num.words, num.bPrefix), tot, hasB));
    i = end;
  }

  // ٨) الأصناف
  final segs = <({List<String> words, int start, int end})>[];
  var curSeg = <String>[];
  var curStart = -1;
  var curEnd = -1;
  void close() {
    if (curSeg.isNotEmpty) segs.add((words: List.of(curSeg), start: curStart, end: curEnd));
    curSeg = [];
  }

  final knownItems = {for (final x in itemNames) _vKey(cleanLabel(x)): x};
  final spanBySeg = <int, int>{};
  for (var k = 0; k < n.length; k++) {
    if (used[k]) {
      close();
      continue;
    }
    var t = n[k];
    var d = disp[k];
    if (_vSkip.contains(t)) continue;
    if (_vClose.contains(t) || _vCurrency.contains(t) || _vTotalWords.contains(t)) {
      close();
      continue;
    }
    if (t.startsWith('و') && t.length >= 3 && !_vKeepWaw.contains(_vKey(t)) && !knownItems.containsKey(_vKey(t)) &&
        (curSeg.isNotEmpty || segs.isNotEmpty)) {
      close();
      t = t.substring(1);
      d = d.substring(1);
      if (_vSkip.contains(t) || _vClose.contains(t)) continue;
    }
    if (curSeg.isEmpty) curStart = k;
    curSeg.add(d);
    curEnd = k;
  }
  close();
  // v12: ربط كل مبلغ بالصنف اللي جنبه — سواء المبلغ قبل الصنف أو بعده:
  // «عيش بعشرين وجبنة بتلاتين» • «عشرين جنيه عيش وتلاتين جنيه جبنة» • «عيش 20 جنيه وجبنة 30 جنيه»
  // • «20 عيش و 30 جبنة» • «لبن 25 بيض 60». القاعدة: «و» قبل المبلغ ← تبع الصنف اللي بعده؛
  // «و» قبل الصنف اللي بعده ← المبلغ تبع اللي قبله؛ من غير «و» ← حسب ترتيب الجملة (أول حاجة اتقالت).
  bool sep(int k) => n[k] == 'ب' || n[k] == 'بحوالي' || n[k] == 'و' || _vSkip.contains(n[k]);
  int? segBefore(int at) {
    for (var g = segs.length - 1; g >= 0; g--) {
      if (segs[g].end < at) {
        for (var k = segs[g].end + 1; k < at; k++) {
          if (!sep(k)) return null;
        }
        return g;
      }
    }
    return null;
  }

  int? segAfter(int at) {
    for (var g = 0; g < segs.length; g++) {
      if (segs[g].start >= at) {
        for (var k = at; k < segs[g].start; k++) {
          if (!sep(k)) return null;
        }
        return g;
      }
    }
    return null;
  }

  bool wawBetween(int from, int to) {
    for (var k = from; k < to; k++) {
      if (n[k] == 'و') return true;
    }
    return false;
  }

  final priced = [for (var s = 0; s < spans.length; s++) if (!spans[s].$2) s];
  final amountFirst = priced.isNotEmpty && segs.isNotEmpty && spans[priced.first].$1.start < segs.first.start;
  for (final s in priced) {
    final sp = spans[s].$1;
    var withCur = false;
    for (var k = sp.start; k < sp.end; k++) {
      if (_vCurrency.contains(n[k])) withCur = true;
    }
    // رقم لوحده من غير «جنيه» ولا «بـ» ← يتربط بس لو في كذا مبلغ (عشان «2 عيش» ممكن تبقى عدد)
    if (!withCur && !spans[s].$3 && priced.length < 2) continue;
    final before = segBefore(sp.start), after = segAfter(sp.end);
    final leadW = n[sp.start].startsWith('و') || (sp.start > 0 && n[sp.start - 1] == 'و');
    final nextW = after != null &&
        (wawBetween(sp.end, segs[after].start) ||
            (n[segs[after].start].startsWith('و') && !_vKeepWaw.contains(_vKey(n[segs[after].start]))));
    final order = <int?>[];
    if (leadW) {
      order.addAll([after, before]);
    } else if (nextW) {
      order.addAll([before, after]);
    } else {
      order.addAll(amountFirst ? [after, before] : [before, after]);
    }
    for (final g in order) {
      if (g != null && !spanBySeg.containsKey(g)) {
        spanBySeg[g] = s;
        break;
      }
    }
  }
  final totals = spans.where((x) => x.$2).toList();
  final multi = spans.length >= 2;
  for (var g = 0; g < segs.length; g++) {
    var name = cleanLabel(segs[g].words.join(' '));
    final words = name.split(' ');
    if (words.isNotEmpty) {
      final w0 = normalizeAr(words.first);
      if (w0.startsWith('ال') && w0.length > 4) words[0] = words.first.substring(2);
      name = words.join(' ');
    }
    if (name.isEmpty || RegExp(r'^[\d.\s]+$').hasMatch(name)) continue;
    if (normalizeAr(name).length < 2) continue;
    if (v.category != null && sameLabel(name, v.category!)) continue;
    name = knownItems[_vKey(name)] ?? name;
    if (v.items.any((x) => sameLabel(x.name, name))) continue;
    int? a;
    if (multi && spanBySeg.containsKey(g)) {
      a = (spans[spanBySeg[g]!].$1.value * 100).round();
    }
    v.items.add(VoiceItem(name, a));
    if (v.items.length >= 12) break;
  }
  // v15: صنف واحد ومبلغ واحد ← المبلغ يتكتب قدام الصنف كمان
  if (v.items.length == 1 && v.items.first.amount == null && spans.length == 1) {
    v.items[0] = VoiceItem(v.items.first.name, (spans.first.$1.value * 100).round());
  }

  // ٩) المبلغ الإجمالي
  if (totals.isNotEmpty) {
    v.amount = (totals.last.$1.value * 100).round();
  } else if (spans.length == 1) {
    v.amount = (spans.first.$1.value * 100).round();
  } else if (spans.length > 1) {
    v.amount = spans.fold<int>(0, (s, x) => s + (x.$1.value * 100).round());
  }

  // ١٠) البند بالتخمين (لو ما اتقالش) — بس لو البند موجود عندك فعلًا.
  // لو النوع اتقال ← من بنود النوع ده بس؛ لو لأ ← النوع الطبيعي للكلمة (العيش للبيت، القهوة شخصي)
  if (v.category == null) {
    bool has(String g, String c) => (categories[g] ?? const <String>[]).any((x) => sameLabel(x, c));
    (String, String)? pick;
    outer:
    for (var k = 0; k < n.length; k++) {
      final vs = _vVariants(n[k]);
      for (final h in _vCatHints) {
        if (!h.$1.any(vs.contains)) continue;
        for (final c in h.$2) {
          if ((v.group == null || c.$1 == v.group) && has(c.$1, c.$2)) {
            pick = c;
            break outer;
          }
        }
      }
    }
    if (pick != null) {
      final pk = pick;
      v.group ??= pk.$1;
      v.category = (categories[pk.$1] ?? const <String>[]).firstWhere((x) => sameLabel(x, pk.$2));
    }
  }
  return v;
}
// VOICE-PARSER-END

// ==================== v7: تسجيل المصروف بالصوت — شاشة السماع ====================

/// خدمة الكلام (واحدة للبرنامج كله). الصوت مش بيتحفظ — بيتحول لكتابة بس.
final stt.SpeechToText voiceStt = stt.SpeechToText();

class VoiceListenSheet extends StatefulWidget {
  const VoiceListenSheet({super.key});
  @override
  State<VoiceListenSheet> createState() => _VoiceListenSheetState();
}

class _VoiceListenSheetState extends State<VoiceListenSheet> {
  String text = '';
  String? err;
  bool starting = true;
  bool listening = false;
  bool micBlocked = false; // المايك مقفول نهائي ← زرار الإعدادات
  String? warn;

  @override
  void initState() {
    super.initState();
    _start();
  }

  @override
  void dispose() {
    voiceStt.errorListener = null;
    voiceStt.statusListener = null;
    if (voiceStt.isListening) voiceStt.cancel();
    super.dispose();
  }

  String _errText(String code) {
    switch (code) {
      case 'error_permission':
      case 'error_insufficient_permissions':
        return 'البرنامج مش مسموح له يستخدم المايك. اسمح له بالمايك وجرّب تاني.';
      case 'error_no_match':
      case 'error_speech_timeout':
        return 'مسمعتش كلام واضح. قرّب الموبايل واتكلم تاني.';
      case 'error_network':
      case 'error_network_timeout':
      case 'error_server':
      case 'error_server_disconnected':
        return 'خدمة الكلام محتاجة نت. أو نزّل العربي يشتغل من غير نت: تطبيق Google ← الإعدادات ← الصوت ← التعرّف على الكلام بدون اتصال ← العربية (مصر).';
      case 'error_language_not_supported':
      case 'error_language_unavailable':
        return 'العربي مش متاح في خدمة الكلام على الموبايل ده. نزّل «العربية (مصر)» من: تطبيق Google ← الإعدادات ← الصوت.';
      case 'error_busy':
      case 'error_too_many_requests':
      case 'error_recognizer_busy':
        return 'خدمة الكلام مشغولة. استنى ثانية وجرّب تاني.';
      case 'error_speech_recognizer_disabled':
        return 'خدمة الكلام مقفولة على الموبايل. فعّل تطبيق Google (أو Speech Services by Google) وجرّب تاني.';
      default:
        return 'حصلت مشكلة في التسجيل ($code). جرّب تاني.';
    }
  }

  void _onError(SpeechRecognitionError e) {
    if (!mounted) return;
    setState(() {
      listening = false;
      starting = false;
      // لو في كلام اتفهم قبل الغلط، نسيبه يتستخدم
      if (text.trim().isEmpty || e.errorMsg != 'error_no_match') err = _errText(e.errorMsg);
      if (e.errorMsg == 'error_permission' || e.errorMsg == 'error_insufficient_permissions') micBlocked = true;
    });
  }

  void _onStatus(String s) {
    if (!mounted) return;
    if (s == 'done' || s == 'notListening' || s == 'doneNoResult') {
      setState(() => listening = false);
    } else if (s == 'listening') {
      setState(() => listening = true);
    }
  }

  Future<void> _start() async {
    setState(() {
      err = null;
      warn = null;
      text = '';
      starting = true;
      listening = false;
      micBlocked = false;
    });
    voiceStt.errorListener = _onError;
    voiceStt.statusListener = _onStatus;
    var ok = false;
    try {
      ok = await voiceStt.initialize(onError: _onError, onStatus: _onStatus);
    } catch (_) {
      ok = false;
    }
    voiceStt.errorListener = _onError;
    voiceStt.statusListener = _onStatus;
    if (!mounted) return;
    if (!ok) {
      var denied = false;
      try {
        final st = await Permission.microphone.status;
        denied = !st.isGranted;
      } catch (_) {}
      if (!mounted) return;
      setState(() {
        starting = false;
        micBlocked = denied;
        err = denied
            ? 'البرنامج مش مسموح له يستخدم المايك. اسمح له بالمايك من الإعدادات وجرّب تاني.'
            : 'مفيش خدمة تحويل الكلام لكتابة على الموبايل ده. نزّل أو فعّل تطبيق Google (أو Speech Services by Google) من Play وجرّب تاني.';
      });
      return;
    }
    // العربي (مصر) لو موجود، وإلا أي عربي
    String? loc;
    var noArabic = false;
    try {
      final ls = await voiceStt.locales();
      String norm(String s) => s.replaceAll('-', '_').toLowerCase();
      for (final l in ls) {
        if (norm(l.localeId) == 'ar_eg') loc = l.localeId;
      }
      if (loc == null) {
        for (final l in ls) {
          if (norm(l.localeId).startsWith('ar')) {
            loc = l.localeId;
            break;
          }
        }
      }
      noArabic = ls.isNotEmpty && loc == null;
    } catch (_) {}
    loc ??= 'ar_EG';
    if (!mounted) return;
    if (noArabic) {
      warn = 'ممكن العربي مش متسطب في خدمة الكلام. لو الكلام طلع غلط نزّل «العربية (مصر)» من تطبيق Google ← الإعدادات ← الصوت.';
    }
    try {
      await voiceStt.listen(
        onResult: (r) {
          if (!mounted) return;
          setState(() {
            text = r.recognizedWords;
            err = null;
            if (r.finalResult) listening = false;
          });
        },
        listenOptions: stt.SpeechListenOptions(
          localeId: loc,
          partialResults: true,
          cancelOnError: true,
          listenMode: stt.ListenMode.dictation,
          listenFor: const Duration(seconds: 45),
          pauseFor: const Duration(seconds: 5),
        ),
      );
      if (!mounted) return;
      setState(() {
        starting = false;
        listening = true;
      });
    } catch (e) {
      if (!mounted) return;
      setState(() {
        starting = false;
        listening = false;
        err = 'مقدرتش أبدأ التسجيل. جرّب تاني.';
      });
    }
  }

  Future<void> _stop() async {
    try {
      await voiceStt.stop();
    } catch (_) {}
    if (mounted) setState(() => listening = false);
  }

  @override
  Widget build(BuildContext context) {
    final hasText = text.trim().isNotEmpty;
    final active = listening || starting;
    return SafeArea(
      child: Padding(
        padding: EdgeInsets.fromLTRB(18, 16, 18, 14 + MediaQuery.of(context).viewInsets.bottom),
        child: Column(mainAxisSize: MainAxisSize.min, crossAxisAlignment: CrossAxisAlignment.stretch, children: [
          const Text('قول المصروف بصوتك', style: TextStyle(fontSize: 18, fontWeight: FontWeight.w800)),
          const SizedBox(height: 4),
          const Text('مثلاً: «اشتريت عيش وجبنة بـ 85 جنيه من الكاش للبيت»',
              style: TextStyle(color: C.muted, fontSize: 12.5)),
          const SizedBox(height: 16),
          Center(
            child: GestureDetector(
              onTap: active ? _stop : _start,
              child: AnimatedContainer(
                duration: const Duration(milliseconds: 250),
                width: 92,
                height: 92,
                decoration: BoxDecoration(
                  shape: BoxShape.circle,
                  color: (active ? C.emerald : C.gold).withValues(alpha: 0.18),
                  border: Border.all(color: active ? C.emerald : C.gold, width: active ? 3 : 2),
                ),
                child: Icon(active ? Icons.mic_rounded : Icons.mic_none_rounded,
                    size: 46, color: active ? C.emerald : C.gold),
              ),
            ),
          ),
          const SizedBox(height: 8),
          Text(
            starting ? 'ثانية…' : (listening ? 'بسمعك… اتكلم ولما تخلص دوس «خلصت»' : (hasText ? 'ده اللي اتفهم — راجعه' : 'دوس على المايك واتكلم')),
            textAlign: TextAlign.center,
            style: TextStyle(color: listening ? C.emerald : C.muted, fontWeight: FontWeight.w700),
          ),
          const SizedBox(height: 12),
          Container(
            constraints: const BoxConstraints(minHeight: 64),
            padding: const EdgeInsets.all(12),
            decoration: BoxDecoration(
              color: C.card,
              borderRadius: BorderRadius.circular(14),
              border: Border.all(color: C.line),
            ),
            child: Text(hasText ? text : '…', style: const TextStyle(fontSize: 16, fontWeight: FontWeight.w700, height: 1.5)),
          ),
          if (warn != null) ...[
            const SizedBox(height: 8),
            Text(warn!, style: const TextStyle(color: C.gold, fontSize: 12.5)),
          ],
          if (err != null) ...[
            const SizedBox(height: 8),
            Text(err!, style: const TextStyle(color: C.red, fontSize: 13, fontWeight: FontWeight.w700)),
            if (micBlocked)
              Align(
                alignment: AlignmentDirectional.centerStart,
                child: TextButton.icon(
                  onPressed: () => openAppSettings(),
                  icon: const Icon(Icons.settings_rounded, color: C.gold),
                  label: const Text('افتح الإعدادات', style: TextStyle(color: C.gold, fontWeight: FontWeight.w800)),
                ),
              ),
          ],
          const SizedBox(height: 6),
          const Text('الكلام بيتحول لكتابة بخدمة Google اللي على موبايلك. الصوت مش بيتحفظ في البرنامج.',
              style: TextStyle(color: C.muted, fontSize: 11.5)),
          const SizedBox(height: 12),
          Row(children: [
            Expanded(
              child: OutlinedButton(
                onPressed: () => Navigator.pop(context),
                child: const Text('إلغاء'),
              ),
            ),
            const SizedBox(width: 8),
            if (listening)
              Expanded(
                flex: 2,
                child: FilledButton.icon(
                  onPressed: _stop,
                  icon: const Icon(Icons.stop_rounded),
                  label: const Text('خلصت', style: TextStyle(fontWeight: FontWeight.w800)),
                ),
              )
            else ...[
              Expanded(
                child: OutlinedButton.icon(
                  onPressed: starting ? null : _start,
                  icon: const Icon(Icons.replay_rounded),
                  label: const Text('قول تاني'),
                ),
              ),
              const SizedBox(width: 8),
              Expanded(
                flex: 2,
                child: FilledButton.icon(
                  onPressed: hasText ? () => Navigator.pop(context, cleanLabel(text)) : null,
                  icon: const Icon(Icons.edit_note_rounded),
                  label: const Text('املا الخانات', style: TextStyle(fontWeight: FontWeight.w800)),
                ),
              ),
            ],
          ]),
        ]),
      ),
    );
  }
}

class TxnFormScreen extends StatefulWidget {
  final MoneyData data;
  final String type;
  final Txn? existing;
  final Bill? bill; // دفع فاتورة
  final String? billMonth;
  final String? presetPersonId;
  /// v6: بسجّل المصروف ده لتليفون تاني (من أماكنه)
  final String? forName;
  /// v9: عملية جاهزة للمراجعة (متكرر/قسط/جمعية/تحويش/أمانة) — مش بتتسجل غير بـ «سجّل»
  final Txn? prefill;
  /// v9: سطر توضيح فوق (مثلاً «قسط جمعية الشغل • مارس»)
  final String? contextLine;
  /// v9: من اختصار «🎤 قول» — يفتح السماع على طول
  final bool autoVoice;
  const TxnFormScreen({
    super.key,
    required this.data,
    required this.type,
    this.existing,
    this.bill,
    this.billMonth,
    this.presetPersonId,
    this.forName,
    this.prefill,
    this.contextLine,
    this.autoVoice = false,
  });
  @override
  State<TxnFormScreen> createState() => _TxnFormScreenState();
}

/// نتيجة الشاشة: عملية اتحفظت، أو «delete» لو اتمسحت
class TxnFormResult {
  final Txn? saved;
  final bool deleted;
  final bool resend; // ابعت ملف التحويل تاني
  const TxnFormResult({this.saved, this.deleted = false, this.resend = false});
}

class _TxnFormScreenState extends State<TxnFormScreen> {
  final amountCtl = TextEditingController();
  final noteCtl = TextEditingController();
  late String type;
  String? placeId;
  String? toPlaceId;
  String group = '';
  String category = '';
  String personId = '';
  late DateTime date;
  bool withdrawOnItem = false;
  bool typingCat = false; // «✏️ اكتب بند جديد»
  final catCtl = TextEditingController();
  String? amountErr, placeErr, toErr, groupErr, catErr, personErr, itemsErr;
  /// «تفاصيل الصرف»: كل صف = اسم + مبلغ اختياري
  final List<({TextEditingController name, TextEditingController amount})> itemRows = [];
  // v7: اللي اتملى بالصوت (للمراجعة)
  String? voiceText;
  List<String> voiceFilled = [], voiceMissing = [];
  final Set<TextEditingController> voiceRowCtls = {};
  // v9
  String trustPid = ''; // الفاتورة من حساب مين ('' = فلوسي)
  String photo = '';
  late final String txnId;
  Txn? get base => widget.existing ?? widget.prefill;
  bool get isBillType => type == tBill || type == tTrustPay;
  /// فاتورة مربوطة (ينفع تبقى من فلوسي أو من أمانة حد)
  bool get canBeMine => widget.bill != null || (base?.billId ?? '').isNotEmpty || widget.type == tBill;
  bool get isTrustType => type == tTrustIn || type == tTrustPay || type == tTrustBack;

  void addItemRow([String name = '', String amount = '']) {
    itemRows.add((name: TextEditingController(text: name), amount: TextEditingController(text: amount)));
  }

  @override
  void dispose() {
    shopCtl.dispose();
    for (final r in itemRows) {
      r.name.dispose();
      r.amount.dispose();
    }
    super.dispose();
  }

  MoneyData get d => widget.data;
  bool get editing => widget.existing != null;
  bool get outgoing => isOut(type);

  @override
  void initState() {
    super.initState();
    type = widget.type;
    final e = widget.existing ?? widget.prefill;
    txnId = e?.id ?? newId('tx');
    if (widget.prefill != null && widget.existing == null) type = widget.prefill!.type;
    if (e != null) {
      photo = e.photo;
      if (e.type == tTrustPay || e.type == tTrustIn || e.type == tTrustBack) trustPid = e.personId;
      amountCtl.text = money(e.amount).replaceAll(',', '');
      noteCtl.text = e.note;
      placeId = d.placeById(e.placeId) != null ? e.placeId : null;
      toPlaceId = e.toPlaceId.isEmpty ? null : e.toPlaceId;
      group = e.group;
      category = e.category;
      personId = e.personId;
      date = parseIso(e.date);
      withdrawOnItem = type == tWithdraw && e.category.isNotEmpty;
      for (final it in e.items) {
        addItemRow(it.name, it.amount == null ? '' : money(it.amount!).replaceAll(',', ''));
      }
      if (e.amount <= 0) amountCtl.text = '';
      if (widget.existing == null && placeId == null) {
        final lp = d.placeById(isOut(type) ? d.lastPlaceId : d.lastInPlaceId);
        placeId = (lp != null && !lp.archived) ? lp.id : null;
      }
      if (type == tTrustPay && widget.bill == null) catCtl.text = e.category;
    } else {
      date = DateTime.now();
      // آخر مكان اتستخدم بيتختار لوحده — بس بيبان واضح وتقدر تغيره
      final last = outgoing ? d.lastPlaceId : d.lastInPlaceId;
      final lp = d.placeById(last);
      placeId = (lp != null && !lp.archived) ? lp.id : null;
      if (type == tExpense) group = kGroupPersonal;
      personId = widget.presetPersonId ?? '';
      final b = widget.bill;
      if (b != null) {
        group = kGroupHome;
        category = b.name;
        if (b.usual > 0) amountCtl.text = money(b.usual).replaceAll(',', '');
        // v9: فاتورة شخص ← من أمانته على طول (وتقدر تغيّر)
        if (d.isTrustPerson(b.ownerId)) trustPid = b.ownerId;
      }
      if (isTrustType && d.isTrustPerson(personId)) trustPid = personId;
    }
    if (widget.autoVoice && type == tExpense) {
      WidgetsBinding.instance.addPostFrameCallback((_) {
        if (mounted) openVoice();
      });
    }
  }

  String get title {
    if (widget.bill != null) return 'دفع فاتورة ${widget.bill!.name}';
    final l = type == tToPhone ? 'تحويل لـ ${d.otherName}' : (kTypeLabels[type] ?? type);
    if (widget.forName != null) return '$l لـ ${widget.forName}';
    return editing ? 'تعديل $l' : l;
  }

  String get placeLabel {
    switch (type) {
      case tAdd:
        return 'الفلوس اتضافت لـ فين؟';
      case tRepay:
        return 'الفلوس اللي رجعت دخلت فين؟';
      case tFromPhone:
        return 'الفلوس دخلت فين؟';
      case tToPhone:
        return 'هتتحول من أنهي مكان؟';
      case tTrustIn:
        return 'فلوس الأمانة دخلت فين؟';
      case tUnsave:
      case tJamGet:
        return 'الفلوس دخلت فين؟';
      case tTrustPay:
      case tBill:
      case tJamPay:
        return 'دفعت من أنهي مكان؟';
      case tSave:
        return 'هتحوّش من أنهي مكان؟';
      case tTrustBack:
        return 'رجّعتها من أنهي مكان؟';
      case tTransfer:
        return 'من مكان';
      default:
        return 'اتسحب منين؟';
    }
  }

  bool get usesCategory => type == tExpense || (type == tWithdraw && withdrawOnItem);
  bool get itemsAllowed => type == tExpense || type == tBill || (type == tWithdraw && withdrawOnItem);

  /// الأصناف المكتوبة (الصفوف الفاضية بتتشال). null = في مبلغ مكتوب غلط.
  List<TxnItem>? readItems() {
    final out = <TxnItem>[];
    for (final r in itemRows) {
      final n = cleanLabel(r.name.text);
      final at = r.amount.text.trim();
      if (n.isEmpty && at.isEmpty) continue;
      int? a;
      if (at.isNotEmpty) {
        a = parseMoney(at);
        if (a == null) return null;
      }
      if (n.isEmpty) return null;
      out.add(TxnItem(name: n, amount: (a == null || a == 0) ? null : a));
    }
    return out;
  }

  Future<void> save() async {
    FocusScope.of(context).unfocus();
    var amt = parseMoney(amountCtl.text);
    // v16: المبلغ فاضي والأصناف مكتوبة ← المبلغ = مجموع الأصناف
    if ((amt == null || amt <= 0) && itemsAllowed) {
      final its = readItems();
      final sum = its == null ? 0 : its.fold<int>(0, (a, x) => a + (x.amount ?? 0));
      if (sum > 0) {
        amt = sum;
        amountCtl.text = money(sum).replaceAll(',', '');
      }
    }
    // v9: الفاتورة من فلوسي ولا من أمانة حد
    if (isBillType && canBeMine) type = trustPid.isEmpty ? tBill : tTrustPay;
    if (type == tTrustIn || type == tTrustBack) personId = trustPid;
    if (type == tTrustPay) {
      personId = trustPid;
      if (widget.bill == null && (widget.existing?.billId ?? widget.prefill?.billId ?? '').isEmpty) category = cleanLabel(catCtl.text);
    }
    if (usesCategory && typingCat) category = cleanLabel(catCtl.text);
    setState(() {
      amountErr = (amt == null || amt <= 0) ? 'اكتب المبلغ' : null;
      placeErr = placeId == null ? 'لازم تختار المكان' : null;
      toErr = type == tTransfer
          ? (toPlaceId == null
              ? 'اختار المكان اللي الفلوس رايحة له'
              : (toPlaceId == placeId ? 'لازم مكانين مختلفين' : null))
          : null;
      groupErr = null; // v16: النوع والبند مش إجباري في المصروف
      catErr = (type == tWithdraw && withdrawOnItem && category.isEmpty)
          ? (typingCat ? 'اكتب اسم البند الجديد أو اختار من اللي فوق' : 'اختار البند')
          : null;
      personErr = (type == tAdvance || type == tRepay || isTrustType) && personId.isEmpty ? 'اختار الشخص' : null;
    });
    final items = itemsAllowed ? readItems() : <TxnItem>[];
    setState(() => itemsErr = items == null ? 'في صنف ناقص اسمه أو مبلغه مكتوب غلط' : null);
    if ([amountErr, placeErr, toErr, groupErr, catErr, personErr, itemsErr].any((e) => e != null)) return;
    final t = Txn(
      id: txnId,
      type: type,
      amount: amt!,
      date: isoDate(date),
      placeId: placeId!,
      toPlaceId: type == tTransfer ? toPlaceId! : '',
      group: type == tExpense || type == tBill || (type == tWithdraw && withdrawOnItem) ? group : '',
      category: type == tExpense || type == tBill || type == tTrustPay || (type == tWithdraw && withdrawOnItem)
          ? category
          : (base?.category ?? ''),
      personId: (type == tExpense || type == tAdvance || type == tRepay || type == tWithdraw || type == tBill || isTrustType)
          ? personId
          : '',
      billId: widget.bill?.id ?? base?.billId ?? '',
      billMonth: widget.billMonth ?? base?.billMonth ?? '',
      note: noteCtl.text.trim(),
      refId: base?.refId ?? '',
      photo: photo,
      createdAt: widget.existing?.createdAt,
      items: items,
      authorId: widget.existing?.authorId ?? '',
      authorName: widget.existing?.authorName ?? '',
    );
    // تحذير بس (مش منع) لو الأصناف أكبر من المبلغ
    if (t.itemsSum > t.amount) {
      final go = await confirmDialog(context, 'الأصناف أكبر من المبلغ',
          'مجموع الأصناف: ${egp(t.itemsSum)}\nالمبلغ: ${egp(t.amount)}\n\nتسجّل برضه؟',
          yes: 'سجّل برضه', no: 'ارجع');
      if (!go) return;
      if (!mounted) return;
    }
    // تحذير بس (مش منع) لو مكان هيبقى بالسالب
    final warn = d.negativeWarnings(t, replacingId: widget.existing?.id, hideAmounts: balanceGuard.enabled);
    if (warn.isNotEmpty) {
      final go = await confirmDialog(context, 'الرصيد هيبقى بالسالب',
          '${warn.join('\n')}\n\nتسجّل برضه؟',
          yes: 'سجّل برضه', no: 'ارجع');
      if (!go) return;
    }
    if (type == tRepay) {
      final rem = d.advanceRemaining(personId) + (widget.existing?.type == tRepay ? widget.existing!.amount : 0);
      if (amt > rem && mounted) {
        final go = await confirmDialog(context, 'المبلغ أكبر من الباقي',
            'الباقي على ${d.personName(personId)}: ${egp(rem)}\nالرد: ${egp(amt)}\n\nتسجّل برضه؟',
            yes: 'سجّل برضه', no: 'ارجع');
        if (!go) return;
      }
    }
    if (!mounted) return;
    // اللي اتكتب بإيد بيتحفظ لوحده ويبقى اختيار المرة الجاية (من غير تكرار)
    if (t.category.isNotEmpty && t.group.isNotEmpty && (t.type == tExpense || t.type == tWithdraw)) {
      t.category = d.addCategory(t.group, t.category);
    }
    if (t.note.isNotEmpty && t.type == tAdd) d.addSource(t.note);
    if (t.note.isNotEmpty && t.type == tWithdraw) d.addReason(t.note);
    if (t.type == tTrustPay && t.category.isNotEmpty) t.category = d.addBillName(t.category);
    d.learnItems(t);
    Navigator.pop(context, TxnFormResult(saved: t));
  }

  /// v7: يفتح شاشة السماع، وبعدين يملا الخانات (من غير حفظ — انت تراجع وتدوس «سجّل»)
  Future<void> openVoice() async {
    FocusScope.of(context).unfocus();
    final said = await showModalBottomSheet<String>(
      context: context,
      isScrollControlled: true,
      builder: (_) => const VoiceListenSheet(),
    );
    if (said == null || said.trim().isEmpty || !mounted) return;
    applyVoice(said);
  }

  void applyVoice(String said) {
    final v = parseVoiceExpense(
      said,
      places: d.activePlaces.map((p) => VoicePlace(p.id, p.name, p.kind)).toList(),
      people: d.people.where((p) => p.family).map((p) => VoicePerson(p.id, p.name)).toList(),
      categories: d.categories,
      itemNames: d.itemNames,
    );
    final filled = <String>[], missing = <String>[];
    // v17: «قول تاني» بيزوّد على اللي اتقال قبل كده (مش بيمسحه)
    final adding = voiceText != null;
    final oldAmt = adding ? (parseMoney(amountCtl.text) ?? 0) : 0;
    setState(() {
      if (v.amount != null) {
        amountCtl.text = money(oldAmt + v.amount!).replaceAll(',', '');
        amountErr = null;
        filled.add('المبلغ');
      } else {
        missing.add('المبلغ');
      }
      if (v.placeId != null) {
        placeId = v.placeId;
        placeErr = null;
        filled.add('المكان');
      } else {
        final cur = placeId == null ? null : d.placeById(placeId!);
        missing.add(cur == null ? 'المكان' : 'المكان (متساب على «${cur.name}»)');
      }
      if (v.group != null) {
        if (v.group != group) category = '';
        group = v.group!;
        groupErr = null;
        filled.add('النوع');
      }
      if (v.category != null) {
        typingCat = false;
        category = v.category!;
        catErr = null;
        filled.add('البند');
      } else {
        missing.add('البند');
      }
      if (v.personId != null) {
        personId = v.personId!;
        filled.add('لمين');
      }
      if (v.dayOffset != null) {
        final now = DateTime.now();
        date = DateTime(now.year, now.month, now.day).add(Duration(days: v.dayOffset!));
        if (v.dayOffset != 0) filled.add('اليوم');
      }
      // الصفوف الفاضية بس بتتشال — الأصناف اللي اتقالت قبل كده بتفضل
      itemRows.removeWhere((r) {
        final rm = r.name.text.trim().isEmpty && r.amount.text.trim().isEmpty;
        if (rm) {
          r.name.dispose();
          r.amount.dispose();
        }
        return rm;
      });
      for (final it in v.items) {
        addItemRow(it.name, it.amount == null ? '' : money(it.amount!).replaceAll(',', ''));
        voiceRowCtls.add(itemRows.last.name);
      }
      if (v.items.isNotEmpty) filled.add('الأصناف');
      itemsErr = null;
      voiceText = adding ? '$voiceText • ${v.text}' : v.text;
      voiceFilled = filled;
      voiceMissing = missing;
    });
  }

  Widget voiceBar() => Padding(
        padding: const EdgeInsets.only(top: 12),
        child: Column(crossAxisAlignment: CrossAxisAlignment.stretch, children: [
          OutlinedButton.icon(
            style: OutlinedButton.styleFrom(
              padding: const EdgeInsets.symmetric(vertical: 13),
              side: BorderSide(color: C.gold.withValues(alpha: 0.7)),
            ),
            onPressed: openVoice,
            icon: const Icon(Icons.mic_rounded, color: C.gold),
            label: Text(voiceText == null ? 'قول المصروف بصوتك' : 'زوّد حاجة تانية بصوتك',
                style: const TextStyle(color: C.gold, fontWeight: FontWeight.w800)),
          ),
          if (voiceText != null)
            Container(
              margin: const EdgeInsets.only(top: 8),
              padding: const EdgeInsets.all(12),
              decoration: BoxDecoration(
                color: C.gold.withValues(alpha: 0.08),
                borderRadius: BorderRadius.circular(14),
                border: Border.all(color: C.gold.withValues(alpha: 0.4)),
              ),
              child: Column(crossAxisAlignment: CrossAxisAlignment.stretch, children: [
                Text('اللي اتقال: «$voiceText»', style: const TextStyle(fontWeight: FontWeight.w700, height: 1.4)),
                if (voiceFilled.isNotEmpty) ...[
                  const SizedBox(height: 6),
                  Text('اتملى: ${voiceFilled.join('، ')}', style: const TextStyle(color: C.emerald, fontSize: 12.5, fontWeight: FontWeight.w700)),
                ],
                if (voiceMissing.isNotEmpty) ...[
                  const SizedBox(height: 4),
                  Text('ما اتفهمش: ${voiceMissing.join('، ')}', style: const TextStyle(color: C.gold, fontSize: 12.5, fontWeight: FontWeight.w700)),
                ],
                const SizedBox(height: 4),
                const Text('راجع الخانات وعدّل اللي محتاج، وبعدين دوس «سجّل». مفيش حاجة بتتسجل لوحدها.',
                    style: TextStyle(color: C.muted, fontSize: 12)),
              ]),
            ),
        ]),
      );

  Widget chips(List<String> items, String sel, ValueChanged<String> on, {Color color = C.gold}) => Wrap(
        spacing: 8,
        runSpacing: 8,
        children: [
          for (final x in items)
            ChoiceChip(
              label: Text(x),
              selected: sel == x,
              selectedColor: color.withValues(alpha: 0.28),
              side: BorderSide(color: sel == x ? color : C.line),
              labelStyle: TextStyle(fontWeight: FontWeight.w700, color: sel == x ? C.text : C.muted),
              showCheckmark: false,
              onSelected: (_) => on(x),
            ),
        ],
      );

  void startTypingCat() => setState(() {
        typingCat = true;
        category = '';
        catErr = null;
      });

  Widget categoryPicker(List<String> cats) {
    final typed = cleanLabel(catCtl.text);
    String? existing;
    if (typed.isNotEmpty) {
      for (final c in cats) {
        if (sameLabel(c, typed)) existing = c;
      }
    }
    return Column(crossAxisAlignment: CrossAxisAlignment.stretch, children: [
      Wrap(spacing: 8, runSpacing: 8, children: [
        for (final x in cats)
          ChoiceChip(
            label: Text(x),
            selected: !typingCat && category == x,
            selectedColor: C.emerald.withValues(alpha: 0.28),
            side: BorderSide(color: !typingCat && category == x ? C.emerald : C.line),
            labelStyle: TextStyle(fontWeight: FontWeight.w700, color: !typingCat && category == x ? C.text : C.muted),
            showCheckmark: false,
            onSelected: (_) => setState(() {
              typingCat = false;
              category = x;
              catErr = null;
            }),
          ),
        ChoiceChip(
          avatar: const Icon(Icons.edit_rounded, size: 16, color: C.gold),
          label: const Text('اكتب بند جديد'),
          selected: typingCat,
          selectedColor: C.gold.withValues(alpha: 0.25),
          side: BorderSide(color: typingCat ? C.gold : C.gold.withValues(alpha: 0.5)),
          labelStyle: const TextStyle(fontWeight: FontWeight.w800, color: C.gold),
          showCheckmark: false,
          onSelected: (_) => startTypingCat(),
        ),
      ]),
      if (typingCat) ...[
        const SizedBox(height: 10),
        TextField(
          controller: catCtl,
          autofocus: true,
          textInputAction: TextInputAction.done,
          onChanged: (_) => setState(() => catErr = null),
          decoration: InputDecoration(
            labelText: 'اسم البند الجديد',
            hintText: 'مثلاً: جيم',
            helperText: existing != null
                ? 'موجود قبل كده باسم «$existing» — هيتسجل عليه (مش هيتكرر)'
                : 'هيتحفظ لوحده في بنود «$group» ويطلعلك المرة الجاية',
            helperMaxLines: 2,
            prefixIcon: const Icon(Icons.edit_note_rounded, color: C.gold),
          ),
        ),
      ],
    ]);
  }

  /// اقتراحات (مصدر الفلوس / سبب السحب) اللي اتكتبت قبل كده
  // ---------- v9: الأمانة (فلوس مين) ----------
  Future<void> pickTrust({bool allowMine = false}) async {
    final r = await showModalBottomSheet<String>(
      context: context,
      isScrollControlled: true,
      builder: (c) => SafeArea(
        child: Padding(
          padding: const EdgeInsets.fromLTRB(16, 18, 16, 12),
          child: Column(mainAxisSize: MainAxisSize.min, crossAxisAlignment: CrossAxisAlignment.stretch, children: [
            Text(allowMine ? 'الفاتورة دي من فلوس مين؟' : 'من مين؟', style: const TextStyle(fontSize: 18, fontWeight: FontWeight.w800)),
            const SizedBox(height: 10),
            Flexible(
              child: ListView(shrinkWrap: true, children: [
                if (allowMine)
                  ListTile(
                      leading: const Icon(Icons.account_balance_wallet_rounded, color: C.gold),
                      title: const Text('فلوسي انا', style: TextStyle(fontWeight: FontWeight.w700)),
                      onTap: () => Navigator.pop(c, '')),
                for (final p in d.trustPersons)
                  ListTile(
                    leading: const Icon(Icons.volunteer_activism_rounded, color: C.emerald),
                    title: Text(p.name, style: const TextStyle(fontWeight: FontWeight.w700)),
                    subtitle: Text(trustBalText(d.trustBalance(p.id)), style: const TextStyle(color: C.muted, fontSize: 12)),
                    onTap: () => Navigator.pop(c, p.id),
                  ),
                for (final p in d.people.where((p) => !d.isTrustPerson(p.id)))
                  ListTile(
                    leading: const Icon(Icons.person_outline_rounded, color: C.muted),
                    title: Text(p.name),
                    subtitle: const Text('من قايمة الناس', style: TextStyle(color: C.muted, fontSize: 12)),
                    onTap: () => Navigator.pop(c, p.id),
                  ),
                ListTile(
                  leading: const Icon(Icons.person_add_alt_1_rounded, color: C.gold),
                  title: const Text('اكتب اسم جديد', style: TextStyle(color: C.gold, fontWeight: FontWeight.w700)),
                  onTap: () => Navigator.pop(c, '__new__'),
                ),
              ]),
            ),
          ]),
        ),
      ),
    );
    if (r == null || !mounted) return;
    if (r == '__new__') {
      final n = await askText(context, 'اسم الشخص اللي بيدّيك الفلوس', hint: 'هيتحفظ ويطلعلك في الاختيارات المرة الجاية');
      if (n == null) return;
      final p = d.addTrustPerson(n);
      if (p != null) setState(() => trustPid = p.id);
      return;
    }
    if (r.isNotEmpty && !d.trustPeople.contains(r)) d.trustPeople.add(r);
    setState(() {
      trustPid = r;
      personErr = null;
    });
  }

  Widget trustSection() {
    final amt = parseMoney(amountCtl.text) ?? 0;
    String info = '';
    if (trustPid.isNotEmpty) {
      final bal = d.trustBalance(trustPid, excludeTxnId: widget.existing?.id);
      if (type == tTrustIn) {
        info = bal < 0
            ? 'ليك عنده ${balanceGuard.text(-bal)} — الفلوس دي بتغطيها الأول${amt > 0 ? '، والباقي ${balanceGuard.text(max(0, amt + bal))} رصيد' : ''}'
            : 'رصيده معاك دلوقتي ${balanceGuard.text(bal)}';
      } else {
        final after = bal - amt;
        info = '${trustBalText(bal)}${amt > 0 ? (after < 0 ? ' • بعد الدفع: ليك عنده ${balanceGuard.text(-after)} (بتتسجل كاملة عادي)' : ' • بعد الدفع: ${balanceGuard.text(after)}') : ''}';
      }
    }
    final mineOk = isBillType && canBeMine;
    return Column(crossAxisAlignment: CrossAxisAlignment.stretch, children: [
      SectionTitle(mineOk ? 'الفاتورة دي من فلوس مين؟' : (type == tTrustIn ? 'استلمت من مين؟' : 'فلوس مين؟')),
      OutlinedButton.icon(
        style: OutlinedButton.styleFrom(side: BorderSide(color: personErr != null && trustPid.isEmpty ? C.red : C.line)),
        onPressed: () => pickTrust(allowMine: mineOk),
        icon: Icon(trustPid.isEmpty ? Icons.account_balance_wallet_rounded : Icons.volunteer_activism_rounded),
        label: Text(trustPid.isEmpty ? (mineOk ? 'فلوسي انا' : 'اختار الشخص') : 'أمانة ${d.personName(trustPid)}'),
      ),
      if (info.isNotEmpty) Padding(padding: const EdgeInsets.only(top: 4), child: Text(info, style: const TextStyle(color: C.emerald, fontSize: 12.5))),
      if (trustPid.isNotEmpty && type != tTrustIn)
        const Text('مش بتتحسب من صرفك ولا في الميزانية والرسوم — بتتخصم من فلوسه هو.', style: TextStyle(color: C.muted, fontSize: 11.5)),
      if (personErr != null && trustPid.isEmpty) Text(personErr!, style: const TextStyle(color: C.red, fontSize: 12)),
    ]);
  }

  // ---------- v18: مجموع الملاحظات («٢٠ جبنه» / «٣٠ برتقال») ----------
  int? noteAuto; // آخر مبلغ اتحط في المبلغ من الملاحظات
  int noteSum() => noteLines(noteCtl.text).fold<int>(0, (a, x) => a + x.$2);
  void noteChanged() {
    if (!outgoing) return;
    final sum = noteSum();
    final cur = parseMoney(amountCtl.text);
    setState(() {
      // بيملا المبلغ لوحده لو فاضي أو لو هو اللي ملاه قبل كده (مش بيلمس مبلغ انت كاتبه)
      if (cur == null || cur == 0 || cur == noteAuto) {
        if (sum > 0) {
          amountCtl.text = money(sum).replaceAll(',', '');
          amountErr = null;
          noteAuto = sum;
        } else if (noteAuto != null) {
          amountCtl.text = '';
          noteAuto = null;
        }
      }
    });
  }

  Widget noteSumLine() {
    final ls = noteLines(noteCtl.text);
    final sum = ls.fold<int>(0, (a, x) => a + x.$2);
    final amt = parseMoney(amountCtl.text) ?? 0;
    final same = amt == sum;
    return Padding(
      padding: const EdgeInsets.only(top: 6),
      child: Row(children: [
        Expanded(
          child: Text(
            'مجموع الملاحظات (${ls.length}): ${egp(sum)}${same ? ' • اتحط في المبلغ ✓' : ''}',
            style: TextStyle(fontWeight: FontWeight.w800, color: same ? C.emerald : C.gold, fontSize: 13),
          ),
        ),
        if (!same)
          TextButton(
            onPressed: () => setState(() {
              amountCtl.text = money(sum).replaceAll(',', '');
              amountErr = null;
              noteAuto = sum;
            }),
            child: const Text('حطه في المبلغ'),
          ),
      ]),
    );
  }

  // ---------- v14: فلوس المشتريات للمرة دي بس (تحت خانة المبلغ) ----------
  final shopCtl = TextEditingController();
  bool shopOpen = false;

  Widget shopBox() {
    if (!shopOpen) {
      return Align(
        alignment: AlignmentDirectional.centerStart,
        child: TextButton.icon(
          onPressed: () => setState(() => shopOpen = true),
          icon: const Icon(Icons.shopping_bag_outlined, size: 18),
          label: const Text('واخد فلوس تشتري بيها؟ اكتبها وأقولك فاضل كام'),
        ),
      );
    }
    final have = parseMoney(shopCtl.text) ?? 0;
    final now = parseMoney(amountCtl.text) ?? 0;
    final left = have - (now > 0 ? now : 0);
    final c = have <= 0 ? C.muted : (left < 0 ? C.red : (left == 0 ? C.emerald : C.gold));
    final status = have <= 0
        ? 'اكتب المبلغ اللي معاك'
        : left > 0
            ? 'فاضل معاك ${egp(left)}'
            : left == 0
                ? 'مظبوط بالظبط'
                : 'صرفت زيادة ${egp(-left)}';
    return Container(
      margin: const EdgeInsets.only(top: 6),
      padding: const EdgeInsets.fromLTRB(12, 6, 4, 6),
      decoration: BoxDecoration(
          color: c.withValues(alpha: 0.10), borderRadius: BorderRadius.circular(14), border: Border.all(color: c.withValues(alpha: 0.5))),
      child: Row(children: [
        Icon(Icons.shopping_bag_rounded, color: c, size: 20),
        const SizedBox(width: 8),
        SizedBox(
          width: 110,
          child: TextField(
            controller: shopCtl,
            autofocus: true,
            keyboardType: const TextInputType.numberWithOptions(decimal: true),
            inputFormatters: [FilteringTextInputFormatter.allow(RegExp(r'[0-9٠-٩۰-۹.,٫،]'))],
            onChanged: (_) => setState(() {}),
            style: const TextStyle(fontWeight: FontWeight.w800),
            decoration: const InputDecoration(labelText: 'واخد معاك', suffixText: 'ج', isDense: true),
          ),
        ),
        const SizedBox(width: 10),
        Expanded(child: Text(status, style: TextStyle(fontWeight: FontWeight.w900, color: c, fontSize: 15))),
        IconButton(
          tooltip: 'شيله',
          icon: const Icon(Icons.close_rounded, size: 18, color: C.muted),
          onPressed: () => setState(() {
            shopCtl.clear();
            shopOpen = false;
          }),
        ),
      ]),
    );
  }

  // ---------- v9: صورة الإيصال ----------
  Future<void> addPhoto(ImageSource src) async {
    try {
      final n = await pickReceiptPhoto(src, txnId);
      if (n != null && mounted) setState(() => photo = n);
    } catch (e) {
      if (mounted) toast(context, 'الصورة مااتحفظتش: $e', bad: true);
    }
  }

  Widget photoSection() => Padding(
        padding: const EdgeInsets.only(bottom: 12),
        child: Column(crossAxisAlignment: CrossAxisAlignment.stretch, children: [
          if (photo.isNotEmpty) ...[
            ReceiptPhoto(name: photo),
            TextButton.icon(
                onPressed: () => setState(() => photo = ''),
                icon: const Icon(Icons.close_rounded, color: C.red),
                label: const Text('شيل الصورة', style: TextStyle(color: C.red))),
          ] else
            Row(children: [
              Expanded(
                  child: OutlinedButton.icon(
                      onPressed: () => addPhoto(ImageSource.camera),
                      icon: const Icon(Icons.photo_camera_rounded),
                      label: const Text('صوّر الإيصال'))),
              const SizedBox(width: 8),
              Expanded(
                  child: OutlinedButton.icon(
                      onPressed: () => addPhoto(ImageSource.gallery),
                      icon: const Icon(Icons.photo_library_rounded),
                      label: const Text('من المعرض'))),
            ]),
          const Text('الصورة بتفضل على التليفون ده بس (مش بتتبعت في النسخة)', style: TextStyle(color: C.muted, fontSize: 11)),
        ]),
      );

  Widget noteSuggestions(List<String> items) {
    if (items.isEmpty) return const SizedBox.shrink();
    return Padding(
      padding: const EdgeInsets.only(bottom: 8),
      child: Wrap(spacing: 6, runSpacing: 6, children: [
        for (final x in items.reversed.take(12))
          ActionChip(
            label: Text(x),
            onPressed: () => setState(() => noteCtl.text = x),
          ),
      ]),
    );
  }

  Future<void> pickPerson({bool familyOnly = false}) async {
    final list = d.people.where((p) => !familyOnly || p.family).toList();
    final r = await showModalBottomSheet<String>(
      context: context,
      isScrollControlled: true,
      builder: (c) => SafeArea(
        child: Padding(
          padding: const EdgeInsets.fromLTRB(16, 18, 16, 12),
          child: Column(mainAxisSize: MainAxisSize.min, crossAxisAlignment: CrossAxisAlignment.stretch, children: [
            Text(familyOnly ? 'المصروف ده لمين؟' : 'الشخص', style: const TextStyle(fontSize: 18, fontWeight: FontWeight.w800)),
            const SizedBox(height: 10),
            Flexible(
              child: ListView(shrinkWrap: true, children: [
                if (familyOnly)
                  ListTile(
                    leading: const Icon(Icons.block_rounded, color: C.muted),
                    title: const Text('مش لحد معين'),
                    onTap: () => Navigator.pop(c, ''),
                  ),
                for (final p in list)
                  ListTile(
                    leading: Icon(p.child ? Icons.child_care_rounded : Icons.person_rounded,
                        color: p.child ? C.gold : C.emerald),
                    title: Text(p.name, style: const TextStyle(fontWeight: FontWeight.w700)),
                    subtitle: (type == tAdvance || type == tRepay)
                        ? Text('الباقي عليه: ${egp(d.advanceRemaining(p.id))}', style: const TextStyle(color: C.muted))
                        : null,
                    onTap: () => Navigator.pop(c, p.id),
                  ),
                ListTile(
                  leading: const Icon(Icons.person_add_alt_1_rounded, color: C.gold),
                  title: const Text('اكتب اسم جديد', style: TextStyle(color: C.gold, fontWeight: FontWeight.w700)),
                  onTap: () => Navigator.pop(c, '__new__'),
                ),
              ]),
            ),
          ]),
        ),
      ),
    );
    if (r == null) return;
    if (r == '__new__') {
      if (!mounted) return;
      final n = await askText(context, familyOnly ? 'اسم فرد الأسرة' : 'اسم الشخص',
          hint: 'هيتحفظ ويطلعلك في الاختيارات المرة الجاية');
      if (n == null) return;
      // لو الاسم موجود قبل كده بيتختار هو (مش بيتكرر)
      final p = d.findOrAddPerson(n, family: familyOnly);
      if (p == null) return;
      if (familyOnly) p.family = true;
      setState(() => personId = p.id);
      return;
    }
    setState(() => personId = r);
  }

  /// «تفاصيل الصرف» (اختياري): أصناف بأسمائها ومبالغها
  Widget itemsSection() {
    final amt = parseMoney(amountCtl.text) ?? 0;
    var sum = 0, n = 0;
    for (final r in itemRows) {
      if (cleanLabel(r.name.text).isEmpty) continue;
      n++;
      sum += parseMoney(r.amount.text) ?? 0;
    }
    final used = itemRows.map((r) => normalizeAr(cleanLabel(r.name.text))).toSet();
    final sugg = d.itemNames.reversed.where((x) => !used.contains(normalizeAr(x))).take(16).toList();
    return Column(crossAxisAlignment: CrossAxisAlignment.stretch, children: [
      const SectionTitle('تفاصيل الصرف (اختياري)'),
      const Text('اكتب الأصناف اللي اتصرفت (عيش، زيت…) — المبلغ لكل صنف اختياري. تقدر تدوّر عليها بعدين من «العمليات».',
          style: TextStyle(color: C.muted, fontSize: 12)),
      const SizedBox(height: 8),
      for (var i = 0; i < itemRows.length; i++)
        Padding(
          padding: const EdgeInsets.only(bottom: 8),
          child: Row(children: [
            Expanded(
              flex: 3,
              child: TextField(
                controller: itemRows[i].name,
                textInputAction: TextInputAction.next,
                onChanged: (_) => setState(() => itemsErr = null),
                decoration: InputDecoration(labelText: 'الصنف ${i + 1}', hintText: 'مثلاً: عيش', isDense: true),
              ),
            ),
            const SizedBox(width: 8),
            Expanded(
              flex: 2,
              child: TextField(
                controller: itemRows[i].amount,
                keyboardType: const TextInputType.numberWithOptions(decimal: true),
                inputFormatters: [FilteringTextInputFormatter.allow(RegExp(r'[0-9٠-٩۰-۹.,٫،]'))],
                onChanged: (_) => setState(() => itemsErr = null),
                decoration: const InputDecoration(labelText: 'المبلغ', hintText: 'اختياري', isDense: true),
              ),
            ),
            IconButton(
              tooltip: 'شيل الصنف',
              icon: const Icon(Icons.close_rounded, color: C.muted),
              onPressed: () => setState(() {
                final r = itemRows.removeAt(i);
                r.name.dispose();
                r.amount.dispose();
              }),
            ),
          ]),
        ),
      if (sugg.isNotEmpty)
        Padding(
          padding: const EdgeInsets.only(bottom: 6),
          child: Wrap(spacing: 6, runSpacing: 6, children: [
            for (final x in sugg)
              ActionChip(
                avatar: const Icon(Icons.add_rounded, size: 16, color: C.gold),
                label: Text(x),
                onPressed: () => setState(() {
                  // لو في صف فاضي يتملي هو، لو لأ صف جديد
                  final empty = itemRows.where((r) => r.name.text.trim().isEmpty).toList();
                  if (empty.isNotEmpty) {
                    empty.first.name.text = x;
                  } else {
                    addItemRow(x);
                  }
                }),
              ),
          ]),
        ),
      Align(
        alignment: AlignmentDirectional.centerStart,
        child: TextButton.icon(
          onPressed: () => setState(() => addItemRow()),
          icon: const Icon(Icons.add_circle_outline_rounded, color: C.gold),
          label: const Text('ضيف صنف', style: TextStyle(color: C.gold, fontWeight: FontWeight.w800)),
        ),
      ),
      if (n > 0)
        Container(
          padding: const EdgeInsets.all(10),
          decoration: BoxDecoration(
            borderRadius: BorderRadius.circular(12),
            color: (sum > amt && amt > 0 ? C.red : C.emerald).withValues(alpha: 0.10),
            border: Border.all(color: (sum > amt && amt > 0 ? C.red : C.emerald).withValues(alpha: 0.4)),
          ),
          child: Text(
            sum > amt && amt > 0
                ? 'مجموع الأصناف ${egp(sum)} أكبر من المبلغ بـ ${egp(sum - amt)} (تنبيه بس)'
                : 'الأصناف: ${egp(sum)}${amt > sum ? ' • من غير تفصيل: ${egp(amt - sum)}' : ''}',
            style: const TextStyle(fontSize: 12.5, fontWeight: FontWeight.w700),
          ),
        ),
      if (itemsErr != null)
        Padding(padding: const EdgeInsets.only(top: 4), child: Text(itemsErr!, style: const TextStyle(color: C.red, fontSize: 12))),
    ]);
  }

  @override
  Widget build(BuildContext context) {
    final col = typeColor(type);
    final cats = d.categories[group] ?? const <String>[];
    return Scaffold(
      appBar: AppBar(
        title: Text(title),
        actions: [
          // v16: زرار حفظ فوق على طول — بيبان والكيبورد مفتوح
          TextButton.icon(
            onPressed: save,
            icon: const Icon(Icons.check_rounded),
            label: Text(editing ? 'حفظ' : 'سجّل', style: const TextStyle(fontWeight: FontWeight.w800)),
          ),
          if (editing)
            IconButton(
              tooltip: 'مسح',
              icon: const Icon(Icons.delete_outline_rounded, color: C.red),
              onPressed: () async {
                final ok = await confirmDialog(context, 'مسح العملية؟',
                    '${kTypeLabels[type]} ${balanceGuard.txn(widget.existing!)}\nالرصيد هيرجع زي ما كان.',
                    yes: 'امسح', danger: true);
                if (ok && context.mounted) Navigator.pop(context, const TxnFormResult(deleted: true));
              },
            ),
        ],
      ),
      body: ListView(padding: const EdgeInsets.fromLTRB(16, 8, 16, 120), children: [
        Container(
          padding: const EdgeInsets.all(16),
          decoration: BoxDecoration(
            borderRadius: BorderRadius.circular(22),
            gradient: LinearGradient(colors: [col.withValues(alpha: 0.28), C.card]),
            border: Border.all(color: col.withValues(alpha: 0.5)),
          ),
          child: Column(crossAxisAlignment: CrossAxisAlignment.stretch, children: [
            Text('المبلغ', style: TextStyle(color: col, fontWeight: FontWeight.w700)),
            TextField(
              controller: amountCtl,
              autofocus: !editing,
              keyboardType: const TextInputType.numberWithOptions(decimal: true),
              inputFormatters: [FilteringTextInputFormatter.allow(RegExp(r'[0-9٠-٩۰-۹.,٫،]'))],
              style: const TextStyle(fontSize: 34, fontWeight: FontWeight.w900),
              textInputAction: TextInputAction.done,
              onSubmitted: (_) => save(),
              onChanged: (_) => setState(() {}),
              decoration: InputDecoration(
                hintText: '0',
                suffixText: 'جنيه',
                errorText: amountErr,
                filled: false,
                border: InputBorder.none,
                enabledBorder: InputBorder.none,
                focusedBorder: InputBorder.none,
              ),
            ),
            if (type == tExpense && widget.forName == null) shopBox(),
          ]),
        ),
        if (type == tExpense) voiceBar(),
        if (widget.contextLine != null)
          Padding(
            padding: const EdgeInsets.only(top: 10),
            child: Container(
              padding: const EdgeInsets.all(12),
              decoration: BoxDecoration(
                  color: C.gold.withValues(alpha: 0.10),
                  borderRadius: BorderRadius.circular(14),
                  border: Border.all(color: C.gold.withValues(alpha: 0.45))),
              child: Text(widget.contextLine!, style: const TextStyle(fontWeight: FontWeight.w700)),
            ),
          ),
        if (isBillType || isTrustType) trustSection(),
        const SizedBox(height: 16),
        PlaceField(
          data: d,
          placeId: placeId,
          label: placeLabel,
          incoming: !outgoing,
          errorText: placeErr,
          replacingTxnId: widget.existing?.id,
          onPicked: (id) => setState(() {
            placeId = id;
            placeErr = null;
          }),
        ),
        if (type == tTransfer) ...[
          const SizedBox(height: 12),
          PlaceField(
            data: d,
            placeId: toPlaceId,
            label: 'لـ مكان',
            incoming: true,
            errorText: toErr,
            excludeId: placeId,
            replacingTxnId: widget.existing?.id,
            onPicked: (id) => setState(() {
              toPlaceId = id;
              toErr = null;
            }),
          ),
        ],
        if (type == tExpense) ...[
          const SectionTitle('النوع (اختياري)'),
          chips(kGroups, group, (g) => setState(() {
                group = group == g ? '' : g; // دوسة تانية تشيل الاختيار
                category = '';
                groupErr = null;
              })),
          if (groupErr != null) Text(groupErr!, style: const TextStyle(color: C.red, fontSize: 12)),
        ],
        if (type == tWithdraw) ...[
          const SizedBox(height: 12),
          SwitchListTile(
            contentPadding: EdgeInsets.zero,
            value: withdrawOnItem,
            title: const Text('أحسبه على بند؟', style: TextStyle(fontWeight: FontWeight.w700)),
            subtitle: const Text('اختياري — لو لأ بيتحسب «سحب» لوحده في ملخص الشهر',
                style: TextStyle(color: C.muted, fontSize: 12)),
            onChanged: (v) => setState(() {
              withdrawOnItem = v;
              if (v && group.isEmpty) group = kGroupPersonal;
            }),
          ),
          if (withdrawOnItem) chips(kGroups, group, (g) => setState(() {
                group = g;
                category = '';
              })),
        ],
        if (type == tExpense || (type == tWithdraw && withdrawOnItem)) ...[
          SectionTitle(type == tExpense ? 'البند (اختياري)' : 'البند'),
          categoryPicker(cats),
          if (catErr != null) Padding(padding: const EdgeInsets.only(top: 4), child: Text(catErr!, style: const TextStyle(color: C.red, fontSize: 12))),
        ],
        if (type == tTrustPay && widget.bill == null && (base?.billId ?? '').isEmpty) ...[
          const SectionTitle('دفعت إيه؟ (اسم الفاتورة)'),
          Wrap(spacing: 6, runSpacing: 6, children: [
            for (final x in d.billNames.take(14))
              ActionChip(label: Text(x), onPressed: () => setState(() => catCtl.text = x)),
          ]),
          const SizedBox(height: 6),
          TextField(controller: catCtl, decoration: const InputDecoration(labelText: 'مثلاً كهربا ماما (اختياري)')),
        ],
        if (type == tExpense || type == tWithdraw || (type == tBill && trustPid.isEmpty)) ...[
          const SectionTitle('لمين؟ (اختياري)'),
          OutlinedButton.icon(
            onPressed: () => pickPerson(familyOnly: true),
            icon: const Icon(Icons.family_restroom_rounded),
            label: Text(personId.isEmpty ? 'مش لحد معين' : d.personName(personId)),
          ),
        ],
        if (type == tAdvance || type == tRepay) ...[
          SectionTitle(type == tAdvance ? 'السلفة لمين؟' : 'مين اللي رجّع؟'),
          OutlinedButton.icon(
            style: OutlinedButton.styleFrom(side: BorderSide(color: personErr != null ? C.red : C.line)),
            onPressed: () => pickPerson(),
            icon: const Icon(Icons.person_rounded),
            label: Text(personId.isEmpty ? 'اختار الشخص' : '${d.personName(personId)} • الباقي ${egp(d.advanceRemaining(personId))}'),
          ),
          if (personErr != null) Text(personErr!, style: const TextStyle(color: C.red, fontSize: 12)),
        ],
        if (itemsAllowed) itemsSection(),
        const SectionTitle('اليوم'),
        OutlinedButton.icon(
          onPressed: () async {
            final x = await pickArabicDate(context, date);
            if (x != null) setState(() => date = x);
          },
          icon: const Icon(Icons.calendar_month_rounded),
          label: Text('${arabicWeekdays[date.weekday - 1]} ${arDate(date)}'),
        ),
        const SizedBox(height: 14),
        // «من التليفون التاني» دايمًا موجود كاختيار (لو التحويل اتسجل بإيد من غير ملف)
        if (type == tAdd)
          noteSuggestions([
            ...d.sources.where((x) => !isPhoneSource(x)),
            kFromMainSource,
          ]),
        if (type == tWithdraw) noteSuggestions(d.reasons),
        if (type == tToPhone) ...[
          Container(
            padding: const EdgeInsets.all(12),
            margin: const EdgeInsets.only(bottom: 12),
            decoration: BoxDecoration(
                color: C.blue.withValues(alpha: 0.10),
                borderRadius: BorderRadius.circular(14),
                border: Border.all(color: C.blue.withValues(alpha: 0.4))),
            child: Text(
                'الفلوس دي بتتخصم من المكان هنا، ومش بتتحسب صرف. أول ما تدوس «سجّل» هتفتحلك المشاركة على طول '
                '(واتساب) تبعت الملف لـ ${d.otherName}. ولو ماوصلش، التحويل كمان ماشي جوه «ابعت نسختي» — '
                'وهو يدوس «تحديث» فيتسجل عنده مرة واحدة بس.',
                style: const TextStyle(fontSize: 12.5)),
          ),
        ],
        photoSection(),
        TextField(
          controller: noteCtl,
          minLines: 2,
          maxLines: 8,
          keyboardType: TextInputType.multiline,
          onChanged: (_) => noteChanged(),
          decoration: InputDecoration(
            labelText: type == tAdd
                ? 'جاية منين؟ (اختياري)'
                : type == tWithdraw
                    ? 'السبب (اختياري)'
                    : 'ملاحظة (اختياري)',
          ),
        ),
        if (outgoing && noteLines(noteCtl.text).isNotEmpty) noteSumLine(),
        if (editing && type == tToPhone) ...[
          const SizedBox(height: 14),
          OutlinedButton.icon(
            onPressed: () => Navigator.pop(context, const TxnFormResult(resend: true)),
            icon: const Icon(Icons.send_rounded),
            label: const Text('ابعت ملف التحويل تاني'),
          ),
        ],
      ]),
      bottomNavigationBar: SafeArea(
        child: Padding(
          padding: const EdgeInsets.fromLTRB(16, 6, 16, 12),
          child: Column(mainAxisSize: MainAxisSize.min, crossAxisAlignment: CrossAxisAlignment.stretch, children: [
          FilledButton.icon(
            style: FilledButton.styleFrom(padding: const EdgeInsets.symmetric(vertical: 16)),
            onPressed: save,
            icon: const Icon(Icons.check_rounded),
            label: Text(editing ? 'حفظ التعديل' : 'سجّل', style: const TextStyle(fontSize: 17, fontWeight: FontWeight.w800)),
          ),
          ]),
        ),
      ),
    );
  }
}

// ==================== البداية ====================

class RootScreen extends StatefulWidget {
  const RootScreen({super.key});
  @override
  State<RootScreen> createState() => _RootScreenState();
}

class _RootScreenState extends State<RootScreen> {
  MoneyData? data;
  bool loading = true;

  @override
  void initState() {
    super.initState();
    _load();
  }

  Future<void> _load() async {
    final d = await Store.load();
    setState(() {
      data = d;
      loading = false;
    });
  }

  @override
  Widget build(BuildContext context) {
    if (loading) {
      return const Scaffold(body: Center(child: CircularProgressIndicator()));
    }
    if (data == null || data!.role.isEmpty) {
      return SetupScreen(onDone: (d) async {
        await Store.save(d);
        setState(() => data = d);
      });
    }
    return HomeShell(data: data!, onReplace: (d) async {
      await Store.save(d);
      setState(() => data = d);
    });
  }
}

/// أول تشغيل: التطبيق فاضي. يا ترجّع نسخة، يا تبدأ جديد وتختار التليفون ده إيه.
class SetupScreen extends StatefulWidget {
  final Future<void> Function(MoneyData) onDone;
  const SetupScreen({super.key, required this.onDone});
  @override
  State<SetupScreen> createState() => _SetupScreenState();
}

class _SetupScreenState extends State<SetupScreen> {
  String role = 'main'; // داخلي بس (للتوافق مع النسخ القديمة)
  String? nameErr;
  final nameCtl = TextEditingController();
  List<FoundFile>? backups;

  @override
  void initState() {
    super.initState();
    // لو الصلاحية موجودة أصلاً: ندوّر على النسخ لوحدنا ونعرضها
    () async {
      if (await hasSharedStorageAccess()) {
        final b = await listBackups();
        if (mounted && b.isNotEmpty) setState(() => backups = b);
      }
    }();
  }

  MoneyData? newData() {
    final n = cleanLabel(nameCtl.text);
    if (n.isEmpty) {
      setState(() => nameErr = 'اكتب اسم للتليفون الأول');
      return null;
    }
    final d = MoneyData.fresh();
    d.role = role;
    d.phoneName = n;
    return d;
  }

  Future<void> findBackups() async {
    await getAppFolder(requestPermissions: true);
    final b = await listBackups();
    setState(() => backups = b);
    if (b.isEmpty && mounted) toast(context, 'مفيش نسخ احتياطية لقيناها على الموبايل');
  }

  @override
  Widget build(BuildContext context) {
    return Scaffold(
      body: SafeArea(
        child: ListView(padding: const EdgeInsets.all(20), children: [
          const SizedBox(height: 10),
          const BrandHeader(),
          const SizedBox(height: 22),
          const Text('أهلاً! سمّي التليفون ده', style: TextStyle(fontSize: 20, fontWeight: FontWeight.w800)),
          const SizedBox(height: 6),
          const Text('كل تليفون ليه أرصدته لوحده، والتليفونين بيبعتوا نسخهم لبعض في أي وقت عشان يطلع إجمالي الصرف. '
              'الاسم ده هو اللي هيظهر على التليفون التاني.',
              style: TextStyle(color: C.muted)),
          const SizedBox(height: 8),
          const SizedBox(height: 6),
          TextField(
            controller: nameCtl,
            decoration: InputDecoration(labelText: 'اسم التليفون — مثلاً: تليفون أحمد', errorText: nameErr),
            onChanged: (_) {
              if (nameErr != null) setState(() => nameErr = null);
            },
          ),
          const SizedBox(height: 18),
          FilledButton.icon(
            style: FilledButton.styleFrom(padding: const EdgeInsets.symmetric(vertical: 16)),
            onPressed: () async {
              final d = newData();
              if (d != null) await widget.onDone(d);
            },
            icon: const Icon(Icons.rocket_launch_rounded),
            label: const Text('ابدأ (فاضي)', style: TextStyle(fontSize: 16, fontWeight: FontWeight.w800)),
          ),
          ...[
            const SizedBox(height: 10),
            OutlinedButton.icon(
              style: OutlinedButton.styleFrom(padding: const EdgeInsets.symmetric(vertical: 14)),
              onPressed: () async {
                final d = newData();
                if (d == null) return;
                final changed = await receiveListsFlow(context, d);
                if (changed) await widget.onDone(d);
              },
              icon: const Icon(Icons.playlist_add_rounded),
              label: const Text('عندك ملف قوايم من التليفون التاني؟ ابدأ بيه'),
            ),
            const Padding(
              padding: EdgeInsets.only(top: 4),
              child: Text('اختياري: الأسرة والبنود والفواتير بتيجي جاهزة، والأرصدة بتبدأ صفر.',
                  style: TextStyle(color: C.muted, fontSize: 12)),
            ),
          ],
          const SizedBox(height: 10),
          OutlinedButton.icon(
            style: OutlinedButton.styleFrom(padding: const EdgeInsets.symmetric(vertical: 14)),
            onPressed: findBackups,
            icon: const Icon(Icons.restore_rounded),
            label: const Text('عندي نسخة احتياطية — رجّعها'),
          ),
          if (backups != null)
            for (final b in backups!)
              Padding(
                padding: const EdgeInsets.only(top: 8),
                child: ListTile(
                  tileColor: C.card,
                  shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(14)),
                  leading: const Icon(Icons.backup_rounded, color: C.emerald),
                  title: Text(b.label, style: const TextStyle(fontSize: 13)),
                  onTap: () async {
                    final ok = await confirmDialog(context, 'ترجّع النسخة دي؟', b.label, yes: 'رجّعها');
                    if (!ok) return;
                    final d = MoneyData.fromJson(b.json);
                    if (d.role.isEmpty) d.role = 'main';
                    await widget.onDone(d);
                  },
                ),
              ),
          const SizedBox(height: 16),
          const Text('التطبيق بيحفظ نسخة تلقائي كل يوم في فولدر «A2R Money/Backups» (آخر ١٤ يوم). '
              'لما تمسح التطبيق وتنزله تاني دوس «رجّعها».',
              style: TextStyle(color: C.muted, fontSize: 12)),
        ]),
      ),
    );
  }
}

class BrandHeader extends StatelessWidget {
  final bool small;
  const BrandHeader({super.key, this.small = false});
  @override
  Widget build(BuildContext context) {
    final s = small ? 0.62 : 1.0;
    return Row(mainAxisSize: MainAxisSize.min, children: [
      Container(
        width: 46 * s,
        height: 46 * s,
        decoration: BoxDecoration(
          shape: BoxShape.circle,
          gradient: const LinearGradient(colors: [C.gold, C.goldDeep], begin: Alignment.topLeft, end: Alignment.bottomRight),
          border: Border.all(color: const Color(0xFFFFE39A), width: 2 * s),
        ),
        alignment: Alignment.center,
        // v12: عملة ذهب جواها علامة الدولار
        child: Container(
          width: 34 * s,
          height: 34 * s,
          decoration: BoxDecoration(shape: BoxShape.circle, border: Border.all(color: const Color(0xFF7A5A00), width: 1.4 * s)),
          alignment: Alignment.center,
          child: Text('\$', style: TextStyle(fontSize: 22 * s, height: 1, fontWeight: FontWeight.w900, color: const Color(0xFF3A2A00))),
        ),
      ),
      SizedBox(width: 10 * s),
      Column(crossAxisAlignment: CrossAxisAlignment.start, mainAxisSize: MainAxisSize.min, children: [
        Text('A2R', style: TextStyle(fontSize: 26 * s, height: 1, fontWeight: FontWeight.w900, color: C.gold, letterSpacing: 1)),
        Text('MONEY', style: TextStyle(fontSize: 12 * s, height: 1.2, fontWeight: FontWeight.w800, color: C.emerald, letterSpacing: 4 * s)),
        Text('v$kAppVersion', textDirection: TextDirection.ltr, style: TextStyle(fontSize: 10 * s + 1.5, height: 1.3, fontWeight: FontWeight.w600, color: C.muted)),
      ]),
    ]);
  }
}

// ==================== الشاشة الرئيسية ====================

class HomeShell extends StatefulWidget {
  final MoneyData data;
  final Future<void> Function(MoneyData) onReplace;
  const HomeShell({super.key, required this.data, required this.onReplace});
  @override
  State<HomeShell> createState() => _HomeShellState();
}

class _HomeShellState extends State<HomeShell> with WidgetsBindingObserver {
  int tab = 0;
  String month = monthKeyOf(DateTime.now());
  Timer? _backupTimer;
  /// بيانات التليفون ده (اللي بتتحفظ)
  MoneyData get own => widget.data;
  /// اللي ظاهر على الشاشة: تليفوني، أو التليفون التاني لو بتتفرج عليه
  MoneyData get d => _view ?? widget.data;
  MoneyData? _view;
  String _viewPid = '';
  bool get viewOnly => _view != null;
  /// v6: مفتاح الأرقام المخفية (تليفوني غير التليفون التاني)
  String get viewKey => viewOnly ? 'v:$_viewPid:' : '';
  String get viewName => d.badgeName;
  PeerInfo? get viewInfo {
    if (!viewOnly) return null;
    for (final p in own.knownPeers()) {
      if (p.id == _viewPid) return p;
    }
    return null;
  }

  /// في وضع الفرجة: أي تعديل ممنوع
  bool blockedInView() {
    if (!viewOnly) return false;
    toast(context, 'ده ${phoneWord(viewName)} — التعديل من عليه هو', bad: true);
    return true;
  }

  void viewPeer(String pid) {
    final v = own.peerView(pid);
    if (v == null) {
      toast(context, 'مفيش نسخة من التليفون ده — دوس تحديث', bad: true);
      return;
    }
    balanceGuard.scope = pid;
    setState(() {
      _view = v;
      _viewPid = pid;
    });
  }

  void exitView() {
    if (!viewOnly) return;
    balanceGuard.scope = '';
    setState(() {
      _view = null;
      _viewPid = '';
    });
  }

  /// بعد «تحديث»: لو بتتفرج، اعرض آخر نسخة
  void _refreshView() {
    if (!viewOnly) return;
    final v = own.peerView(_viewPid);
    setState(() => _view = v);
  }

  @override
  void didUpdateWidget(covariant HomeShell old) {
    super.didUpdateWidget(old);
    if (!identical(old.data, widget.data)) {
      _view = null;
      _viewPid = '';
      balanceGuard.attach(own, persist);
    }
  }

  @override
  void initState() {
    super.initState();
    WidgetsBinding.instance.addObserver(this);
    balanceGuard.attach(own, persist);
    WidgetsBinding.instance.addPostFrameCallback((_) => _checkStorage());
    // v9: التنبيهات تتجدول من جديد مع كل فتحة
    if (own.remindersOn) Notifier.scheduleSoon(own);
    _initShortcuts();
  }

  /// v9: اختصارات أيقونة التطبيق (دوس مطوّل على الأيقونة): «مصروف» و«🎤 قول»
  void _initShortcuts() {
    if (!Platform.isAndroid) return;
    try {
      const qa = QuickActions();
      qa.initialize((t) {
        WidgetsBinding.instance.addPostFrameCallback((_) {
          if (!mounted) return;
          exitView();
          if (t == 'a2r_expense') openForm(tExpense);
          if (t == 'a2r_voice') openForm(tExpense, autoVoice: true);
        });
      }).catchError((_) {});
      qa.setShortcutItems(const [
        ShortcutItem(type: 'a2r_expense', localizedTitle: 'مصروف'),
        ShortcutItem(type: 'a2r_voice', localizedTitle: '🎤 قول المصروف'),
      ]).catchError((_) {});
    } catch (_) {}
  }

  @override
  void dispose() {
    WidgetsBinding.instance.removeObserver(this);
    _backupTimer?.cancel();
    super.dispose();
  }

  @override
  void didChangeAppLifecycleState(AppLifecycleState s) {
    // v6: أي رقم رصيد باين يتخبى لما التطبيق يروح الخلفية
    if (s != AppLifecycleState.resumed) balanceGuard.hideAll();
    if (s == AppLifecycleState.paused) {
      _backupTimer?.cancel();
      writeAutoBackup(own);
    }
  }

  Future<void> _checkStorage() async {
    final d = own;
    if (await hasSharedStorageAccess()) {
      await writeAutoBackup(d);
      return;
    }
    if (!mounted) return;
    final ok = await confirmDialog(
        context,
        'صلاحية الملفات',
        'التطبيق محتاج صلاحية «كل الملفات» عشان يحفظ نسخة احتياطية تلقائي في فولدر A2R Money '
            '— فتفضل بياناتك لو مسحت التطبيق أو نزلت تحديث.',
        yes: 'اسمح',
        no: 'بعدين');
    if (ok) {
      await getAppFolder(requestPermissions: true);
      await writeAutoBackup(d);
    }
  }

  Future<void> persist() async {
    // دايمًا بيحفظ بيانات التليفون ده بس (عمر ما نسخة التليفون التاني بتتحفظ مكانها)
    final d = own;
    await Store.save(d);
    _backupTimer?.cancel();
    _backupTimer = Timer(const Duration(seconds: 4), () => writeAutoBackup(d));
    if (d.remindersOn) Notifier.scheduleSoon(d);
    if (mounted) setState(() {});
  }

  /// v9: بعد أي صرف — لو بند عدّى 80% أو 100% من ميزانيته (مرة واحدة لكل مستوى في الشهر)
  Future<void> checkBudgets(String mk) async {
    final hits = own.budgetCrossings(mk);
    if (hits.isEmpty) return;
    await Store.save(own);
    for (final b in hits) {
      final msg = b.level >= 100
          ? 'ميزانية «${b.key}» خلصت: اتصرف ${egp(b.spent)} من ${egp(b.limit)}'
          : 'ميزانية «${b.key}» قرّبت تخلص: ${b.pct}% (${egp(b.spent)} من ${egp(b.limit)})';
      if (mounted) toast(context, msg, bad: b.level >= 100);
      if (own.remindersOn) await Notifier.showNow('budget|$mk|${b.key}|${b.level}', 'الميزانية', msg);
    }
  }

  Future<Txn?> openForm(String type,
      {Txn? existing, Bill? bill, String? billMonth, String? personId, Txn? prefill, String? contextLine, bool autoVoice = false}) async {
    if (blockedInView()) return null;
    final r = await Navigator.push<TxnFormResult>(
      context,
      MaterialPageRoute(
          builder: (_) => TxnFormScreen(
              data: d,
              type: type,
              existing: existing,
              bill: bill,
              billMonth: billMonth,
              presetPersonId: personId,
              prefill: prefill,
              contextLine: contextLine,
              autoVoice: autoVoice)),
    );
    if (r == null) {
      await persist(); // ممكن يكون اتضاف شخص أو بند
      return null;
    }
    if (r.resend && existing != null) {
      await sendTransfer(existing);
      return null;
    }
    if (r.deleted && existing != null) {
      d.removeTxn(existing.id);
      await persist();
      if (mounted) toast(context, 'اتمسحت');
      return null;
    }
    if (r.saved != null) {
      d.upsert(r.saved!);
      await persist();
      if (mounted) {
        final t = r.saved!;
        toast(context,
            balanceGuard.enabled
                ? '${kTypeLabels[t.type]} ${balanceGuard.txn(t)} • ${d.placeName(t.placeId)}'
                : '${kTypeLabels[t.type]} ${egp(t.amount)} • ${d.placeName(t.placeId)} دلوقتي ${egp(d.balanceOf(t.placeId))}');
        // v9: «حوّل» ← المشاركة على طول (من غير سؤال). وتقدر تبعته تاني من العملية نفسها.
        if (t.type == tToPhone && existing == null) await sendTransfer(t);
        if (t.isSpend) await checkBudgets(monthKeyOf(parseIso(t.date)));
      }
      return r.saved;
    }
    return null;
  }

  /// ملف التحويل ← واتساب (أو أي برنامج)
  Future<void> sendTransfer(Txn t) async {
    final d = own;
    try {
      Directory out;
      try {
        final dir = await getAppFolder();
        out = Directory('${dir.path}/Transfers');
        if (!await out.exists()) await out.create(recursive: true);
      } catch (_) {
        out = await getTemporaryDirectory();
      }
      final f = File('${out.path}/$kTransferFilePrefix${t.date}_${t.id.substring(max(0, t.id.length - 8))}.json');
      await f.writeAsString(jsonEncode(d.transferPayload(t)), flush: true);
      await Share.shareXFiles([XFile(f.path, mimeType: 'application/json')],
          text: 'A2R Money — تحويل ${egp(t.amount)} للتليفون التاني');
    } catch (e) {
      if (mounted) toast(context, 'الملف ماتبعتش: $e', bad: true);
    }
  }

  /// استلام تحويل من التليفون التاني (بإيدك من أي فولدر)
  Future<void> receiveTransfer() async {
    if (blockedInView()) return;
    final d = own;
    await getAppFolder(requestPermissions: true);
    final files = await listTransferFiles(d);
    if (!mounted) return;
    final pick = await showModalBottomSheet<FoundFile>(
      context: context,
      isScrollControlled: true,
      builder: (c) => SafeArea(
        child: Padding(
          padding: const EdgeInsets.fromLTRB(16, 18, 16, 12),
          child: Column(mainAxisSize: MainAxisSize.min, crossAxisAlignment: CrossAxisAlignment.stretch, children: [
            Text('تحويلات من ${d.otherName}', style: const TextStyle(fontSize: 18, fontWeight: FontWeight.w800)),
            const Text('من واتساب و Download — افتح الملف في الشات مرة الأول عشان يتنزل', style: TextStyle(color: C.muted, fontSize: 12)),
            const SizedBox(height: 10),
            if (files.isEmpty)
              const Padding(
                padding: EdgeInsets.all(16),
                child: Text('مفيش ملفات تحويل. خلي التليفون التاني يسجّل «حوّل فلوس» ويبعت الملف على واتساب.',
                    style: TextStyle(color: C.muted)),
              ),
            Flexible(
              child: ListView(shrinkWrap: true, children: [
                for (final f in files)
                  ListTile(
                    leading: Icon(Icons.install_mobile_rounded,
                        color: d.hasReceivedTransfer('${f.json['id']}') ? C.muted : C.emerald),
                    title: Text(f.label, style: const TextStyle(fontWeight: FontWeight.w700)),
                    subtitle: Text(
                        [
                          'من ${f.json['fromPhoneName'] ?? d.otherName}',
                          if ('${f.json['note'] ?? ''}'.trim().isNotEmpty) '${f.json['note']}',
                        ].join(' • '),
                        style: const TextStyle(color: C.muted, fontSize: 12)),
                    onTap: () => Navigator.pop(c, f),
                  ),
              ]),
            ),
          ]),
        ),
      ),
    );
    if (pick == null || !mounted) return;
    if (d.hasReceivedTransfer('${pick.json['id']}')) {
      toast(context, 'التحويل ده اتسجل قبل كده', bad: true);
      return;
    }
    if ('${pick.json['fromPhoneId']}' == d.phoneId) {
      toast(context, 'التحويل ده طالع من التليفون ده نفسه — افتحه على التليفون التاني', bad: true);
      return;
    }
    final res = await receiveOneTransfer(pick.json);
    if (res == 2 && mounted) toast(context, 'اتربط باللي سجلته بإيدك — مش هيتسجل مرتين');
  }

  /// البادج اللي فوق ← تبديل الفرجة بين التليفونين (تغيير الاسم من الإعدادات بس)
  Future<void> phoneSheet() async {
    final ps = own.knownPeers();
    final pick = await showModalBottomSheet<String>(
      context: context,
      builder: (c) => SafeArea(
        child: Padding(
          padding: const EdgeInsets.fromLTRB(16, 18, 16, 12),
          child: Column(mainAxisSize: MainAxisSize.min, crossAxisAlignment: CrossAxisAlignment.stretch, children: [
            const Text('تتفرج على أنهي تليفون؟', style: TextStyle(fontSize: 18, fontWeight: FontWeight.w800)),
            const SizedBox(height: 10),
            _phoneChoice(c, '', '${own.badgeName} (ده)', 'تليفونك — تقدر تسجّل وتعدّل', !viewOnly, C.gold),
            for (final p in ps) ...[
              const SizedBox(height: 8),
              _phoneChoice(c, p.id, p.label,
                  'آخر نسخة: ${fmtStamp(p.at)}${p.partial ? ' • نسخة قديمة' : ''} — فرجة بس', _viewPid == p.id, C.blue),
            ],
            if (ps.isEmpty) ...[
              const SizedBox(height: 12),
              const Text('لسه ماستلمتش نسخة من التليفون التاني — دوس تحديث',
                  textAlign: TextAlign.center, style: TextStyle(color: C.muted)),
              const SizedBox(height: 8),
              FilledButton.icon(
                onPressed: () => Navigator.pop(c, '#sync'),
                icon: const Icon(Icons.sync_rounded),
                label: const Text('تحديث'),
              ),
            ],
          ]),
        ),
      ),
    );
    if (pick == null || !mounted) return;
    if (pick == '#sync') {
      await syncNow();
      if (!mounted) return;
      final ps2 = own.knownPeers();
      if (ps2.isNotEmpty) viewPeer(ps2.first.id);
      return;
    }
    if (pick.isEmpty) {
      exitView();
    } else {
      viewPeer(pick);
    }
  }

  Widget _phoneChoice(BuildContext c, String id, String title, String sub, bool selected, Color color) => ListTile(
        shape: RoundedRectangleBorder(
            borderRadius: BorderRadius.circular(14), side: BorderSide(color: selected ? color : C.line, width: selected ? 1.6 : 1)),
        tileColor: selected ? color.withValues(alpha: 0.10) : null,
        leading: Icon(id.isEmpty ? Icons.phone_android_rounded : Icons.visibility_rounded, color: color),
        title: Text(title, maxLines: 1, overflow: TextOverflow.ellipsis, style: const TextStyle(fontWeight: FontWeight.w800)),
        subtitle: Text(sub, style: const TextStyle(color: C.muted, fontSize: 12)),
        trailing: selected ? Icon(Icons.check_circle_rounded, color: color) : null,
        onTap: () => Navigator.pop(c, id),
      );

  /// عملية في وضع الفرجة: تفاصيل بس
  Future<void> showTxnInfo(Txn t) async {
    final v = d;
    await showModalBottomSheet<void>(
      context: context,
      isScrollControlled: true,
      builder: (c) => SafeArea(
        child: SingleChildScrollView(
          child: Padding(
          padding: const EdgeInsets.fromLTRB(16, 18, 16, 16),
          child: Column(mainAxisSize: MainAxisSize.min, crossAxisAlignment: CrossAxisAlignment.stretch, children: [
            if (!isBalanceTxn(t.type))
              Text('${kTypeLabels[t.type] ?? t.type} • ${egp(t.amount)}', style: const TextStyle(fontSize: 18, fontWeight: FontWeight.w800))
            else
              Row(children: [
                Text('${kTypeLabels[t.type] ?? t.type} • ', style: const TextStyle(fontSize: 18, fontWeight: FontWeight.w800)),
                MaskedAmount(keyId: 'txn:${t.id}', places: txnPlaces(t), text: egp(t.amount), style: const TextStyle(fontSize: 18, fontWeight: FontWeight.w800)),
              ]),
            const SizedBox(height: 8),
            Text('التاريخ: ${arDateShort(t.date)}', style: const TextStyle(color: C.muted)),
            if (t.placeId.isNotEmpty) Text('المكان: ${v.placeName(t.placeId)}', style: const TextStyle(color: C.muted)),
            if (t.toPlaceId.isNotEmpty) Text('لـ: ${v.placeName(t.toPlaceId)}', style: const TextStyle(color: C.muted)),
            if (t.category.isNotEmpty) Text('البند: ${t.group.isEmpty ? '' : '${t.group} • '}${t.category}', style: const TextStyle(color: C.muted)),
            if (t.personId.isNotEmpty) Text('الشخص: ${v.personById(t.personId)?.name ?? ''}', style: const TextStyle(color: C.muted)),
            if (t.note.isNotEmpty) Text('ملاحظة: ${t.note}', style: const TextStyle(color: C.muted)),
            if (t.items.isNotEmpty) ...[
              const SizedBox(height: 8),
              const Text('تفاصيل الصرف', style: TextStyle(color: C.gold, fontWeight: FontWeight.w800)),
              for (final it in t.items)
                Row(children: [
                  Expanded(child: Text('• ${it.name}')),
                  Text(it.amount == null ? '—' : egp(it.amount!), style: const TextStyle(fontWeight: FontWeight.w700)),
                ]),
              if (t.itemsRemainder > 0)
                Row(children: [
                  const Expanded(child: Text('• من غير تفصيل', style: TextStyle(color: C.muted))),
                  Text(egp(t.itemsRemainder), style: const TextStyle(color: C.muted)),
                ]),
            ],
            if (t.byOther) ...[
              const SizedBox(height: 10),
              AuthorChip(t: t),
            ],
            if (t.photo.isNotEmpty) ...[
              const SizedBox(height: 10),
              ReceiptPhoto(name: t.photo),
            ],
            const SizedBox(height: 12),
            if (t.pending && t.authorId == own.phoneId)
              FilledButton.icon(
                style: FilledButton.styleFrom(backgroundColor: C.red, foregroundColor: Colors.white),
                onPressed: () {
                  Navigator.pop(c);
                  deletePeerEntry(t);
                },
                icon: const Icon(Icons.delete_outline_rounded),
                label: const Text('امسحه (لسه ماوصلش)'),
              )
            else
              Text('ده ${phoneWord(viewName)} — التعديل من عليه هو', style: const TextStyle(color: C.blue, fontWeight: FontWeight.w700)),
          ]),
        ),
        ),
      ),
    );
  }

  /// «ابعت نسختي»: الشهر ده أو كل الشهور + القوايم ← واتساب
  Future<void> sendCopy() async {
    final d = own;
    final scope = await showModalBottomSheet<String>(
      context: context,
      builder: (c) => SafeArea(
        child: Padding(
          padding: const EdgeInsets.fromLTRB(16, 18, 16, 12),
          child: Column(mainAxisSize: MainAxisSize.min, crossAxisAlignment: CrossAxisAlignment.stretch, children: [
            Text('ابعت نسختي لـ ${d.otherName}', style: const TextStyle(fontSize: 18, fontWeight: FontWeight.w800)),
            const Text('عملياتك + القوايم. التليفون التاني بيبدّل نسختك القديمة بالجديدة — مفيش تكرار، وأرصدته مابتتلمسش.',
                style: TextStyle(color: C.muted, fontSize: 12.5)),
            const SizedBox(height: 12),
            ListTile(
              shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(14), side: const BorderSide(color: C.line)),
              leading: const Icon(Icons.all_inclusive_rounded, color: C.gold),
              title: const Text('كل الشهور (أحسن)'),
              onTap: () => Navigator.pop(c, 'all'),
            ),
            const SizedBox(height: 8),
            ListTile(
              shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(14), side: const BorderSide(color: C.line)),
              leading: const Icon(Icons.calendar_month_rounded, color: C.emerald),
              title: Text('${monthLabel(month)} بس'),
              onTap: () => Navigator.pop(c, month),
            ),
          ]),
        ),
      ),
    );
    if (scope == null || !mounted) return;
    try {
      Directory out;
      try {
        final dir = await getAppFolder();
        out = Directory('${dir.path}/Copies');
        if (!await out.exists()) await out.create(recursive: true);
      } catch (_) {
        out = await getTemporaryDirectory();
      }
      final now = DateTime.now();
      final f = File('${out.path}/$kCopyFilePrefix${isoDate(now)}_${two(now.hour)}${two(now.minute)}${two(now.second)}.json');
      await f.writeAsString(jsonEncode(d.exportCopy(month: scope == 'all' ? null : scope)), flush: true);
      await Share.shareXFiles([XFile(f.path, mimeType: 'application/json')],
          text: 'A2R Money — نسخة ${d.badgeName}${scope == 'all' ? '' : ' (${monthLabel(scope)})'}');
    } catch (e) {
      if (mounted) toast(context, 'الملف ماتبعتش: $e', bad: true);
    }
  }

  /// اختيار فولدر الاستلام (بيتحفظ)
  Future<bool> chooseSyncFolder() async {
    final d = own;
    await getAppFolder(requestPermissions: true);
    if (!mounted) return false;
    final p = await Navigator.push<String>(context, MaterialPageRoute(builder: (_) => FolderPickerScreen(current: d.syncFolder)));
    if (p == null || p.isEmpty) return false;
    d.syncFolder = p;
    await persist();
    return true;
  }

  /// «تحديث»: أحدث نسخة من التليفون التاني من الفولدر المحفوظ + القوايم + التحويلات
  Future<void> syncNow() async {
    final d = own;
    if (d.syncFolder.isEmpty) {
      final ok = await chooseSyncFolder();
      if (!ok || !mounted) return;
    }
    await getAppFolder(requestPermissions: true);
    List<Map<String, dynamic>> files;
    try {
      if (!await Directory(d.syncFolder).exists()) {
        if (!mounted) return;
        final change = await confirmDialog(context, 'الفولدر مش موجود', '${d.syncFolder}\nتختار فولدر تاني؟', yes: 'اختار');
        if (change) await chooseSyncFolder();
        return;
      }
      files = await readSyncFolder(d.syncFolder);
    } catch (e) {
      if (mounted) toast(context, 'مقدرتش أقرا الفولدر: $e', bad: true);
      return;
    }
    final plan = d.planSync(files);
    if (!mounted) return;
    if (plan.isEmpty) {
      toast(context, 'مفيش نسخة أحدث من ${d.otherName}');
      return;
    }
    final msgs = <String>[];
    var changed = false;
    String latestName = '', latestAt = '';
    for (final j in [...plan.copies, ...plan.months]) {
      final r = d.importCopyJson(j);
      if (r.ok) {
        changed = true;
        if (r.exportedAt.compareTo(latestAt) > 0) {
          latestAt = r.exportedAt;
          latestName = r.fromName;
        }
      }
    }
    if (latestAt.isNotEmpty) {
      final w = DateTime.tryParse(latestAt)?.toLocal();
      msgs.add('اتحدث — آخر نسخة من $latestName ${w == null ? '' : '${arDateShort(isoDate(w))} ${two(w.hour)}:${two(w.minute)}'}');
    }
    var listsAdded = 0;
    for (final j in plan.lists) {
      final r = d.mergeListsJson(j, addPlaces: false);
      if (r.ok && r.total > 0) {
        listsAdded += r.total;
        changed = true;
      }
    }
    if (listsAdded > 0) msgs.add('اتضاف $listsAdded من القوايم');
    if (changed) await persist();
    if (!mounted) return;
    _refreshView();
    // التحويلات (من الملفات الصغيرة أو من جوه النسخة): مرة واحدة بس لكل رقم تحويل
    var trDone = 0, trLinked = 0;
    for (final j in plan.transfers) {
      if (!mounted) return;
      if (d.hasReceivedTransfer('${j['id']}')) continue;
      final ok = await receiveOneTransfer(j);
      if (ok == 1) trDone++;
      if (ok == 2) trLinked++;
    }
    if (trLinked > 0) msgs.add('$trLinked تحويل اتربط باللي سجلته بإيدك (من غير تكرار)');
    if (trDone > 0) msgs.add('اتسجل $trDone تحويل');
    if (plan.transfers.length > trDone + trLinked) msgs.add('${plan.transfers.length - trDone} تحويل لسه مستني (دوس تحديث تاني)');
    if (mounted) toast(context, msgs.isEmpty ? 'مفيش نسخة أحدث من ${d.otherName}' : msgs.join(' • '));
  }

  /// v9: تحويل واحد جاي: لو في «إضافة رصيد» بإيدك زيه ← «ده نفس اللي سجلته بإيدك؟»
  /// غير كده ← المكان المحفوظ (أو تختار). 0 = لسه • 1 = اتسجل • 2 = اتربط • 3 = اتجاهل
  Future<int> receiveOneTransfer(Map<String, dynamic> j) async {
    final d = own;
    final amt = (j['amount'] as num?)?.toInt() ?? 0;
    final from = '${j['fromPhoneName'] ?? d.otherName}';
    final m = d.manualMatchFor(j);
    if (m != null && mounted) {
      final same = await confirmDialog(
          context,
          'ده نفس اللي سجلته بإيدك؟',
          'جالك تحويل ${balanceGuard.text(amt)} من $from يوم ${arDateShort('${j['date']}')}.\n'
              'وانت مسجّل بإيدك «إضافة رصيد» ${balanceGuard.text(m.amount)} في ${d.placeName(m.placeId)} يوم ${arDateShort(m.date)} (من التليفون التاني).\n\n'
              'آه = نفس الفلوس (مش هتتسجل مرتين) • لأ = سجّل التحويل كمان',
          yes: 'آه ده هو',
          no: 'لأ، سجّله');
      if (same) {
        d.linkManualTransfer(m, j);
        await persist();
        return 2;
      }
    }
    if (!mounted) return 0;
    String? pid = d.placeById(d.transferInPlaceId) != null ? d.transferInPlaceId : null;
    if (pid == null) {
      pid = await pickPlace(context, d, title: 'تحويل ${balanceGuard.text(amt)} من $from — هيدخل فين؟');
      if (pid == null) {
        if (!mounted) return 0;
        final ign = await confirmDialog(context, 'تسيبه للمرة الجاية؟',
            'تحويل ${balanceGuard.text(amt)} من $from يوم ${arDateShort('${j['date']}')}.\nلو اتسجل قبل كده بطريقة تانية تقدر تتجاهله خالص.',
            yes: 'تجاهله خالص', no: 'سيبه للمرة الجاية', danger: true);
        if (ign) {
          d.trIgnored.add('${j['id']}');
          await persist();
          return 3;
        }
        return 0;
      }
      if (!mounted) return 0;
      final remember = await confirmDialog(context, 'المرة الجاية كمان؟',
          'التحويلات اللي جاية تدخل ${d.placeName(pid)} على طول من غير ما أسألك؟ (تقدر تغيّره من الإعدادات)',
          yes: 'آه على طول', no: 'لأ اسألني');
      if (remember) d.transferInPlaceId = pid;
    }
    final r = d.importTransferJson(j, pid);
    if (r.ok) await persist();
    if (mounted) toast(context, r.message, bad: !r.ok);
    return r.ok ? 1 : 0;
  }

  /// «ابدأ بأرصدتك»: كل الأماكن في شاشة واحدة
  Future<void> openStartBalances() async {
    if (blockedInView()) return;
    final d = own;
    if (balanceGuard.enabled && !await askPin(context, title: 'الرقم السري عشان تشوف الأرصدة')) return;
    if (!mounted) return;
    final ok = await Navigator.push<bool>(context, MaterialPageRoute(builder: (_) => StartBalancesScreen(data: d)));
    if (ok == true) {
      await persist();
      if (mounted) toast(context, 'اتحفظت الأرصدة • الإجمالي ${balanceGuard.text(d.totalBalance)}');
    }
  }

  Future<void> openTxn(Txn t) => viewOnly
      ? showTxnInfo(t)
      : openForm(t.type, existing: t, bill: (t.type == tBill || t.type == tTrustPay) ? d.billById(t.billId) : null);

  /// v6: وانا بتفرج على التليفون التاني ← أسجّل له مصروف من أماكنه. بيتحفظ عندي «لسه ماوصلتش» ويتبعت مع «ابعت نسختي».
  Future<void> openPeerExpense() async {
    if (!viewOnly) return;
    final pid = _viewPid, name = viewName;
    final v = d;
    if (v.activePlaces.isEmpty) {
      toast(context, 'مفيش أماكن في نسخة $name — خليه يبعت نسخة جديدة', bad: true);
      return;
    }
    final r = await Navigator.push<TxnFormResult>(
      context,
      MaterialPageRoute(builder: (_) => TxnFormScreen(data: v, type: tExpense, forName: name)),
    );
    if (r?.saved == null || !mounted) return;
    final x = own.addPeerEntry(pid, name, r!.saved!);
    own.learnItems(x.copy()); // أسماء الأصناف تبقى اختيار عندي كمان
    await persist();
    if (!mounted) return;
    _refreshView();
    final go = await confirmDialog(
        context,
        'اتسجل لـ $name',
        '${egp(x.amount)} • ${x.category}\n'
            'هيبان عنده باسمك ولونه مختلف لما توصله نسختك ويدوس «تحديث».\n'
            'تبعت نسختك دلوقتي؟',
        yes: 'ابعت نسختي',
        no: 'بعدين');
    if (go && mounted) await sendCopy();
  }

  /// v6: مسح مصروف سجّلته للتليفون التاني (لسه ماوصلوش)
  Future<void> deletePeerEntry(Txn t) async {
    final ok = await confirmDialog(context, 'تمسحه؟', '${egp(t.amount)} • ${t.category}\nلسه ماوصلش لـ $viewName — هيتشال ومش هيتبعت.',
        yes: 'امسح', danger: true);
    if (!ok) return;
    own.removePeerEntry(t.id);
    await persist();
    _refreshView();
    if (mounted) toast(context, 'اتمسح');
  }

  Future<void> deleteTxn(Txn t) async {
    if (blockedInView()) return;
    final ok = await confirmDialog(context, 'مسح العملية؟', '${kTypeLabels[t.type]} ${balanceGuard.txn(t)} • ${arDateShort(t.date)}',
        yes: 'امسح', danger: true);
    if (!ok) return;
    d.removeTxn(t.id);
    await persist();
  }

  void setMonth(String m) => setState(() => month = m);
  void goTab(int i) {
    balanceGuard.hideAll();
    setState(() => tab = i);
  }

  void quickAdd() {
    if (blockedInView()) return;
    showModalBottomSheet(
      context: context,
      builder: (c) => SafeArea(
        child: Padding(
          padding: const EdgeInsets.fromLTRB(16, 18, 16, 14),
          child: Column(mainAxisSize: MainAxisSize.min, crossAxisAlignment: CrossAxisAlignment.stretch, children: [
            const Text('تسجّل إيه؟', style: TextStyle(fontSize: 18, fontWeight: FontWeight.w800)),
            const SizedBox(height: 12),
            GridView.count(
              crossAxisCount: 3,
              shrinkWrap: true,
              mainAxisSpacing: 10,
              crossAxisSpacing: 10,
              physics: const NeverScrollableScrollPhysics(),
              children: [
                for (final t in [tExpense, tWithdraw, tAdd, tTransfer, tAdvance, tRepay, tToPhone, tFromPhone, tTrustIn])
                  InkWell(
                    borderRadius: BorderRadius.circular(18),
                    onTap: () {
                      Navigator.pop(c);
                      if (t == tFromPhone) {
                        receiveTransfer();
                      } else {
                        openForm(t);
                      }
                    },
                    child: Container(
                      decoration: BoxDecoration(
                          color: typeColor(t).withValues(alpha: 0.12),
                          borderRadius: BorderRadius.circular(18),
                          border: Border.all(color: typeColor(t).withValues(alpha: 0.45))),
                      child: Column(mainAxisAlignment: MainAxisAlignment.center, children: [
                        Icon(typeIcon(t), color: typeColor(t), size: 30),
                        const SizedBox(height: 6),
                        Text(t == tToPhone ? 'حوّل لـ ${d.otherName}' : t == tFromPhone ? 'استلم تحويل' : kTypeLabels[t]!, maxLines: 2, overflow: TextOverflow.ellipsis,
                            textAlign: TextAlign.center, style: const TextStyle(fontWeight: FontWeight.w800)),
                      ]),
                    ),
                  ),
              ],
            ),
          ]),
        ),
      ),
    );
  }

  @override
  Widget build(BuildContext context) {
    final due = d.dueBills(monthKeyOf(DateTime.now()), DateTime.now()).length;
    final pages = [
      HomeTab(shell: this),
      RecordsTab(shell: this),
      AdvancesTab(shell: this),
      BillsTab(shell: this),
      MonthTab(shell: this),
    ];
    return Scaffold(
      appBar: AppBar(
        titleSpacing: 16,
        title: const BrandHeader(small: true),
        actions: [
          Center(child: PhoneBadge(data: d, onTap: phoneSheet, viewing: viewOnly)),
          IconButton(
            tooltip: 'الإعدادات',
            icon: const Icon(Icons.tune_rounded),
            onPressed: () async {
              exitView(); // الإعدادات دايمًا بتاعة التليفون ده
              balanceGuard.hideAll();
              await Navigator.push(context, MaterialPageRoute(builder: (_) => SettingsScreen(shell: this)));
              await persist();
            },
          ),
        ],
      ),
      body: viewOnly
          ? Column(children: [
              ViewBanner(
                name: viewName,
                at: viewInfo?.at ?? '',
                partial: viewInfo?.partial ?? false,
                onSync: syncNow,
                onBack: exitView,
              ),
              Expanded(child: pages[tab]),
            ])
          : pages[tab],
      floatingActionButton: viewOnly
          ? (tab <= 1
              ? FloatingActionButton.extended(
                  backgroundColor: C.mine,
                  foregroundColor: Colors.black,
                  onPressed: openPeerExpense,
                  icon: const Icon(Icons.add_shopping_cart_rounded),
                  label: Text('مصروف لـ $viewName', maxLines: 1, overflow: TextOverflow.ellipsis, style: const TextStyle(fontWeight: FontWeight.w800)),
                )
              : null)
          : tab <= 2
              ? FloatingActionButton.extended(
                  onPressed: tab == 2 ? () => openForm(tAdvance) : quickAdd,
                  icon: const Icon(Icons.add_rounded),
                  label: Text(tab == 2 ? 'سلفة' : 'تسجيل', style: const TextStyle(fontWeight: FontWeight.w800)),
                )
              : null,
      bottomNavigationBar: NavigationBar(
        selectedIndex: tab,
        onDestinationSelected: goTab,
        destinations: [
          const NavigationDestination(icon: Icon(Icons.home_outlined), selectedIcon: Icon(Icons.home_rounded), label: 'الرئيسية'),
          const NavigationDestination(icon: Icon(Icons.list_alt_outlined), selectedIcon: Icon(Icons.list_alt_rounded), label: 'العمليات'),
          const NavigationDestination(icon: Icon(Icons.handshake_outlined), selectedIcon: Icon(Icons.handshake_rounded), label: 'السلف'),
          NavigationDestination(
              icon: Badge(isLabelVisible: due > 0, label: Text('$due'), child: const Icon(Icons.receipt_long_outlined)),
              selectedIcon: Badge(isLabelVisible: due > 0, label: Text('$due'), child: const Icon(Icons.receipt_long_rounded)),
              label: 'الفواتير'),
          const NavigationDestination(icon: Icon(Icons.insights_outlined), selectedIcon: Icon(Icons.insights_rounded), label: 'الشهر'),
        ],
      ),
    );
  }
}

// ---------- الرئيسية ----------

class HomeTab extends StatelessWidget {
  final _HomeShellState shell;
  const HomeTab({super.key, required this.shell});

  @override
  Widget build(BuildContext context) {
    final d = shell.d;
    final mk = monthKeyOf(DateTime.now());
    final s = d.ownSummary(mk);
    final total = d.totalBalance;
    final due = d.dueBills(mk, DateTime.now());
    final recent = d.monthTxns(mk).take(5).toList();
    return ListView(padding: const EdgeInsets.fromLTRB(16, 6, 16, 100), children: [
      if (d.isEmptyStart && !shell.viewOnly)
        Padding(
          padding: const EdgeInsets.only(bottom: 12),
          child: InkWell(
            borderRadius: BorderRadius.circular(22),
            onTap: shell.openStartBalances,
            child: Container(
              padding: const EdgeInsets.all(16),
              decoration: BoxDecoration(
                borderRadius: BorderRadius.circular(22),
                color: C.gold.withValues(alpha: 0.12),
                border: Border.all(color: C.gold, width: 1.4),
              ),
              child: const Row(children: [
                Icon(Icons.account_balance_wallet_rounded, color: C.gold, size: 34),
                SizedBox(width: 12),
                Expanded(
                  child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
                    Text('ابدأ بأرصدتك', style: TextStyle(fontSize: 17, fontWeight: FontWeight.w900, color: C.gold)),
                    SizedBox(height: 2),
                    Text('اكتب الفلوس اللي معاك دلوقتي في كل مكان (كاش، بنك، محفظة) مرة واحدة',
                        style: TextStyle(fontSize: 12.5, color: C.muted)),
                  ]),
                ),
                Icon(Icons.chevron_left_rounded, color: C.gold),
              ]),
            ),
          ),
        ),
      Container(
        padding: const EdgeInsets.all(20),
        decoration: BoxDecoration(
          borderRadius: BorderRadius.circular(26),
          gradient: const LinearGradient(
              colors: [Color(0xFF0E5A50), Color(0xFF0A3D3A), Color(0xFF173B2A)],
              begin: Alignment.topRight,
              end: Alignment.bottomLeft),
          border: Border.all(color: C.gold.withValues(alpha: 0.45)),
          boxShadow: [BoxShadow(color: Colors.black.withValues(alpha: 0.35), blurRadius: 18, offset: const Offset(0, 8))],
        ),
        child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
          Row(children: [
            const Text('إجمالي الرصيد', style: TextStyle(color: C.muted, fontWeight: FontWeight.w700)),
            const Spacer(),
            Text(d.phoneName, style: const TextStyle(color: C.muted, fontSize: 12)),
          ]),
          const SizedBox(height: 6),
          FittedBox(
            fit: BoxFit.scaleDown,
            alignment: AlignmentDirectional.centerStart,
            child: MaskedAmount(
                keyId: '${shell.viewKey}total',
                text: egp(total),
                style: TextStyle(fontSize: 34, fontWeight: FontWeight.w900, color: total < 0 ? C.red : C.gold)),
          ),
          const SizedBox(height: 12),
          Row(children: [
            Expanded(child: _mini('صرف ${arabicMonths[DateTime.now().month - 1]}', egp(s.totalSpend), C.red)),
            const SizedBox(width: 10),
            Expanded(child: _mini('اتضاف الشهر ده', egp(s.added), C.emerald, maskKey: '${shell.viewKey}added')),
          ]),
        ]),
      ),
      const SectionTitle('الأماكن'),
      SizedBox(
        height: 118,
        child: ListView(scrollDirection: Axis.horizontal, children: [
          for (final p in d.activePlaces)
            Padding(
              padding: const EdgeInsetsDirectional.only(end: 10),
              child: _placeCard(context, d, p),
            ),
        ]),
      ),
      if (!shell.viewOnly) const SizedBox(height: 12),
      if (!shell.viewOnly)
      Row(children: [
        for (final t in [tExpense, tWithdraw, tAdd, tTransfer])
          Expanded(
            child: Padding(
              padding: const EdgeInsets.symmetric(horizontal: 4),
              child: InkWell(
                borderRadius: BorderRadius.circular(16),
                onTap: () => shell.openForm(t),
                child: Container(
                  padding: const EdgeInsets.symmetric(vertical: 12),
                  decoration: BoxDecoration(
                      color: C.card, borderRadius: BorderRadius.circular(16), border: Border.all(color: C.line)),
                  child: Column(children: [
                    Icon(typeIcon(t), color: typeColor(t)),
                    const SizedBox(height: 4),
                    Text(kTypeLabels[t]!, style: const TextStyle(fontSize: 12, fontWeight: FontWeight.w700)),
                  ]),
                ),
              ),
            ),
          ),
      ]),
      if (!shell.viewOnly) HomePlanCards(shell: shell),
      if (due.isNotEmpty) ...[
        const SectionTitle('فواتير لازم تتدفع'),
        for (final b in due)
          Padding(
            padding: const EdgeInsets.only(bottom: 8),
            child: ListTile(
              tileColor: C.red.withValues(alpha: 0.10),
              shape: RoundedRectangleBorder(
                  borderRadius: BorderRadius.circular(16), side: BorderSide(color: C.red.withValues(alpha: 0.5))),
              leading: const Icon(Icons.notifications_active_rounded, color: C.red),
              title: Text(b.ownerId.isEmpty ? b.name : '${b.name} • ${d.personName(b.ownerId)}',
                  style: const TextStyle(fontWeight: FontWeight.w800)),
              subtitle: Text(billDueText(b, mk), style: const TextStyle(color: C.muted)),
              trailing: shell.viewOnly
                  ? null
                  : FilledButton(onPressed: () => shell.openForm(tBill, bill: b, billMonth: mk), child: const Text('ادفع')),
            ),
          ),
      ],
      if (d.totalAdvancesOut > 0) ...[
        const SectionTitle('السلف'),
        ListTile(
          tileColor: C.card,
          shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(16), side: const BorderSide(color: C.line)),
          leading: const Icon(Icons.handshake_rounded, color: C.violet),
          title: const Text('فلوس عند الناس', style: TextStyle(fontWeight: FontWeight.w700)),
          trailing: Text(egp(d.totalAdvancesOut), style: const TextStyle(fontWeight: FontWeight.w900, color: C.violet)),
          onTap: () => shell.goTab(2),
        ),
      ],
      SectionTitle('آخر العمليات',
          trailing: TextButton(onPressed: () => shell.goTab(1), child: const Text('الكل'))),
      if (recent.isEmpty)
        Padding(
          padding: const EdgeInsets.all(20),
          child: Text(shell.viewOnly ? 'مفيش عمليات الشهر ده' : 'لسه مفيش عمليات الشهر ده — دوس «تسجيل» تحت',
              textAlign: TextAlign.center, style: const TextStyle(color: C.muted)),
        ),
      for (final t in recent)
        TxnTile(data: d, t: t, onTap: () => shell.openTxn(t), onLongPress: shell.viewOnly ? null : () => shell.deleteTxn(t)),
    ]);
  }

  Widget _mini(String l, String v, Color c, {String? maskKey}) => Container(
        padding: const EdgeInsets.all(10),
        decoration: BoxDecoration(color: Colors.black.withValues(alpha: 0.18), borderRadius: BorderRadius.circular(14)),
        child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
          Text(l, style: const TextStyle(color: C.muted, fontSize: 11.5)),
          FittedBox(
              fit: BoxFit.scaleDown,
              alignment: AlignmentDirectional.centerStart,
              child: maskKey == null
                  ? Text(v, style: TextStyle(fontWeight: FontWeight.w900, color: c, fontSize: 16))
                  : MaskedAmount(keyId: maskKey, text: v, showIcon: false, style: TextStyle(fontWeight: FontWeight.w900, color: c, fontSize: 16))),
        ]),
      );

  Widget _placeCard(BuildContext context, MoneyData d, Place p) {
    final b = d.balanceOf(p.id);
    final c = placeColor(p.kind);
    return InkWell(
      borderRadius: BorderRadius.circular(20),
      onTap: () => Navigator.push(context, MaterialPageRoute(builder: (_) => PlaceDetailsScreen(shell: shell, place: p))),
      child: Container(
        width: 150,
        padding: const EdgeInsets.all(14),
        decoration: BoxDecoration(
          color: C.card,
          borderRadius: BorderRadius.circular(20),
          border: Border.all(color: c.withValues(alpha: 0.55)),
          gradient: LinearGradient(colors: [c.withValues(alpha: 0.16), C.card], begin: Alignment.topCenter, end: Alignment.bottomCenter),
        ),
        child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
          Row(children: [
            Icon(placeIcon(p.kind), color: c, size: 22),
            const SizedBox(width: 6),
            Expanded(child: Text(p.name, style: const TextStyle(fontWeight: FontWeight.w800), overflow: TextOverflow.ellipsis)),
          ]),
          const Spacer(),
          FittedBox(
            fit: BoxFit.scaleDown,
            alignment: AlignmentDirectional.centerStart,
            child: MaskedAmount(
                keyId: '${shell.viewKey}place:${p.id}',
                places: [p.id],
                text: money(b),
                showIcon: false,
                style: TextStyle(fontSize: 22, fontWeight: FontWeight.w900, color: b < 0 ? C.red : C.text)),
          ),
          const Text('جنيه', style: TextStyle(color: C.muted, fontSize: 11)),
        ]),
      ),
    );
  }
}

String billDueText(Bill b, String mk) {
  final due = b.dueIn(mk);
  final now = DateTime.now();
  final diff = due.difference(DateTime(now.year, now.month, now.day)).inDays;
  final when = '${arabicWeekdays[due.weekday - 1]} ${due.day}/${due.month}';
  if (diff < 0) return 'متأخرة ${-diff} يوم (معادها $when)';
  if (diff == 0) return 'معادها النهارده';
  return 'معادها $when (فاضل $diff يوم)';
}

class PlaceDetailsScreen extends StatefulWidget {
  final _HomeShellState shell;
  final Place place;
  const PlaceDetailsScreen({super.key, required this.shell, required this.place});
  @override
  State<PlaceDetailsScreen> createState() => _PlaceDetailsScreenState();
}

class _PlaceDetailsScreenState extends State<PlaceDetailsScreen> {
  @override
  void dispose() {
    balanceGuard.hideAll(); // v6: الرقم اللي اتفتح هنا يتخبى لما تخرج
    super.dispose();
  }

  @override
  Widget build(BuildContext context) {
    final d = widget.shell.d;
    final p = widget.place;
    final ts = d.txns.where((t) => t.placeId == p.id || t.toPlaceId == p.id).toList()
      ..sort((a, b) => b.date.compareTo(a.date) != 0 ? b.date.compareTo(a.date) : b.createdAt.compareTo(a.createdAt));
    final b = d.balanceOf(p.id);
    return Scaffold(
      appBar: AppBar(title: Text(p.name)),
      body: ListView(padding: const EdgeInsets.fromLTRB(16, 6, 16, 40), children: [
        Container(
          padding: const EdgeInsets.all(18),
          decoration: BoxDecoration(
              color: C.card, borderRadius: BorderRadius.circular(22), border: Border.all(color: placeColor(p.kind))),
          child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
            const Text('الرصيد', style: TextStyle(color: C.muted)),
            MaskedAmount(
                keyId: '${widget.shell.viewKey}details:${p.id}',
                places: [p.id],
                text: egp(b),
                style: TextStyle(fontSize: 30, fontWeight: FontWeight.w900, color: b < 0 ? C.red : C.gold)),
            Row(mainAxisSize: MainAxisSize.min, children: [
              const Text('رصيد البداية: ', style: TextStyle(color: C.muted, fontSize: 12)),
              MaskedAmount(
                  keyId: '${widget.shell.viewKey}details:${p.id}',
                  places: [p.id],
                  text: egp(p.opening),
                  showIcon: false,
                  style: const TextStyle(color: C.muted, fontSize: 12)),
            ]),
          ]),
        ),
        const SizedBox(height: 12),
        if (!widget.shell.viewOnly)
        Row(children: [
          Expanded(
            child: FilledButton.icon(
              onPressed: () async {
                widget.shell.d.lastInPlaceId = p.id;
                await widget.shell.openForm(tAdd);
                setState(() {});
              },
              icon: const Icon(Icons.add_card_rounded),
              label: const Text('إضافة رصيد'),
            ),
          ),
          const SizedBox(width: 10),
          Expanded(
            child: FilledButton.tonalIcon(
              onPressed: () async {
                widget.shell.d.lastPlaceId = p.id;
                await widget.shell.openForm(tWithdraw);
                setState(() {});
              },
              icon: const Icon(Icons.outbox_rounded),
              label: const Text('سحب'),
            ),
          ),
        ]),
        const SectionTitle('حركة المكان'),
        if (ts.isEmpty) const Text('مفيش حركة لسه', style: TextStyle(color: C.muted)),
        for (final t in ts)
          TxnTile(
              data: d,
              t: t,
              onTap: () async {
                widget.shell.openTxn(t);
              }),
      ]),
    );
  }
}

// ---------- العمليات (بحث وفلترة) ----------

class RecordsTab extends StatefulWidget {
  final _HomeShellState shell;
  const RecordsTab({super.key, required this.shell});
  @override
  State<RecordsTab> createState() => _RecordsTabState();
}

class _RecordsTabState extends State<RecordsTab> {
  String q = '';
  String filter = ''; // '' = الكل
  String placeFilter = '';
  bool allMonths = false; // البحث: الشهر ده / كل الشهور
  final qCtl = TextEditingController();

  @override
  void dispose() {
    qCtl.dispose();
    super.dispose();
  }

  @override
  Widget build(BuildContext context) {
    final sh = widget.shell;
    final d = sh.d;
    final nq = normalizeAr(q);
    final base = allMonths
        ? (List<Txn>.from(d.txns)
          ..sort((a, b) {
            final c = b.date.compareTo(a.date);
            return c != 0 ? c : b.createdAt.compareTo(a.createdAt);
          }))
        : d.monthTxns(sh.month);
    final rs = d.searchByName(q, month: allMonths ? null : sh.month);
    final list = base.where((t) {
      if (filter.isNotEmpty && t.type != filter) return false;
      if (placeFilter.isNotEmpty && t.placeId != placeFilter && t.toPlaceId != placeFilter) return false;
      if (nq.isEmpty) return true;
      if (rs.matched.containsKey(t.id)) return true;
      final hay = normalizeAr([
        t.note,
        t.category,
        ...t.items.map((e) => e.name),
        t.group,
        kTypeLabels[t.type] ?? '',
        d.personName(t.personId),
        d.placeName(t.placeId),
        if (t.toPlaceId.isNotEmpty) d.placeName(t.toPlaceId),
        money(t.amount).replaceAll(',', ''),
      ].join(' '));
      return hay.contains(nq);
    }).toList();
    final total = list.where((t) => t.isSpend).fold<int>(0, (s, t) => s + t.amount);
    String? lastDay;
    final children = <Widget>[];
    for (final t in list) {
      if (t.date != lastDay) {
        lastDay = t.date;
        children.add(Padding(
          padding: const EdgeInsets.fromLTRB(6, 10, 6, 6),
          child: Text(arDateShort(t.date), style: const TextStyle(color: C.gold, fontWeight: FontWeight.w800)),
        ));
      }
      children.add(TxnTile(
          data: d, t: t, hits: rs.matched[t.id], onTap: () => sh.openTxn(t), onLongPress: () => sh.deleteTxn(t)));
    }
    final showTotal = nq.isNotEmpty && rs.txns.isNotEmpty;
    return ListView(padding: const EdgeInsets.fromLTRB(16, 6, 16, 100), children: [
      if (!allMonths) MonthSwitcher(month: sh.month, onChanged: (m) => sh.setMonth(m)),
      const SizedBox(height: 6),
      TextField(
        key: const ValueKey('records-search'),
        controller: qCtl,
        decoration: const InputDecoration(
            prefixIcon: Icon(Icons.search_rounded), hintText: 'دوّر: صنف (عيش…)، بند، شخص، ملاحظة، مبلغ…'),
        onChanged: (v) => setState(() => q = v),
      ),
      const SizedBox(height: 8),
      Row(children: [
        for (final all in [false, true])
          Padding(
            padding: const EdgeInsetsDirectional.only(end: 6),
            child: ChoiceChip(
              avatar: Icon(all ? Icons.all_inclusive_rounded : Icons.calendar_month_rounded, size: 16, color: C.gold),
              label: Text(all ? 'كل الشهور' : 'الشهر ده'),
              selected: allMonths == all,
              showCheckmark: false,
              selectedColor: C.gold.withValues(alpha: 0.28),
              onSelected: (_) => setState(() => allMonths = all),
            ),
          ),
      ]),
      if (showTotal)
        Container(
          margin: const EdgeInsets.only(top: 8),
          padding: const EdgeInsets.all(14),
          decoration: BoxDecoration(
            borderRadius: BorderRadius.circular(18),
            gradient: LinearGradient(colors: [C.gold.withValues(alpha: 0.22), C.card]),
            border: Border.all(color: C.gold.withValues(alpha: 0.55)),
          ),
          child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
            Text('إجمالي «${cleanLabel(q)}» ${allMonths ? '(كل الشهور)' : '(${monthLabel(sh.month)})'}',
                style: const TextStyle(color: C.gold, fontWeight: FontWeight.w800)),
            const SizedBox(height: 4),
            Text(egp(rs.total), style: const TextStyle(fontSize: 26, fontWeight: FontWeight.w900)),
            Text(
              [
                'في ${rs.txns.length} عملية',
                if (rs.withAmount > 0) '${rs.withAmount} مرة بمبلغ',
                if (rs.noAmount > 0) '+ ${rs.noAmount} مرة من غير مبلغ',
              ].join(' • '),
              style: const TextStyle(color: C.muted, fontSize: 12.5),
            ),
          ]),
        ),
      const SizedBox(height: 10),
      SingleChildScrollView(
        scrollDirection: Axis.horizontal,
        child: Row(children: [
          for (final f in ['', tExpense, tBill, tWithdraw, tAdd, tTransfer, tAdvance, tRepay, tToPhone, tFromPhone, tTrustIn, tTrustPay, tSave, tJamPay])
            Padding(
              padding: const EdgeInsetsDirectional.only(end: 6),
              child: ChoiceChip(
                label: Text(f.isEmpty ? 'الكل' : kTypeLabels[f]!),
                selected: filter == f,
                showCheckmark: false,
                selectedColor: C.gold.withValues(alpha: 0.28),
                onSelected: (_) => setState(() => filter = f),
              ),
            ),
        ]),
      ),
      const SizedBox(height: 6),
      SingleChildScrollView(
        scrollDirection: Axis.horizontal,
        child: Row(children: [
          for (final p in [null, ...d.places])
            Padding(
              padding: const EdgeInsetsDirectional.only(end: 6),
              child: ChoiceChip(
                avatar: p == null ? null : Icon(placeIcon(p.kind), size: 16, color: placeColor(p.kind)),
                label: Text(p == null ? 'كل الأماكن' : p.name),
                selected: placeFilter == (p?.id ?? ''),
                showCheckmark: false,
                selectedColor: C.emerald.withValues(alpha: 0.25),
                onSelected: (_) => setState(() => placeFilter = p?.id ?? ''),
              ),
            ),
        ]),
      ),
      Padding(
        padding: const EdgeInsets.symmetric(vertical: 8, horizontal: 4),
        child: Text('${list.length} عملية • صرف ${egp(total)}', style: const TextStyle(color: C.muted)),
      ),
      if (list.isEmpty)
        const Padding(
            padding: EdgeInsets.all(24),
            child: Text('مفيش عمليات', textAlign: TextAlign.center, style: TextStyle(color: C.muted))),
      ...children,
      const Padding(
        padding: EdgeInsets.only(top: 8),
        child: Text('دوس على أي عملية تعدّلها، أو دوسة طويلة تمسحها', textAlign: TextAlign.center, style: TextStyle(color: C.muted, fontSize: 12)),
      ),
    ]);
  }
}

// ---------- السلف ----------

class AdvancesTab extends StatelessWidget {
  final _HomeShellState shell;
  const AdvancesTab({super.key, required this.shell});
  @override
  Widget build(BuildContext context) {
    final d = shell.d;
    final people = d.advancePeople
      ..sort((a, b) => d.advanceRemaining(b.id).compareTo(d.advanceRemaining(a.id)));
    return ListView(padding: const EdgeInsets.fromLTRB(16, 6, 16, 100), children: [
      Container(
        padding: const EdgeInsets.all(18),
        decoration: BoxDecoration(
          borderRadius: BorderRadius.circular(22),
          gradient: LinearGradient(colors: [C.violet.withValues(alpha: 0.25), C.card]),
          border: Border.all(color: C.violet.withValues(alpha: 0.5)),
        ),
        child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
          const Text('فلوس عند الناس (الباقي من السلف)', style: TextStyle(color: C.muted)),
          Text(egp(d.totalAdvancesOut), style: const TextStyle(fontSize: 28, fontWeight: FontWeight.w900, color: C.violet)),
        ]),
      ),
      const SectionTitle('الناس'),
      if (people.isEmpty)
        const Padding(
            padding: EdgeInsets.all(20),
            child: Text('مفيش سلف — دوس «سلفة» تحت', textAlign: TextAlign.center, style: TextStyle(color: C.muted))),
      for (final p in people)
        Padding(
          padding: const EdgeInsets.only(bottom: 8),
          child: ListTile(
            tileColor: C.card,
            shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(18), side: const BorderSide(color: C.line)),
            leading: CircleAvatar(
                backgroundColor: C.violet.withValues(alpha: 0.2),
                child: Text(p.name.isEmpty ? '?' : p.name.characters.first, style: const TextStyle(color: C.violet))),
            title: Text(p.name, style: const TextStyle(fontWeight: FontWeight.w800)),
            subtitle: Text(d.advanceRemaining(p.id) <= 0 ? 'خلّص' : 'الباقي عليه', style: const TextStyle(color: C.muted)),
            trailing: Text(egp(d.advanceRemaining(p.id)),
                style: TextStyle(
                    fontWeight: FontWeight.w900, color: d.advanceRemaining(p.id) <= 0 ? C.emerald : C.violet)),
            onTap: () => Navigator.push(context, MaterialPageRoute(builder: (_) => PersonAdvancesScreen(shell: shell, person: p))),
          ),
        ),
    ]);
  }
}

class PersonAdvancesScreen extends StatefulWidget {
  final _HomeShellState shell;
  final Person person;
  const PersonAdvancesScreen({super.key, required this.shell, required this.person});
  @override
  State<PersonAdvancesScreen> createState() => _PersonAdvancesScreenState();
}

class _PersonAdvancesScreenState extends State<PersonAdvancesScreen> {
  @override
  Widget build(BuildContext context) {
    final d = widget.shell.d;
    final p = widget.person;
    final ts = d.txns.where((t) => t.personId == p.id && (t.type == tAdvance || t.type == tRepay)).toList()
      ..sort((a, b) => b.date.compareTo(a.date));
    final given = ts.where((t) => t.type == tAdvance).fold<int>(0, (s, t) => s + t.amount);
    final back = ts.where((t) => t.type == tRepay).fold<int>(0, (s, t) => s + t.amount);
    final rem = d.advanceRemaining(p.id);
    return Scaffold(
      appBar: AppBar(title: Text('سلف ${p.name}')),
      body: ListView(padding: const EdgeInsets.fromLTRB(16, 6, 16, 40), children: [
        Row(children: [
          Expanded(child: _box('اتسلّف', egp(given), C.violet)),
          const SizedBox(width: 8),
          Expanded(child: _box('رجّع', egp(back), C.emerald)),
          const SizedBox(width: 8),
          Expanded(child: _box('الباقي', egp(rem), rem > 0 ? C.gold : C.emerald)),
        ]),
        const SizedBox(height: 12),
        if (!widget.shell.viewOnly)
        Row(children: [
          Expanded(
            child: FilledButton.icon(
              onPressed: () async {
                await widget.shell.openForm(tRepay, personId: p.id);
                setState(() {});
              },
              icon: const Icon(Icons.keyboard_return_rounded),
              label: const Text('رد سلفة'),
            ),
          ),
          const SizedBox(width: 10),
          Expanded(
            child: FilledButton.tonalIcon(
              onPressed: () async {
                await widget.shell.openForm(tAdvance, personId: p.id);
                setState(() {});
              },
              icon: const Icon(Icons.handshake_rounded),
              label: const Text('سلفة تانية'),
            ),
          ),
        ]),
        const SectionTitle('السجل'),
        for (final t in ts)
          TxnTile(
              data: d,
              t: t,
              onTap: () async {
                await widget.shell.openTxn(t);
                setState(() {});
              }),
      ]),
    );
  }

  Widget _box(String l, String v, Color c) => Container(
        padding: const EdgeInsets.all(10),
        decoration: BoxDecoration(color: C.card, borderRadius: BorderRadius.circular(16), border: Border.all(color: C.line)),
        child: Column(children: [
          Text(l, style: const TextStyle(color: C.muted, fontSize: 12)),
          FittedBox(fit: BoxFit.scaleDown, child: Text(v, style: TextStyle(fontWeight: FontWeight.w900, color: c))),
        ]),
      );
}

// ---------- الفواتير ----------

class BillsTab extends StatelessWidget {
  final _HomeShellState shell;
  const BillsTab({super.key, required this.shell});

  Future<void> editBill(BuildContext context, {Bill? b}) async {
    if (shell.blockedInView()) return;
    final d = shell.d;
    final r = await showDialog<Bill>(context: context, builder: (_) => BillDialog(bill: b, names: List.of(d.billNames), data: d));
    if (r == null) return;
    r.name = d.addBillName(r.name);
    final i = d.bills.indexWhere((x) => x.id == r.id);
    if (i >= 0) {
      d.bills[i] = r;
    } else {
      d.bills.add(r);
    }
    await shell.persist();
  }

  @override
  Widget build(BuildContext context) {
    final d = shell.d;
    final mk = shell.month;
    final allActive = d.bills.where((b) => b.active).toList()..sort((a, b) => a.dueDay.compareTo(b.dueDay));
    final active = allActive.where((b) => b.ownerId.isEmpty).toList();
    final others = allActive.where((b) => b.ownerId.isNotEmpty).toList();
    final owners = <String>[for (final b in others) b.ownerId].toSet().toList();
    final paid = active.where((b) => d.billPayment(b.id, mk) != null).length;
    final paidSum = active.fold<int>(0, (s, b) => s + (d.billPayment(b.id, mk)?.amount ?? 0));
    Widget group(String kind) {
      final l = active.where((b) => b.kind == kind).toList();
      if (l.isEmpty) return const SizedBox.shrink();
      return Column(crossAxisAlignment: CrossAxisAlignment.stretch, children: [
        SectionTitle(kind == 'نت' ? 'فواتير النت' : 'فواتير البيت'),
        for (final b in l) _billTile(context, d, b, mk),
      ]);
    }

    return ListView(padding: const EdgeInsets.fromLTRB(16, 6, 16, 100), children: [
      MonthSwitcher(month: mk, onChanged: shell.setMonth),
      PlanHub(shell: shell),
      const SizedBox(height: 10),
      Container(
        padding: const EdgeInsets.all(16),
        decoration: BoxDecoration(color: C.card, borderRadius: BorderRadius.circular(20), border: Border.all(color: C.line)),
        child: Row(children: [
          const Icon(Icons.receipt_long_rounded, color: C.gold, size: 34),
          const SizedBox(width: 12),
          Expanded(
              child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
            Text('اتدفع $paid من ${active.length}', style: const TextStyle(fontWeight: FontWeight.w800, fontSize: 16)),
            Text('مدفوع الشهر ده: ${egp(paidSum)}', style: const TextStyle(color: C.muted)),
          ])),
        ]),
      ),
      group('بيت'),
      group('نت'),
      for (final o in owners) ...[
        SectionTitle('فواتير ${d.personName(o)} (من أمانته)'),
        for (final b in others.where((b) => b.ownerId == o)) _billTile(context, d, b, mk),
      ],
      if (allActive.isEmpty)
        const Padding(
            padding: EdgeInsets.all(20),
            child: Text('ضيف فواتيرك الشهرية (كهربا، ميه، غاز، نت…) — بتتكرر كل شهر لوحدها',
                textAlign: TextAlign.center, style: TextStyle(color: C.muted))),
      const SizedBox(height: 12),
      OutlinedButton.icon(
          onPressed: () => editBill(context),
          icon: const Icon(Icons.add_rounded),
          label: const Text('فاتورة جديدة')),
      if (d.bills.any((b) => !b.active)) ...[
        const SectionTitle('فواتير موقوفة'),
        for (final b in d.bills.where((b) => !b.active))
          ListTile(
            title: Text(b.name, style: const TextStyle(color: C.muted)),
            trailing: TextButton(onPressed: () => editBill(context, b: b), child: const Text('تعديل')),
          ),
      ],
    ]);
  }

  Widget _billTile(BuildContext context, MoneyData d, Bill b, String mk) {
    final pay = d.billPayment(b.id, mk);
    final now = DateTime.now();
    final late = pay == null && b.dueIn(mk).isBefore(DateTime(now.year, now.month, now.day));
    final c = pay != null ? C.emerald : (late ? C.red : C.gold);
    return Padding(
      padding: const EdgeInsets.only(bottom: 8),
      child: Container(
        padding: const EdgeInsets.all(12),
        decoration: BoxDecoration(color: C.card, borderRadius: BorderRadius.circular(18), border: Border.all(color: c.withValues(alpha: 0.6))),
        child: Row(children: [
          Icon(b.kind == 'نت' ? Icons.wifi_rounded : Icons.home_work_rounded, color: c),
          const SizedBox(width: 10),
          Expanded(
            child: InkWell(
              onTap: () => editBill(context, b: b),
              child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
                Text(b.name, style: const TextStyle(fontWeight: FontWeight.w800, fontSize: 15)),
                Text(
                    pay != null
                        ? 'اتدفعت ${egp(pay.amount)} من ${d.placeName(pay.placeId)} • ${arDateShort(pay.date)}'
                        : billDueText(b, mk),
                    style: TextStyle(color: pay != null ? C.muted : c, fontSize: 12)),
              ]),
            ),
          ),
          if (pay == null)
            FilledButton(onPressed: () => shell.openForm(tBill, bill: b, billMonth: mk), child: const Text('ادفع'))
          else
            IconButton(
                tooltip: 'تعديل الدفع',
                onPressed: () => shell.openForm(tBill, existing: pay, bill: b, billMonth: mk),
                icon: const Icon(Icons.check_circle_rounded, color: C.emerald)),
        ]),
      ),
    );
  }
}

// ==================== v9: الخطط (أمانات • أقساط • جمعيات • تحويش • متكرر • ميزانية • رسوم) ====================

/// خانة في شاشة إدخال صغيرة
class FSpec {
  final String key, label;
  final String kind; // text | money | int | month
  final String init;
  final int minV, maxV;
  final String hint;
  const FSpec(this.key, this.label, {this.kind = 'text', this.init = '', this.minV = 1, this.maxV = 31, this.hint = ''});
}

/// شاشة إدخال بسيطة (اسم + مبالغ + أيام + شهور). بترجع النصوص (الشهر yyyy-mm).
Future<Map<String, String>?> fieldsDialog(BuildContext context, String title, List<FSpec> fields, {String? note}) =>
    showDialog<Map<String, String>>(context: context, builder: (_) => _FieldsDialog(title: title, fields: fields, note: note));

class _FieldsDialog extends StatefulWidget {
  final String title;
  final List<FSpec> fields;
  final String? note;
  const _FieldsDialog({required this.title, required this.fields, this.note});
  @override
  State<_FieldsDialog> createState() => _FieldsDialogState();
}

class _FieldsDialogState extends State<_FieldsDialog> {
  final ctl = <String, TextEditingController>{};
  final vals = <String, String>{};
  String? err;

  @override
  void initState() {
    super.initState();
    for (final f in widget.fields) {
      if (f.kind == 'text' || f.kind == 'money') {
        ctl[f.key] = TextEditingController(text: f.init);
      } else {
        vals[f.key] = f.init.isNotEmpty ? f.init : (f.kind == 'month' ? monthKeyOf(DateTime.now()) : '${f.minV}');
      }
    }
  }

  Widget stepper(FSpec f) {
    final v = vals[f.key]!;
    final isMonth = f.kind == 'month';
    void step(int dlt) => setState(() {
          if (isMonth) {
            vals[f.key] = addMonths(v, dlt);
          } else {
            var n = (int.tryParse(v) ?? f.minV) + dlt;
            if (n < f.minV) n = f.maxV;
            if (n > f.maxV) n = f.minV;
            vals[f.key] = '$n';
          }
        });
    return Padding(
      padding: const EdgeInsets.only(top: 6),
      child: Row(children: [
        Expanded(child: Text(f.label)),
        IconButton(onPressed: () => step(-1), icon: const Icon(Icons.remove_rounded)),
        Text(isMonth ? monthLabel(v) : v, style: const TextStyle(fontSize: 16, fontWeight: FontWeight.w800)),
        IconButton(onPressed: () => step(1), icon: const Icon(Icons.add_rounded)),
      ]),
    );
  }

  @override
  Widget build(BuildContext context) => AlertDialog(
        title: Text(widget.title, style: const TextStyle(fontWeight: FontWeight.w800)),
        content: SingleChildScrollView(
          child: Column(mainAxisSize: MainAxisSize.min, crossAxisAlignment: CrossAxisAlignment.stretch, children: [
            if (widget.note != null) Text(widget.note!, style: const TextStyle(color: C.muted, fontSize: 12)),
            for (final f in widget.fields)
              if (f.kind == 'text' || f.kind == 'money')
                Padding(
                  padding: const EdgeInsets.only(top: 8),
                  child: TextField(
                    controller: ctl[f.key],
                    keyboardType: f.kind == 'money' ? const TextInputType.numberWithOptions(decimal: true) : TextInputType.text,
                    decoration: InputDecoration(
                        labelText: f.label, suffixText: f.kind == 'money' ? 'جنيه' : null, helperText: f.hint.isEmpty ? null : f.hint),
                  ),
                )
              else
                stepper(f),
            if (err != null) Padding(padding: const EdgeInsets.only(top: 6), child: Text(err!, style: const TextStyle(color: C.red))),
          ]),
        ),
        actions: [
          TextButton(onPressed: () => Navigator.pop(context), child: const Text('إلغاء')),
          FilledButton(
            onPressed: () {
              final out = <String, String>{...vals};
              for (final f in widget.fields) {
                if (ctl[f.key] == null) continue;
                final t = ctl[f.key]!.text.trim();
                if (f.kind == 'money' && t.isNotEmpty && parseMoney(t) == null) {
                  setState(() => err = 'مبلغ «${f.label}» مكتوب غلط');
                  return;
                }
                out[f.key] = f.kind == 'money' ? '${parseMoney(t) ?? 0}' : cleanLabel(t);
              }
              if ((out['name'] ?? 'x').isEmpty) {
                setState(() => err = 'اكتب الاسم');
                return;
              }
              Navigator.pop(context, out);
            },
            child: const Text('حفظ'),
          ),
        ],
      );
}

String _m(int p) => p > 0 ? money(p).replaceAll(',', '') : '';

/// كارت صغير موحّد
Widget planCard({required Color color, required Widget child, VoidCallback? onTap}) => Padding(
      padding: const EdgeInsets.only(bottom: 10),
      child: Material(
        color: C.card,
        borderRadius: BorderRadius.circular(18),
        child: InkWell(
          borderRadius: BorderRadius.circular(18),
          onTap: onTap,
          child: Container(
            padding: const EdgeInsets.all(14),
            decoration: BoxDecoration(borderRadius: BorderRadius.circular(18), border: Border.all(color: color.withValues(alpha: 0.55))),
            child: child,
          ),
        ),
      ),
    );

Widget kv(String k, String v, {Color c = C.text, bool bold = false, String? maskKey, List<String> places = const []}) => Padding(
      padding: const EdgeInsets.symmetric(vertical: 2),
      child: Row(children: [
        Expanded(child: Text(k, style: const TextStyle(color: C.muted, fontSize: 13))),
        const SizedBox(width: 8),
        Flexible(
            child: maskKey == null
                ? Text(v, textAlign: TextAlign.end, style: TextStyle(color: c, fontWeight: bold ? FontWeight.w900 : FontWeight.w700))
                : Align(
                    alignment: AlignmentDirectional.centerEnd,
                    child: MaskedAmount(
                        keyId: maskKey,
                        places: places,
                        text: v,
                        showIcon: false,
                        style: TextStyle(color: c, fontWeight: bold ? FontWeight.w900 : FontWeight.w700)))),
      ]),
    );

Widget progressBar(double v, Color c) => ClipRRect(
      borderRadius: BorderRadius.circular(8),
      child: LinearProgressIndicator(value: v.clamp(0.0, 1.0), minHeight: 9, color: c, backgroundColor: C.bg2),
    );

/// المربعات اللي فوق في تبويب الفواتير
class PlanHub extends StatelessWidget {
  final _HomeShellState shell;
  const PlanHub({super.key, required this.shell});

  @override
  Widget build(BuildContext context) {
    final d = shell.d;
    Widget tile(IconData ic, String l, Color c, Widget Function() page, {String? badge}) => InkWell(
          borderRadius: BorderRadius.circular(16),
          onTap: () async {
            if (shell.viewOnly && l != 'رسوم') {
              shell.blockedInView();
              return;
            }
            await Navigator.push(context, MaterialPageRoute(builder: (_) => page()));
            await shell.persist();
          },
          child: Container(
            width: 96,
            padding: const EdgeInsets.symmetric(vertical: 10, horizontal: 4),
            decoration: BoxDecoration(
                color: c.withValues(alpha: 0.10), borderRadius: BorderRadius.circular(16), border: Border.all(color: c.withValues(alpha: 0.45))),
            child: Column(children: [
              Badge(isLabelVisible: badge != null, label: Text(badge ?? ''), child: Icon(ic, color: c)),
              const SizedBox(height: 4),
              Text(l, textAlign: TextAlign.center, style: const TextStyle(fontSize: 12, fontWeight: FontWeight.w800)),
            ]),
          ),
        );
    final rec = d.recurringDue(DateTime.now()).length;
    return Wrap(spacing: 8, runSpacing: 8, alignment: WrapAlignment.center, children: [
      tile(Icons.volunteer_activism_rounded, 'فلوس أمانة', C.mine, () => TrustScreen(shell: shell)),
      tile(Icons.credit_card_rounded, 'أقساط عليا', C.red, () => DebtsScreen(shell: shell)),
      tile(Icons.groups_rounded, 'جمعيات', C.blue, () => JamiyasScreen(shell: shell)),
      tile(Icons.savings_rounded, 'تحويش', C.emerald, () => GoalsScreen(shell: shell)),
      tile(Icons.event_repeat_rounded, 'متكرر', C.gold, () => RecurringScreen(shell: shell), badge: rec > 0 ? '$rec' : null),
      tile(Icons.pie_chart_rounded, 'ميزانية', C.violet, () => BudgetsScreen(shell: shell)),
      tile(Icons.bar_chart_rounded, 'رسوم', C.gold, () => ChartsScreen(shell: shell)),
    ]);
  }
}

/// كروت الرئيسية: مستني موافقتك • الميزانية • أقساط وجمعيات قربت • الأمانات
class HomePlanCards extends StatelessWidget {
  final _HomeShellState shell;
  const HomePlanCards({super.key, required this.shell});

  @override
  Widget build(BuildContext context) {
    final d = shell.own;
    final now = DateTime.now();
    final mk = monthKeyOf(now);
    final t0 = DateTime(now.year, now.month, now.day);
    final rec = d.recurringDue(now);
    final bud = d.budgetStates(mk).where((b) => b.level > 0).toList();
    final debts = d.debts.where((x) => d.debtDueIn(x, mk) && dayIn(mk, x.dueDay).difference(t0).inDays <= 3).toList();
    final jams = d.jamiyas
        .where((x) => x.active && x.covers(mk) && d.jamPayment(x.id, mk) == null && dayIn(mk, x.payDay).difference(t0).inDays <= 3)
        .toList();
    final prev = addMonths(mk, -1);
    final trustEnd = d.trustPersons.where((p) => d.trustNeedsEndChoice(p.id, prev, now)).toList();
    final trust = d.trustPersons;
    String dueTxt(DateTime due) {
      final diff = due.difference(t0).inDays;
      return diff < 0 ? 'متأخر ${-diff} يوم' : diff == 0 ? 'النهارده' : 'فاضل $diff يوم (${due.day}/${due.month})';
    }

    return Column(crossAxisAlignment: CrossAxisAlignment.stretch, children: [
      if (rec.isNotEmpty) ...[
        const SectionTitle('مستني موافقتك'),
        for (final r in rec)
          planCard(
            color: C.gold,
            child: Column(crossAxisAlignment: CrossAxisAlignment.stretch, children: [
              Row(children: [
                const Icon(Icons.event_repeat_rounded, color: C.gold),
                const SizedBox(width: 8),
                Expanded(child: Text(r.name, style: const TextStyle(fontWeight: FontWeight.w800))),
                Text(r.amount > 0 ? egp(r.amount) : '', style: const TextStyle(fontWeight: FontWeight.w900)),
              ]),
              Text('كل شهر يوم ${r.day} • من ${d.placeName(r.placeId)} — مش هيتسجل غير لما توافق',
                  style: const TextStyle(color: C.muted, fontSize: 12)),
              const SizedBox(height: 6),
              Row(children: [
                Expanded(
                  child: FilledButton(
                    onPressed: () => shell.openForm(r.type,
                        prefill: d.recurringDraft(r, now), contextLine: 'متكرر: ${r.name} — راجع ودوس «سجّل»'),
                    child: const Text('راجع وسجّل'),
                  ),
                ),
                const SizedBox(width: 8),
                TextButton(
                  onPressed: () async {
                    d.recurDone['${r.id}|$mk'] = 'skip';
                    await shell.persist();
                  },
                  child: const Text('مش الشهر ده'),
                ),
              ]),
            ]),
          ),
      ],
      if (bud.isNotEmpty) ...[
        const SectionTitle('الميزانية'),
        for (final b in bud)
          planCard(
            color: b.level >= 100 ? C.red : C.gold,
            onTap: () => Navigator.push(context, MaterialPageRoute(builder: (_) => BudgetsScreen(shell: shell))),
            child: Column(crossAxisAlignment: CrossAxisAlignment.stretch, children: [
              Text(b.level >= 100 ? '«${b.key}» خلصت ميزانيته' : '«${b.key}» قرّب يخلص (${b.pct}%)',
                  style: TextStyle(fontWeight: FontWeight.w800, color: b.level >= 100 ? C.red : C.gold)),
              const SizedBox(height: 4),
              progressBar(b.spent / b.limit, b.level >= 100 ? C.red : C.gold),
              const SizedBox(height: 2),
              Text('اتصرف ${egp(b.spent)} من ${egp(b.limit)}', style: const TextStyle(color: C.muted, fontSize: 12)),
            ]),
          ),
      ],
      if (debts.isNotEmpty || jams.isNotEmpty) ...[
        const SectionTitle('أقساط وجمعيات لازم تتدفع'),
        for (final x in debts)
          planCard(
            color: C.red,
            child: Row(children: [
              const Icon(Icons.credit_card_rounded, color: C.red),
              const SizedBox(width: 8),
              Expanded(
                  child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
                Text('قسط ${x.name}', style: const TextStyle(fontWeight: FontWeight.w800)),
                Text('${egp(x.installment)} • ${dueTxt(dayIn(mk, x.dueDay))}', style: const TextStyle(color: C.muted, fontSize: 12)),
              ])),
              FilledButton(
                  onPressed: () => shell.openForm(tExpense, prefill: d.debtDraft(x, mk), contextLine: 'قسط ${x.name} • ${monthLabel(mk)}'),
                  child: const Text('ادفع')),
            ]),
          ),
        for (final x in jams)
          planCard(
            color: C.blue,
            child: Row(children: [
              const Icon(Icons.groups_rounded, color: C.blue),
              const SizedBox(width: 8),
              Expanded(
                  child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
                Text('قسط جمعية ${x.name}', style: const TextStyle(fontWeight: FontWeight.w800)),
                Text('${egp(x.installment)} • ${dueTxt(dayIn(mk, x.payDay))}', style: const TextStyle(color: C.muted, fontSize: 12)),
              ])),
              FilledButton(onPressed: () => payJamiya(shell, x, mk), child: const Text('ادفع')),
            ]),
          ),
      ],
      if (trust.isNotEmpty) ...[
        SectionTitle('فلوس أمانة',
            trailing: TextButton(
                onPressed: () async {
                  await Navigator.push(context, MaterialPageRoute(builder: (_) => TrustScreen(shell: shell)));
                  await shell.persist();
                },
                child: const Text('افتح'))),
        for (final p in trustEnd)
          planCard(
            color: C.gold,
            child: trustEndBox(context, shell, p, prev),
          ),
        planCard(
          color: C.mine,
          onTap: () async {
            await Navigator.push(context, MaterialPageRoute(builder: (_) => TrustScreen(shell: shell)));
            await shell.persist();
          },
          child: Column(children: [
            for (final p in trust)
              Builder(builder: (_) {
                final tm = d.trustMonth(p.id, mk);
                final left = d.trustBillsLeft(p.id, mk).length;
                return kv('${p.name}${left > 0 ? ' • فاضل $left فاتورة' : ''}',
                    tm.owesMe > 0 ? 'ليا عنده ${egp(tm.owesMe)}' : 'الباقي ${egp(tm.remaining)}',
                    c: tm.owesMe > 0 ? C.red : C.emerald, bold: true, maskKey: 'trust:${p.id}');
              }),
          ]),
        ),
      ],
    ]);
  }
}

Future<void> payJamiya(_HomeShellState shell, Jamiya x, String mk) => shell.openForm(tJamPay,
    prefill: Txn(id: newId('tx'), type: tJamPay, amount: x.installment, date: isoDate(DateTime.now()), placeId: '', refId: x.id, billMonth: mk),
    contextLine: 'قسط جمعية ${x.name} • ${monthLabel(mk)} (مش صرف — فلوسك راجعالك في دورك)');

/// آخر الشهر: باقي أمانة ← ترحّله ولا ترجّعه
Widget trustEndBox(BuildContext context, _HomeShellState shell, Person p, String mk) {
  final d = shell.own;
  final tm = d.trustMonth(p.id, mk);
  return Column(crossAxisAlignment: CrossAxisAlignment.stretch, children: [
    Text('فاضل ${balanceGuard.text(tm.remaining)} من فلوس ${p.name} (${monthLabel(mk)})', style: const TextStyle(fontWeight: FontWeight.w800)),
    const Text('ترحّله للشهر الجاي ولا رجّعته له؟', style: TextStyle(color: C.muted, fontSize: 12)),
    const SizedBox(height: 6),
    Row(children: [
      Expanded(
        child: OutlinedButton(
          onPressed: () async {
            d.trustEnd['${p.id}|$mk'] = 'carry';
            await shell.persist();
          },
          child: const Text('يترحّل'),
        ),
      ),
      const SizedBox(width: 8),
      Expanded(
        child: FilledButton(
          onPressed: () async {
            final t = await shell.openForm(tTrustBack,
                prefill: Txn(id: newId('tx'), type: tTrustBack, amount: tm.remaining, date: isoDate(DateTime.now()), placeId: '', personId: p.id),
                contextLine: 'رجّعت الباقي لـ ${p.name}');
            if (t != null) {
              d.trustEnd['${p.id}|$mk'] = 'back';
              await shell.persist();
            }
          },
          child: const Text('رجّعته'),
        ),
      ),
    ]),
  ]);
}

// ---------- (J) فلوس أمانة ----------
class TrustScreen extends StatefulWidget {
  final _HomeShellState shell;
  const TrustScreen({super.key, required this.shell});
  @override
  State<TrustScreen> createState() => _TrustScreenState();
}

class _TrustScreenState extends State<TrustScreen> {
  _HomeShellState get sh => widget.shell;
  MoneyData get d => sh.own;
  String mk = monthKeyOf(DateTime.now());

  Future<void> addPerson() async {
    final r = await showModalBottomSheet<String>(
      context: context,
      isScrollControlled: true,
      builder: (c) => SafeArea(
        child: Padding(
          padding: const EdgeInsets.fromLTRB(16, 18, 16, 12),
          child: Column(mainAxisSize: MainAxisSize.min, crossAxisAlignment: CrossAxisAlignment.stretch, children: [
            const Text('مين اللي بيدّيك فلوس تدفعله بيها؟', style: TextStyle(fontSize: 17, fontWeight: FontWeight.w800)),
            const SizedBox(height: 8),
            Flexible(
              child: ListView(shrinkWrap: true, children: [
                for (final p in d.people.where((p) => !d.isTrustPerson(p.id)))
                  ListTile(leading: const Icon(Icons.person_rounded, color: C.emerald), title: Text(p.name), onTap: () => Navigator.pop(c, p.id)),
                ListTile(
                  leading: const Icon(Icons.person_add_alt_1_rounded, color: C.gold),
                  title: const Text('اكتب اسم جديد', style: TextStyle(color: C.gold, fontWeight: FontWeight.w700)),
                  onTap: () => Navigator.pop(c, '__new__'),
                ),
              ]),
            ),
          ]),
        ),
      ),
    );
    if (r == null || !mounted) return;
    if (r == '__new__') {
      final n = await askText(context, 'الاسم', hint: 'بيتحفظ ويطلعلك في الاختيارات');
      if (n == null) return;
      d.addTrustPerson(n);
    } else if (!d.trustPeople.contains(r)) {
      d.trustPeople.add(r);
    }
    await sh.persist();
    setState(() {});
  }

  Future<void> newBillFor(Person p) async {
    final r = await showDialog<Bill>(
        context: context,
        builder: (_) => BillDialog(names: List.of(d.billNames), data: d, presetOwner: p.id));
    if (r == null) return;
    r.name = d.addBillName(r.name);
    d.bills.add(r);
    await sh.persist();
    setState(() {});
  }

  Future<void> payFor(Person p) async {
    final left = d.trustBillsLeft(p.id, mk);
    final pick = await showModalBottomSheet<String>(
      context: context,
      builder: (c) => SafeArea(
        child: Padding(
          padding: const EdgeInsets.fromLTRB(16, 18, 16, 12),
          child: Column(mainAxisSize: MainAxisSize.min, crossAxisAlignment: CrossAxisAlignment.stretch, children: [
            Text('تدفع إيه لـ ${p.name}؟', style: const TextStyle(fontSize: 17, fontWeight: FontWeight.w800)),
            for (final b in left)
              ListTile(
                  leading: const Icon(Icons.receipt_long_rounded, color: C.gold),
                  title: Text(b.name),
                  subtitle: Text(billDueText(b, mk), style: const TextStyle(color: C.muted, fontSize: 12)),
                  onTap: () => Navigator.pop(c, b.id)),
            ListTile(
                leading: const Icon(Icons.edit_note_rounded, color: C.mine),
                title: const Text('حاجة تانية (اكتب اسمها)'),
                onTap: () => Navigator.pop(c, '')),
          ]),
        ),
      ),
    );
    if (pick == null) return;
    final b = d.billById(pick);
    if (b != null) {
      await sh.openForm(tBill, bill: b, billMonth: mk);
    } else {
      await sh.openForm(tTrustPay,
          prefill: Txn(id: newId('tx'), type: tTrustPay, amount: 0, date: isoDate(DateTime.now()), placeId: '', personId: p.id));
    }
    if (mounted) setState(() {});
  }

  @override
  Widget build(BuildContext context) {
    final ps = d.trustPersons;
    return Scaffold(
      appBar: AppBar(title: const Text('فلوس أمانة / فواتير لغيري')),
      floatingActionButton: FloatingActionButton.extended(
          onPressed: addPerson, icon: const Icon(Icons.person_add_alt_1_rounded), label: const Text('ضيف شخص')),
      body: ListView(padding: const EdgeInsets.fromLTRB(16, 6, 16, 100), children: [
        MonthSwitcher(month: mk, onChanged: (m) => setState(() => mk = m)),
        const Text(
            'الفلوس اللي حد بيدّيهالك تدفعله بيها فواتيره. مش دخل ليك ومش صرف منك — بس الأماكن (كاش/بنك…) بتبيّن الفلوس اللي معاك فعلاً. '
            'لو الفواتير زادت عن اللي اداهولك بتتسجل عادي، والفرق بيبان «ليا عنده»، وأول فلوس يدّيهالك بتغطيه الأول.',
            style: TextStyle(color: C.muted, fontSize: 12)),
        const SizedBox(height: 10),
        if (ps.isEmpty)
          const Padding(
              padding: EdgeInsets.all(24),
              child: Text('لسه مفيش حد — دوس «ضيف شخص» (من قايمة الناس أو اسم جديد)', textAlign: TextAlign.center, style: TextStyle(color: C.muted))),
        for (final p in ps) personCard(p),
      ]),
    );
  }

  Widget personCard(Person p) {
    final tm = d.trustMonth(p.id, mk);
    final left = d.trustBillsLeft(p.id, mk);
    final ts = d.trustTxns(p.id, mk);
    final now = DateTime.now();
    final prevNeeds = d.trustNeedsEndChoice(p.id, mk, now);
    return planCard(
      color: tm.owesMe > 0 ? C.red : C.mine,
      child: Column(crossAxisAlignment: CrossAxisAlignment.stretch, children: [
        Row(children: [
          const Icon(Icons.volunteer_activism_rounded, color: C.mine),
          const SizedBox(width: 8),
          Expanded(child: Text(p.name, style: const TextStyle(fontSize: 17, fontWeight: FontWeight.w900))),
          PopupMenuButton<String>(
            onSelected: (v) async {
              if (v == 'bill') await newBillFor(p);
              if (v == 'remove') {
                if (d.trustBalance(p.id) != 0 || d.trustBills(p.id).isNotEmpty) {
                  toast(context, 'لسه ليه رصيد أو فواتير — صفّيهم الأول', bad: true);
                  return;
                }
                d.trustPeople.remove(p.id);
                await sh.persist();
                setState(() {});
              }
            },
            itemBuilder: (_) => const [
              PopupMenuItem(value: 'bill', child: Text('فاتورة جديدة له')),
              PopupMenuItem(value: 'remove', child: Text('شيله من الأمانات')),
            ],
          ),
        ]),
        if (tm.opening != 0)
          kv(tm.opening > 0 ? 'مترحّل من اللي فات' : 'ليا عنده من اللي فات', egp(tm.opening.abs()), c: tm.opening > 0 ? C.text : C.red, maskKey: 'trust:${p.id}'),
        kv('استلمت منه', egp(tm.received), c: C.emerald, maskKey: 'trust:${p.id}'),
        kv('دفعتله', egp(tm.paid), maskKey: 'trust:${p.id}'),
        if (tm.returned > 0) kv('رجّعتله', egp(tm.returned), maskKey: 'trust:${p.id}'),
        const Divider(height: 12),
        if (tm.owesMe > 0)
          kv('ليا عنده', egp(tm.owesMe), c: C.red, bold: true, maskKey: 'trust:${p.id}')
        else
          kv('الباقي معايا من فلوسه', egp(tm.remaining), c: C.emerald, bold: true, maskKey: 'trust:${p.id}'),
        if (left.isNotEmpty) ...[
          const SizedBox(height: 6),
          const Text('فواتير فاضلة الشهر ده', style: TextStyle(color: C.gold, fontWeight: FontWeight.w800)),
          for (final b in left)
            kv('• ${b.name}${b.usual > 0 ? ' ${egp(b.usual)}' : ''}', billDueText(b, mk), c: C.muted),
          Builder(builder: (_) {
            final need = left.fold<int>(0, (s, b) => s + b.usual);
            if (need <= 0) return const SizedBox.shrink();
            final after = tm.closing - need;
            return Text(after < 0 ? 'لو اتدفعوا كلهم: ليا عنده ${balanceGuard.text(-after)}' : 'لو اتدفعوا كلهم: يفضل ${balanceGuard.text(after)}',
                style: TextStyle(color: after < 0 ? C.red : C.muted, fontSize: 12));
          }),
        ],
        if (prevNeeds) ...[const SizedBox(height: 8), trustEndBox(context, sh, p, mk)],
        const SizedBox(height: 8),
        Row(children: [
          Expanded(
            child: FilledButton.icon(
              onPressed: () async {
                await sh.openForm(tTrustIn,
                    prefill: Txn(id: newId('tx'), type: tTrustIn, amount: 0, date: isoDate(DateTime.now()), placeId: '', personId: p.id));
                if (mounted) setState(() {});
              },
              icon: const Icon(Icons.add_rounded),
              label: const Text('استلمت منه'),
            ),
          ),
          const SizedBox(width: 8),
          Expanded(
            child: OutlinedButton.icon(onPressed: () => payFor(p), icon: const Icon(Icons.receipt_long_rounded), label: const Text('دفعتله')),
          ),
        ]),
        if (ts.isNotEmpty) ...[
          const SizedBox(height: 8),
          for (final t in ts)
            TxnTile(data: d, t: t, onTap: () async {
              await sh.openTxn(t);
              if (mounted) setState(() {});
            }),
        ],
      ]),
    );
  }
}

// ---------- (G) أقساط وديون عليا ----------
class DebtsScreen extends StatefulWidget {
  final _HomeShellState shell;
  const DebtsScreen({super.key, required this.shell});
  @override
  State<DebtsScreen> createState() => _DebtsScreenState();
}

class _DebtsScreenState extends State<DebtsScreen> {
  MoneyData get d => widget.shell.own;
  final mk = monthKeyOf(DateTime.now());

  Future<void> edit([Debt? x]) async {
    final r = await fieldsDialog(context, x == null ? 'قسط / دين جديد' : 'تعديل', [
      FSpec('name', 'اسمه (تلاجة، قرض، فلان…)', init: x?.name ?? ''),
      FSpec('total', 'المبلغ اللي عليا كله', kind: 'money', init: _m(x?.total ?? 0), hint: 'لو دفعت منه قبل كده اكتب الفاضل بس'),
      FSpec('inst', 'القسط الشهري', kind: 'money', init: _m(x?.installment ?? 0)),
      FSpec('day', 'يوم الدفع في الشهر', kind: 'int', init: '${x?.dueDay ?? 1}'),
      FSpec('start', 'أول شهر', kind: 'month', init: x?.startMonth ?? mk, minV: 0),
    ]);
    if (r == null) return;
    final y = x ?? Debt(id: newId('db'), name: '', startMonth: mk);
    y.name = r['name']!;
    y.total = int.parse(r['total']!);
    y.installment = int.parse(r['inst']!);
    y.dueDay = int.parse(r['day']!);
    y.startMonth = r['start']!;
    if (x == null) d.debts.add(y);
    await widget.shell.persist();
    setState(() {});
  }

  @override
  Widget build(BuildContext context) => Scaffold(
        appBar: AppBar(title: const Text('أقساط وديون عليا')),
        floatingActionButton: FloatingActionButton.extended(onPressed: () => edit(), icon: const Icon(Icons.add_rounded), label: const Text('قسط جديد')),
        body: ListView(padding: const EdgeInsets.fromLTRB(16, 6, 16, 100), children: [
          const Text('كل دفعة = مصروف عادي من مكان (بند «أقساط») — وبيجيلك تنبيه زي الفواتير.',
              style: TextStyle(color: C.muted, fontSize: 12)),
          const SizedBox(height: 8),
          if (d.debts.isEmpty)
            const Padding(padding: EdgeInsets.all(24), child: Text('مفيش أقساط', textAlign: TextAlign.center, style: TextStyle(color: C.muted))),
          for (final x in d.debts)
            Builder(builder: (_) {
              final rem = d.debtRemaining(x);
              final pay = d.debtPayment(x.id, mk);
              final done = rem <= 0;
              return planCard(
                color: done ? C.emerald : (pay != null ? C.emerald : C.red),
                onTap: () => edit(x),
                child: Column(crossAxisAlignment: CrossAxisAlignment.stretch, children: [
                  Text(x.name, style: const TextStyle(fontSize: 16, fontWeight: FontWeight.w900)),
                  const SizedBox(height: 4),
                  progressBar(x.total <= 0 ? 0 : d.debtPaid(x.id) / x.total, C.emerald),
                  kv('اتدفع', egp(d.debtPaid(x.id)), c: C.emerald),
                  kv('فاضل', egp(rem), c: done ? C.emerald : C.red, bold: true),
                  kv('القسط', '${egp(x.installment)} • يوم ${x.dueDay}'),
                  kv('فاضل كام شهر', done ? 'خلص' : '${d.debtMonthsLeft(x)} شهر'),
                  const SizedBox(height: 6),
                  if (done)
                    const Text('خلص — مبروك', style: TextStyle(color: C.emerald, fontWeight: FontWeight.w800))
                  else if (pay != null)
                    Text('قسط ${monthLabel(mk)} اتدفع ${egp(pay.amount)} من ${d.placeName(pay.placeId)}', style: const TextStyle(color: C.emerald))
                  else
                    FilledButton(
                      onPressed: () async {
                        await widget.shell.openForm(tExpense, prefill: d.debtDraft(x, mk), contextLine: 'قسط ${x.name} • ${monthLabel(mk)}');
                        if (mounted) setState(() {});
                      },
                      child: Text('ادفع قسط ${monthLabel(mk)}'),
                    ),
                  if (!x.active) const Text('موقوف', style: TextStyle(color: C.muted)),
                  Align(
                    alignment: AlignmentDirectional.centerEnd,
                    child: TextButton(
                      onPressed: () async {
                        x.active = !x.active;
                        await widget.shell.persist();
                        setState(() {});
                      },
                      child: Text(x.active ? 'وقّفه' : 'شغّله'),
                    ),
                  ),
                ]),
              );
            }),
        ]),
      );
}

// ---------- (F) الجمعيات ----------
class JamiyasScreen extends StatefulWidget {
  final _HomeShellState shell;
  const JamiyasScreen({super.key, required this.shell});
  @override
  State<JamiyasScreen> createState() => _JamiyasScreenState();
}

class _JamiyasScreenState extends State<JamiyasScreen> {
  MoneyData get d => widget.shell.own;
  final mk = monthKeyOf(DateTime.now());

  Future<void> edit([Jamiya? x]) async {
    final r = await fieldsDialog(context, x == null ? 'جمعية جديدة' : 'تعديل الجمعية', [
      FSpec('name', 'اسم الجمعية', init: x?.name ?? ''),
      FSpec('inst', 'القسط الشهري', kind: 'money', init: _m(x?.installment ?? 0)),
      FSpec('members', 'عدد الأعضاء (الشهور)', kind: 'int', init: '${x?.members ?? 10}', minV: 2, maxV: 60),
      FSpec('start', 'بدأت شهر', kind: 'month', init: x?.startMonth ?? mk),
      FSpec('turn', 'شهر دوري (أقبض)', kind: 'month', init: x?.turnMonth ?? mk),
      FSpec('day', 'يوم الدفع', kind: 'int', init: '${x?.payDay ?? 1}'),
    ]);
    if (r == null) return;
    final y = x ?? Jamiya(id: newId('jm'), name: '', startMonth: mk, turnMonth: mk);
    y.name = r['name']!;
    y.installment = int.parse(r['inst']!);
    y.members = int.parse(r['members']!);
    y.startMonth = r['start']!;
    y.turnMonth = r['turn']!;
    y.payDay = int.parse(r['day']!);
    if (x == null) d.jamiyas.add(y);
    await widget.shell.persist();
    setState(() {});
  }

  @override
  Widget build(BuildContext context) => Scaffold(
        appBar: AppBar(title: const Text('الجمعيات')),
        floatingActionButton: FloatingActionButton.extended(onPressed: () => edit(), icon: const Icon(Icons.add_rounded), label: const Text('جمعية جديدة')),
        body: ListView(padding: const EdgeInsets.fromLTRB(16, 6, 16, 100), children: [
          const Text('القسط بيتخصم من المكان بس مش بيتحسب صرف (دي فلوسك راجعالك). لما دورك ييجي سجّل «قبضت».',
              style: TextStyle(color: C.muted, fontSize: 12)),
          const SizedBox(height: 8),
          if (d.jamiyas.isEmpty)
            const Padding(padding: EdgeInsets.all(24), child: Text('مفيش جمعيات', textAlign: TextAlign.center, style: TextStyle(color: C.muted))),
          for (final x in d.jamiyas)
            Builder(builder: (_) {
              final paidN = d.jamPaidCount(x.id);
              final got = d.jamPayout(x.id);
              final thisPaid = d.jamPayment(x.id, mk);
              return planCard(
                color: C.blue,
                onTap: () => edit(x),
                child: Column(crossAxisAlignment: CrossAxisAlignment.stretch, children: [
                  Text(x.name, style: const TextStyle(fontSize: 16, fontWeight: FontWeight.w900)),
                  const SizedBox(height: 4),
                  progressBar(paidN / x.members, C.blue),
                  kv('دفعت', '$paidN من ${x.members} قسط (${egp(paidN * x.installment)})'),
                  kv('القسط', '${egp(x.installment)} • يوم ${x.payDay}'),
                  kv('من ${monthLabel(x.startMonth)} لـ ${monthLabel(x.endMonth)}', ''),
                  kv('دوري', '${monthLabel(x.turnMonth)} • ${egp(x.payout)}', c: C.gold, bold: true),
                  kv('قبضتها؟', got == null ? 'لسه' : '${egp(got.amount)} في ${d.placeName(got.placeId)}', c: got == null ? C.muted : C.emerald,
                      maskKey: got == null ? null : 'txn:${got.id}', places: got == null ? const [] : txnPlaces(got)),
                  const SizedBox(height: 6),
                  Row(children: [
                    if (x.covers(mk))
                      Expanded(
                        child: thisPaid != null
                            ? Text('قسط ${monthLabel(mk)} اتدفع', style: const TextStyle(color: C.emerald))
                            : FilledButton(
                                onPressed: () async {
                                  await payJamiya(widget.shell, x, mk);
                                  if (mounted) setState(() {});
                                },
                                child: Text('ادفع قسط ${monthLabel(mk)}')),
                      ),
                    if (got == null) ...[
                      const SizedBox(width: 8),
                      Expanded(
                        child: OutlinedButton(
                          onPressed: () async {
                            await widget.shell.openForm(tJamGet,
                                prefill: Txn(id: newId('tx'), type: tJamGet, amount: x.payout, date: isoDate(DateTime.now()), placeId: '', refId: x.id, billMonth: mk),
                                contextLine: 'قبضت جمعية ${x.name} (مش دخل جديد — دي فلوسك)');
                            if (mounted) setState(() {});
                          },
                          child: const Text('قبضت'),
                        ),
                      ),
                    ],
                  ]),
                ]),
              );
            }),
        ]),
      );
}

// ---------- (F) التحويش ----------
class GoalsScreen extends StatefulWidget {
  final _HomeShellState shell;
  const GoalsScreen({super.key, required this.shell});
  @override
  State<GoalsScreen> createState() => _GoalsScreenState();
}

class _GoalsScreenState extends State<GoalsScreen> {
  MoneyData get d => widget.shell.own;

  Future<void> edit([Goal? x]) async {
    final r = await fieldsDialog(context, x == null ? 'هدف تحويش جديد' : 'تعديل', [
      FSpec('name', 'بتحوّش لإيه؟', init: x?.name ?? ''),
      FSpec('target', 'المبلغ المطلوب (اختياري)', kind: 'money', init: _m(x?.target ?? 0)),
    ]);
    if (r == null) return;
    final y = x ?? Goal(id: newId('gl'), name: '');
    y.name = r['name']!;
    y.target = int.parse(r['target']!);
    if (x == null) d.goals.add(y);
    await widget.shell.persist();
    setState(() {});
  }

  Future<void> move(Goal g, String type) async {
    await widget.shell.openForm(type,
        prefill: Txn(id: newId('tx'), type: type, amount: 0, date: isoDate(DateTime.now()), placeId: '', refId: g.id),
        contextLine: type == tSave ? 'تحويش «${g.name}» (مش صرف — الفلوس بتتنقل من المكان للحصالة)' : 'سحب من تحويش «${g.name}»');
    if (mounted) setState(() {});
  }

  @override
  Widget build(BuildContext context) => Scaffold(
        appBar: AppBar(title: const Text('التحويش (الحصالة)')),
        floatingActionButton: FloatingActionButton.extended(onPressed: () => edit(), icon: const Icon(Icons.add_rounded), label: const Text('هدف جديد')),
        body: ListView(padding: const EdgeInsets.fromLTRB(16, 6, 16, 100), children: [
          const Text('الفلوس بتخرج من المكان للحصالة — مش صرف. والسحب منها بيرجعها لمكان.', style: TextStyle(color: C.muted, fontSize: 12)),
          const SizedBox(height: 8),
          if (d.goals.isEmpty)
            const Padding(padding: EdgeInsets.all(24), child: Text('مفيش أهداف', textAlign: TextAlign.center, style: TextStyle(color: C.muted))),
          for (final g in d.goals)
            Builder(builder: (_) {
              final sv = d.goalSaved(g.id);
              return planCard(
                color: C.emerald,
                onTap: () => edit(g),
                child: Column(crossAxisAlignment: CrossAxisAlignment.stretch, children: [
                  Text(g.name, style: const TextStyle(fontSize: 16, fontWeight: FontWeight.w900)),
                  const SizedBox(height: 4),
                  if (g.target > 0) progressBar(sv / g.target, C.emerald),
                  kv('اتحوّش', egp(sv), c: C.emerald, bold: true, maskKey: 'goal:${g.id}'),
                  if (g.target > 0) kv('المطلوب', '${egp(g.target)} • فاضل ${egp(max(0, g.target - sv))}', maskKey: 'goal:${g.id}'),
                  const SizedBox(height: 6),
                  Row(children: [
                    Expanded(child: FilledButton(onPressed: () => move(g, tSave), child: const Text('حوّش'))),
                    const SizedBox(width: 8),
                    Expanded(child: OutlinedButton(onPressed: sv > 0 ? () => move(g, tUnsave) : null, child: const Text('اسحب'))),
                  ]),
                ]),
              );
            }),
        ]),
      );
}

// ---------- (D) المتكرر ----------
class RecurringScreen extends StatefulWidget {
  final _HomeShellState shell;
  const RecurringScreen({super.key, required this.shell});
  @override
  State<RecurringScreen> createState() => _RecurringScreenState();
}

class _RecurringScreenState extends State<RecurringScreen> {
  MoneyData get d => widget.shell.own;

  Future<void> edit([Recurring? x]) async {
    final r = await fieldsDialog(context, x == null ? 'مصروف متكرر جديد' : 'تعديل', [
      FSpec('name', 'اسمه (إيجار، مصروف العيال…)', init: x?.name ?? ''),
      FSpec('amount', 'المبلغ', kind: 'money', init: _m(x?.amount ?? 0)),
      FSpec('day', 'يومه في الشهر', kind: 'int', init: '${x?.day ?? 1}'),
    ], note: 'في يومه بيظهرلك «مستني موافقتك» — عمره ما بيتسجل لوحده.');
    if (r == null || !mounted) return;
    final y = x ?? Recurring(id: newId('rc'), name: '');
    y.name = r['name']!;
    y.amount = int.parse(r['amount']!);
    y.day = int.parse(r['day']!);
    final g = await showModalBottomSheet<String>(
      context: context,
      builder: (c) => SafeArea(
        child: Padding(
          padding: const EdgeInsets.all(16),
          child: Column(mainAxisSize: MainAxisSize.min, crossAxisAlignment: CrossAxisAlignment.stretch, children: [
            const Text('النوع', style: TextStyle(fontSize: 17, fontWeight: FontWeight.w800)),
            for (final k in kGroups) ListTile(title: Text(k), selected: k == y.group, onTap: () => Navigator.pop(c, k)),
          ]),
        ),
      ),
    );
    if (g != null) y.group = g;
    if (!mounted) return;
    final pl = await pickPlace(context, d, title: 'بيتدفع من أنهي مكان؟');
    if (pl != null) y.placeId = pl;
    y.category = d.addCategory(y.group, y.name);
    if (x == null) d.recurring.add(y);
    await widget.shell.persist();
    if (mounted) setState(() {});
  }

  @override
  Widget build(BuildContext context) {
    final mk = monthKeyOf(DateTime.now());
    return Scaffold(
      appBar: AppBar(title: const Text('مصروفات متكررة')),
      floatingActionButton: FloatingActionButton.extended(onPressed: () => edit(), icon: const Icon(Icons.add_rounded), label: const Text('متكرر جديد')),
      body: ListView(padding: const EdgeInsets.fromLTRB(16, 6, 16, 100), children: [
        const Text('إيجار، نت، مصروف العيال… في يومه بيطلع في الرئيسية «مستني موافقتك» — بتراجعه وتدوس «سجّل».',
            style: TextStyle(color: C.muted, fontSize: 12)),
        const SizedBox(height: 8),
        if (d.recurring.isEmpty)
          const Padding(padding: EdgeInsets.all(24), child: Text('مفيش متكرر', textAlign: TextAlign.center, style: TextStyle(color: C.muted))),
        for (final r in d.recurring)
          planCard(
            color: r.active ? C.gold : C.line,
            onTap: () => edit(r),
            child: Row(children: [
              Expanded(
                  child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
                Text(r.name, style: const TextStyle(fontWeight: FontWeight.w800)),
                Text('${egp(r.amount)} • يوم ${r.day} • ${r.group} • من ${d.placeName(r.placeId)}',
                    style: const TextStyle(color: C.muted, fontSize: 12)),
                Text(d.recurringDone(r, mk) ? '${monthLabel(mk)}: خلص' : '${monthLabel(mk)}: لسه',
                    style: TextStyle(color: d.recurringDone(r, mk) ? C.emerald : C.gold, fontSize: 12)),
              ])),
              Switch(
                  value: r.active,
                  onChanged: (v) async {
                    r.active = v;
                    await widget.shell.persist();
                    setState(() {});
                  }),
              IconButton(
                  onPressed: () async {
                    final ok = await confirmDialog(context, 'تمسحه؟', r.name, yes: 'امسح', danger: true);
                    if (!ok) return;
                    d.recurring.remove(r);
                    await widget.shell.persist();
                    setState(() {});
                  },
                  icon: const Icon(Icons.delete_outline_rounded, color: C.muted)),
            ]),
          ),
      ]),
    );
  }
}

// ---------- (B) الميزانية ----------
class BudgetsScreen extends StatefulWidget {
  final _HomeShellState shell;
  const BudgetsScreen({super.key, required this.shell});
  @override
  State<BudgetsScreen> createState() => _BudgetsScreenState();
}

class _BudgetsScreenState extends State<BudgetsScreen> {
  MoneyData get d => widget.shell.own;
  String mk = monthKeyOf(DateTime.now());

  Future<void> setFor(String key) async {
    final r = await fieldsDialog(context, key, [FSpec('amount', 'ميزانية الشهر', kind: 'money', init: _m(d.budgets[key] ?? 0))],
        note: 'هتنبهك عند 80% وعند 100% — اكتب 0 عشان تشيلها');
    if (r == null) return;
    final v = int.parse(r['amount']!);
    if (v <= 0) {
      d.budgets.remove(key);
    } else {
      d.budgets[key] = v;
    }
    await widget.shell.persist();
    setState(() {});
  }

  Future<void> add() async {
    final keys = d.budgetKeys().where((k) => !d.budgets.containsKey(k)).toList();
    final k = await showModalBottomSheet<String>(
      context: context,
      isScrollControlled: true,
      builder: (c) => SafeArea(
        child: Padding(
          padding: const EdgeInsets.fromLTRB(16, 18, 16, 12),
          child: Column(mainAxisSize: MainAxisSize.min, crossAxisAlignment: CrossAxisAlignment.stretch, children: [
            const Text('ميزانية لأنهي بند؟', style: TextStyle(fontSize: 17, fontWeight: FontWeight.w800)),
            Flexible(
                child: ListView(shrinkWrap: true, children: [
              for (final x in keys) ListTile(title: Text(x), onTap: () => Navigator.pop(c, x)),
            ])),
          ]),
        ),
      ),
    );
    if (k != null) await setFor(k);
  }

  @override
  Widget build(BuildContext context) {
    final st = d.budgetStates(mk);
    return Scaffold(
      appBar: AppBar(title: const Text('ميزانية الشهر')),
      floatingActionButton: FloatingActionButton.extended(onPressed: add, icon: const Icon(Icons.add_rounded), label: const Text('بند')),
      body: ListView(padding: const EdgeInsets.fromLTRB(16, 6, 16, 100), children: [
        MonthSwitcher(month: mk, onChanged: (m) => setState(() => mk = m)),
        const Text('بتتحسب من صرف التليفونين (لو استلمت نسخة التاني). فلوس الأمانة والتحويش والجمعيات مش داخلة.',
            style: TextStyle(color: C.muted, fontSize: 12)),
        const SizedBox(height: 8),
        if (st.isEmpty)
          const Padding(padding: EdgeInsets.all(24), child: Text('مفيش ميزانية — دوس «بند»', textAlign: TextAlign.center, style: TextStyle(color: C.muted))),
        for (final b in st)
          planCard(
            color: b.level >= 100 ? C.red : (b.level >= 80 ? C.gold : C.emerald),
            onTap: () => setFor(b.key),
            child: Column(crossAxisAlignment: CrossAxisAlignment.stretch, children: [
              Row(children: [
                Expanded(child: Text(b.key, style: const TextStyle(fontWeight: FontWeight.w800))),
                Text('${b.pct}%', style: TextStyle(fontWeight: FontWeight.w900, color: b.level >= 100 ? C.red : (b.level >= 80 ? C.gold : C.emerald))),
              ]),
              const SizedBox(height: 4),
              progressBar(b.spent / b.limit, b.level >= 100 ? C.red : (b.level >= 80 ? C.gold : C.emerald)),
              const SizedBox(height: 2),
              Text('${egp(b.spent)} من ${egp(b.limit)} • فاضل ${egp(max(0, b.limit - b.spent))}', style: const TextStyle(color: C.muted, fontSize: 12)),
            ]),
          ),
      ]),
    );
  }
}

// ---------- (E) الرسوم ----------
const List<Color> kChartColors = [
  Color(0xFF2BC0A0), Color(0xFFE0B04A), Color(0xFF4FA3E0), Color(0xFFE0605A),
  Color(0xFF9C7BE0), Color(0xFF6FD06F), Color(0xFFE08A3C), Color(0xFF8A9BA8),
];

class PiePainter extends CustomPainter {
  final List<int> values;
  PiePainter(this.values);
  @override
  void paint(Canvas canvas, Size size) {
    final total = values.fold<int>(0, (s, v) => s + v);
    if (total <= 0) return;
    final r = Rect.fromCircle(center: size.center(Offset.zero), radius: min(size.width, size.height) / 2);
    var a = -pi / 2;
    for (var i = 0; i < values.length; i++) {
      final sw = 2 * pi * values[i] / total;
      canvas.drawArc(r, a, sw, true, Paint()..color = kChartColors[i % kChartColors.length]);
      a += sw;
    }
    canvas.drawCircle(r.center, r.width * 0.28, Paint()..color = C.card);
  }

  @override
  bool shouldRepaint(covariant PiePainter old) => old.values.join(',') != values.join(',');
}

class BarsPainter extends CustomPainter {
  final List<int> values;
  final int highlight;
  BarsPainter(this.values, this.highlight);
  @override
  void paint(Canvas canvas, Size size) {
    final mx = values.fold<int>(1, max);
    final n = values.length;
    if (n == 0) return;
    final w = size.width / n;
    for (var i = 0; i < n; i++) {
      final h = size.height * values[i] / mx;
      final rect = RRect.fromRectAndRadius(Rect.fromLTWH(size.width - (i + 1) * w + w * 0.2, size.height - h, w * 0.6, h), const Radius.circular(6));
      canvas.drawRRect(rect, Paint()..color = i == highlight ? C.gold : C.emerald.withValues(alpha: 0.55));
    }
  }

  @override
  bool shouldRepaint(covariant BarsPainter old) => old.values.join(',') != values.join(',') || old.highlight != highlight;
}

class ChartsScreen extends StatefulWidget {
  final _HomeShellState shell;
  const ChartsScreen({super.key, required this.shell});
  @override
  State<ChartsScreen> createState() => _ChartsScreenState();
}

class _ChartsScreenState extends State<ChartsScreen> {
  late String mk = widget.shell.month;

  @override
  Widget build(BuildContext context) {
    final d = widget.shell.d;
    final s = d.combinedSummary(mk);
    final prev = d.combinedSummary(addMonths(mk, -1));
    final cats = s.byCategory.entries.toList()..sort((a, b) => b.value.compareTo(a.value));
    final top = cats.take(7).toList();
    final rest = cats.skip(7).fold<int>(0, (x, e) => x + e.value);
    final pieL = [for (final e in top) e.key, if (rest > 0) 'باقي البنود'];
    final pieV = [for (final e in top) e.value, if (rest > 0) rest];
    final months = [for (var i = 5; i >= 0; i--) addMonths(mk, -i)];
    final mv = [for (final m in months) d.combinedSummary(m).totalSpend];
    final groups = {...s.byGroup.keys, ...prev.byGroup.keys}.toList();
    return Scaffold(
      appBar: AppBar(title: const Text('رسوم الصرف')),
      body: ListView(padding: const EdgeInsets.fromLTRB(16, 6, 16, 40), children: [
        MonthSwitcher(month: mk, onChanged: (m) => setState(() => mk = m)),
        const Text('صرفك بس (مصروفات + فواتير + سحب) — الأمانات والتحويش والجمعيات والتحويلات مش داخلة.',
            style: TextStyle(color: C.muted, fontSize: 12)),
        const SectionTitle('الصرف حسب البند'),
        if (pieV.isEmpty)
          const Padding(padding: EdgeInsets.all(20), child: Text('مفيش صرف الشهر ده', textAlign: TextAlign.center, style: TextStyle(color: C.muted)))
        else ...[
          SizedBox(height: 200, child: CustomPaint(painter: PiePainter(pieV), child: const SizedBox.expand())),
          const SizedBox(height: 10),
          for (var i = 0; i < pieL.length; i++)
            Row(children: [
              Container(width: 12, height: 12, decoration: BoxDecoration(color: kChartColors[i % kChartColors.length], borderRadius: BorderRadius.circular(3))),
              const SizedBox(width: 8),
              Expanded(child: Text(pieL[i], style: const TextStyle(fontSize: 13))),
              Text('${egp(pieV[i])} • ${(pieV[i] * 100 / max(1, s.totalSpend)).round()}%', style: const TextStyle(fontWeight: FontWeight.w700, fontSize: 13)),
            ]),
        ],
        const SectionTitle('الشهر ده والشهر اللي فات'),
        planCard(
          color: C.gold,
          child: Column(children: [
            kv('${monthLabel(mk)}', egp(s.totalSpend), c: C.gold, bold: true),
            kv('${monthLabel(addMonths(mk, -1))}', egp(prev.totalSpend)),
            kv('الفرق', '${s.totalSpend >= prev.totalSpend ? '+' : '-'}${egp((s.totalSpend - prev.totalSpend).abs())}',
                c: s.totalSpend > prev.totalSpend ? C.red : C.emerald, bold: true),
            const Divider(),
            for (final g in groups)
              Padding(
                padding: const EdgeInsets.symmetric(vertical: 4),
                child: Column(crossAxisAlignment: CrossAxisAlignment.stretch, children: [
                  Text(g, style: const TextStyle(fontWeight: FontWeight.w700)),
                  const SizedBox(height: 2),
                  progressBar((s.byGroup[g] ?? 0) / max(1, max(s.byGroup[g] ?? 0, prev.byGroup[g] ?? 0)), C.gold),
                  const SizedBox(height: 2),
                  progressBar((prev.byGroup[g] ?? 0) / max(1, max(s.byGroup[g] ?? 0, prev.byGroup[g] ?? 0)), C.emerald.withValues(alpha: 0.6)),
                  Text('ده: ${egp(s.byGroup[g] ?? 0)} • اللي فات: ${egp(prev.byGroup[g] ?? 0)}', style: const TextStyle(color: C.muted, fontSize: 12)),
                ]),
              ),
          ]),
        ),
        const SectionTitle('آخر 6 شهور'),
        SizedBox(height: 150, child: CustomPaint(painter: BarsPainter(mv, 5), child: const SizedBox.expand())),
        Row(children: [
          for (var i = 0; i < months.length; i++)
            Expanded(
                child: Column(children: [
              Text(arabicMonths[monthFirst(months[i]).month - 1], textAlign: TextAlign.center, style: const TextStyle(fontSize: 10.5, color: C.muted)),
              Text(money(mv[i]), textAlign: TextAlign.center, style: const TextStyle(fontSize: 10.5)),
            ])),
        ]),
      ]),
    );
  }
}

class BillDialog extends StatefulWidget {
  final Bill? bill;
  final List<String> names;
  final MoneyData? data; // v9: عشان «الفاتورة دي بتاعة مين»
  final String presetOwner;
  const BillDialog({super.key, this.bill, this.names = kDefaultBillNames, this.data, this.presetOwner = ''});
  @override
  State<BillDialog> createState() => _BillDialogState();
}

class _BillDialogState extends State<BillDialog> {
  late final TextEditingController name = TextEditingController(text: widget.bill?.name ?? '');
  late final TextEditingController usual =
      TextEditingController(text: (widget.bill?.usual ?? 0) > 0 ? money(widget.bill!.usual).replaceAll(',', '') : '');
  late String kind = widget.bill?.kind ?? 'بيت';
  late int day = widget.bill?.dueDay ?? 1;
  late bool active = widget.bill?.active ?? true;
  late String owner = widget.bill?.ownerId ?? widget.presetOwner;

  Widget ownerPicker() {
    final d = widget.data;
    if (d == null) return const SizedBox.shrink();
    return Column(crossAxisAlignment: CrossAxisAlignment.stretch, children: [
      const SizedBox(height: 10),
      const Text('الفاتورة دي بتاعة مين؟', style: TextStyle(fontWeight: FontWeight.w700)),
      const SizedBox(height: 4),
      Wrap(spacing: 6, runSpacing: 6, children: [
        ChoiceChip(label: const Text('بتاعتي'), selected: owner.isEmpty, onSelected: (_) => setState(() => owner = '')),
        for (final p in d.trustPersons)
          ChoiceChip(label: Text(p.name), selected: owner == p.id, onSelected: (_) => setState(() => owner = p.id)),
        ActionChip(
          avatar: const Icon(Icons.person_add_alt_1_rounded, size: 18),
          label: const Text('حد تاني'),
          onPressed: () async {
            final n = await askText(context, 'اسم الشخص (الفاتورة بتتدفع من فلوسه)',
                hint: 'من قايمة الناس أو اسم جديد — بيتحفظ');
            if (n == null) return;
            final p = d.addTrustPerson(n);
            if (p != null) setState(() => owner = p.id);
          },
        ),
      ]),
      if (owner.isNotEmpty)
        const Padding(
          padding: EdgeInsets.only(top: 4),
          child: Text('بتتدفع من أمانته ومش بتتحسب من صرفك', style: TextStyle(color: C.muted, fontSize: 11.5)),
        ),
    ]);
  }

  @override
  Widget build(BuildContext context) {
    return AlertDialog(
      title: Text(widget.bill == null ? 'فاتورة جديدة' : 'تعديل الفاتورة', style: const TextStyle(fontWeight: FontWeight.w800)),
      content: SingleChildScrollView(
        child: Column(mainAxisSize: MainAxisSize.min, crossAxisAlignment: CrossAxisAlignment.stretch, children: [
          Wrap(spacing: 6, children: [
            for (final s in widget.names)
              ActionChip(label: Text(s), onPressed: () => setState(() {
                    name.text = s;
                    if (s.contains('نت') || s.contains('باقة')) kind = 'نت';
                  })),
          ]),
          const SizedBox(height: 8),
          TextField(
              controller: name,
              decoration: const InputDecoration(
                  labelText: 'اسم الفاتورة (اختار أو اكتب)', helperText: 'أي اسم جديد بيتحفظ ويطلعلك في الاختيارات')),
          const SizedBox(height: 10),
          SegmentedButton<String>(
            segments: const [
              ButtonSegment(value: 'بيت', label: Text('بيت'), icon: Icon(Icons.home_work_rounded)),
              ButtonSegment(value: 'نت', label: Text('نت'), icon: Icon(Icons.wifi_rounded)),
            ],
            selected: {kind},
            onSelectionChanged: (s) => setState(() => kind = s.first),
          ),
          const SizedBox(height: 10),
          Row(children: [
            const Text('يوم الدفع في الشهر:'),
            const Spacer(),
            IconButton(onPressed: () => setState(() => day = day <= 1 ? 31 : day - 1), icon: const Icon(Icons.remove_rounded)),
            Text('$day', style: const TextStyle(fontSize: 18, fontWeight: FontWeight.w800)),
            IconButton(onPressed: () => setState(() => day = day >= 31 ? 1 : day + 1), icon: const Icon(Icons.add_rounded)),
          ]),
          TextField(
            controller: usual,
            keyboardType: const TextInputType.numberWithOptions(decimal: true),
            decoration: const InputDecoration(labelText: 'المبلغ المعتاد (اختياري)', suffixText: 'جنيه'),
          ),
          ownerPicker(),
          if (widget.bill != null)
            SwitchListTile(
              contentPadding: EdgeInsets.zero,
              title: const Text('شغالة كل شهر'),
              value: active,
              onChanged: (v) => setState(() => active = v),
            ),
        ]),
      ),
      actions: [
        TextButton(onPressed: () => Navigator.pop(context), child: const Text('إلغاء')),
        FilledButton(
          onPressed: () {
            if (cleanLabel(name.text).isEmpty) return;
            Navigator.pop(
                context,
                Bill(
                  id: widget.bill?.id ?? newId('bi'),
                  name: cleanLabel(name.text),
                  kind: kind,
                  dueDay: day,
                  usual: parseMoney(usual.text) ?? 0,
                  active: active,
                  ownerId: owner,
                ));
          },
          child: const Text('حفظ'),
        ),
      ],
    );
  }
}

// ---------- الشهر (الإجمالي + التليفون التاني + Excel) ----------

class MonthTab extends StatefulWidget {
  final _HomeShellState shell;
  const MonthTab({super.key, required this.shell});
  @override
  State<MonthTab> createState() => _MonthTabState();
}

class _MonthTabState extends State<MonthTab> {
  bool busy = false;
  _HomeShellState get sh => widget.shell;
  MoneyData get d => sh.d;

  Future<void> exportExcel() async {
    // v6: ملف الإكسيل فيه الأرصدة ← محتاج الرقم السري لو الإخفاء شغال
    if (balanceGuard.enabled && !await askPin(context, title: 'الرقم السري عشان الإكسيل (فيه الأرصدة)')) return;
    if (!mounted) return;
    setState(() => busy = true);
    try {
      final bytes = buildMonthExcel(d, sh.month);
      if (bytes == null) throw 'Excel';
      final dir = await getAppFolder();
      final ex = Directory('${dir.path}/Excel');
      if (!await ex.exists()) await ex.create(recursive: true);
      final f = File('${ex.path}/A2R Money ${sh.month}.xlsx');
      await f.writeAsBytes(bytes, flush: true);
      if (!mounted) return;
      await showModalBottomSheet(
        context: context,
        builder: (c) => SafeArea(
          child: Padding(
            padding: const EdgeInsets.all(18),
            child: Column(mainAxisSize: MainAxisSize.min, crossAxisAlignment: CrossAxisAlignment.stretch, children: [
              const Text('الشيت اتحفظ', style: TextStyle(fontSize: 18, fontWeight: FontWeight.w800)),
              Text(f.path, style: const TextStyle(color: C.muted, fontSize: 12)),
              const SizedBox(height: 12),
              FilledButton.icon(
                  onPressed: () {
                    Navigator.pop(c);
                    openOrShareFile(context, f.path, kXlsxMime);
                  },
                  icon: const Icon(Icons.open_in_new_rounded),
                  label: const Text('افتح الشيت')),
              const SizedBox(height: 8),
              OutlinedButton.icon(
                  onPressed: () {
                    Navigator.pop(c);
                    Share.shareXFiles([XFile(f.path, mimeType: kXlsxMime)]);
                  },
                  icon: const Icon(Icons.share_rounded),
                  label: const Text('ابعته')),
            ]),
          ),
        ),
      );
    } catch (e) {
      if (mounted) toast(context, 'الشيت ماتعملش: $e', bad: true);
    } finally {
      if (mounted) setState(() => busy = false);
    }
  }

  Future<void> receiveMonth() async {
    setState(() => busy = true);
    await getAppFolder(requestPermissions: true);
    final files = await listMonthFiles(d.phoneId);
    if (!mounted) return;
    setState(() => busy = false);
    final pick = await showModalBottomSheet<FoundFile>(
      context: context,
      isScrollControlled: true,
      builder: (c) => SafeArea(
        child: Padding(
          padding: const EdgeInsets.fromLTRB(16, 18, 16, 12),
          child: Column(mainAxisSize: MainAxisSize.min, crossAxisAlignment: CrossAxisAlignment.stretch, children: [
            const Text('نسخ التليفون التاني اللي لقيناها', style: TextStyle(fontSize: 18, fontWeight: FontWeight.w800)),
            const Text('من واتساب و Download — نزّل الملف من الشات الأول', style: TextStyle(color: C.muted, fontSize: 12)),
            const SizedBox(height: 10),
            if (files.isEmpty)
              const Padding(
                padding: EdgeInsets.all(16),
                child: Text('مفيش ملفات. خلي التليفون التاني يدوس «ابعت نسختي» ويبعتها على واتساب، '
                    'وانت افتح الملف في الشات مرة (عشان يتنزل) وارجع هنا.',
                    style: TextStyle(color: C.muted)),
              ),
            Flexible(
              child: ListView(shrinkWrap: true, children: [
                for (final f in files)
                  ListTile(
                    leading: const Icon(Icons.description_rounded, color: C.gold),
                    title: Text(f.label, style: const TextStyle(fontWeight: FontWeight.w700)),
                    subtitle: Text('اتعمل ${arDate(f.when)} ${two(f.when.hour)}:${two(f.when.minute)}',
                        style: const TextStyle(color: C.muted, fontSize: 12)),
                    onTap: () => Navigator.pop(c, f),
                  ),
              ]),
            ),
          ]),
        ),
      ),
    );
    if (pick == null) return;
    final key = '${pick.json['phoneId']}|${pick.json['month']}';
    final old = pick.json['type'] == 'month' ? d.imported[key] : null;
    if (old != null && mounted) {
      final ok = await confirmDialog(context, 'الشهر ده متضاف قبل كده',
          'هيتبدل القديم (${old.txns.length} عملية) بالجديد — مفيش تكرار. تكمل؟', yes: 'بدّله');
      if (!ok) return;
    }
    final r = d.importCopyJson(pick.json);
    if (r.ok) {
      if (pick.json['type'] == 'month') sh.setMonth('${pick.json['month']}');
      await sh.persist();
    }
    if (mounted) toast(context, r.message, bad: !r.ok);
  }

  Widget _trRow(IconData ic, String label, int v, Color c) => Padding(
        padding: const EdgeInsets.symmetric(vertical: 3),
        child: Row(children: [
          Icon(ic, color: c, size: 20),
          const SizedBox(width: 8),
          Expanded(child: Text(label, style: const TextStyle(fontWeight: FontWeight.w700))),
          MaskedAmount(keyId: 'report:tr', text: egp(v), showIcon: false, style: TextStyle(fontWeight: FontWeight.w900, color: c)),
        ]),
      );

  Widget _trWarn(String m) => Padding(
        padding: const EdgeInsets.only(top: 4, bottom: 2),
        child: Row(crossAxisAlignment: CrossAxisAlignment.start, children: [
          const Icon(Icons.warning_amber_rounded, color: C.red, size: 18),
          const SizedBox(width: 6),
          Expanded(child: Text(m, style: const TextStyle(color: C.red, fontSize: 12))),
        ]),
      );

  @override
  Widget build(BuildContext context) {
    final mk = sh.month;
    final own = d.ownSummary(mk);
    final imports = d.importedFor(mk);
    final all = d.combinedSummary(mk);
    final tc = d.transferCheck(mk);
    final maxG = all.byGroup.values.fold<int>(1, max);
    return ListView(padding: const EdgeInsets.fromLTRB(16, 6, 16, 40), children: [
      MonthSwitcher(month: mk, onChanged: sh.setMonth),
      Container(
        padding: const EdgeInsets.all(18),
        decoration: BoxDecoration(
          borderRadius: BorderRadius.circular(24),
          gradient: const LinearGradient(colors: [Color(0xFF3B2A06), Color(0xFF0B3B38)], begin: Alignment.topRight, end: Alignment.bottomLeft),
          border: Border.all(color: C.gold.withValues(alpha: 0.6)),
        ),
        child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
          Text(imports.isEmpty ? 'إجمالي الصرف' : 'إجمالي الصرف (التليفونين)', style: const TextStyle(color: C.muted, fontWeight: FontWeight.w700)),
          FittedBox(
              fit: BoxFit.scaleDown,
              alignment: AlignmentDirectional.centerStart,
              child: Text(egp(all.totalSpend), style: const TextStyle(fontSize: 32, fontWeight: FontWeight.w900, color: C.gold))),
          const SizedBox(height: 8),
          Wrap(spacing: 8, runSpacing: 6, children: [
            Pill('مصروفات ${money(all.expenses)}', color: C.red),
            Pill('فواتير ${money(all.bills)}', color: C.gold),
            Pill('سحب ${money(all.withdraws)}', color: C.blue),
          ]),
        ]),
      ),
      const SizedBox(height: 8),
      OutlinedButton.icon(
        onPressed: () => Navigator.push(context, MaterialPageRoute(builder: (_) => ChartsScreen(shell: sh))),
        icon: const Icon(Icons.pie_chart_rounded, color: C.gold),
        label: const Text('الرسوم (حسب البند + مقارنة بالشهر اللي فات)'),
      ),
      const SectionTitle('حسب التليفون'),
      _phoneRow(sh.viewOnly ? d.badgeName : '${d.badgeName} (ده)', own, C.gold),
      for (final m in imports)
        _phoneRow('${m.phoneName} • استلمته ${arDateShort(m.exportedAt.length >= 10 ? m.exportedAt.substring(0, 10) : isoDate(DateTime.now()))}',
            d.importedSummary(m), C.emerald,
            onRemove: sh.viewOnly ? null : () async {
              final ok = await confirmDialog(context, 'تشيل ملف ${m.phoneName}؟', 'هيتشال من إجمالي ${monthLabel(mk)} بس',
                  yes: 'شيله', danger: true);
              if (!ok) return;
              d.imported.remove(m.key);
              await sh.persist();
            }),
      if (!sh.viewOnly)
      Padding(
        padding: const EdgeInsets.only(top: 6),
        child: FilledButton.icon(
          style: FilledButton.styleFrom(padding: const EdgeInsets.symmetric(vertical: 13)),
          onPressed: busy ? null : sh.syncNow,
          icon: const Icon(Icons.sync_rounded),
          label: const Text('تحديث', style: TextStyle(fontWeight: FontWeight.w800)),
        ),
      ),
      if (!sh.viewOnly)
      Wrap(alignment: WrapAlignment.center, children: [
        TextButton.icon(
          onPressed: busy ? null : receiveMonth,
          icon: const Icon(Icons.download_rounded, size: 18),
          label: const Text('استلم ملف بإيدك'),
        ),
        TextButton.icon(
          onPressed: busy ? null : sh.receiveTransfer,
          icon: const Icon(Icons.install_mobile_rounded, size: 18, color: C.emerald),
          label: const Text('استلم تحويل'),
        ),
      ]),
      if (tc.sent > 0 || tc.received > 0 || tc.otherSent > 0 || tc.ownReceived > 0)
        Padding(
          padding: const EdgeInsets.only(top: 10),
          child: Container(
            padding: const EdgeInsets.all(12),
            decoration: BoxDecoration(
              color: C.card,
              borderRadius: BorderRadius.circular(18),
              border: Border.all(color: (tc.hasOther && (tc.sent != tc.received || tc.otherSent != tc.ownReceived) ? C.red : C.blue).withValues(alpha: 0.6)),
            ),
            child: Column(crossAxisAlignment: CrossAxisAlignment.stretch, children: [
              if (tc.sent > 0 || tc.received > 0) ...[
                _trRow(Icons.send_to_mobile_rounded, 'انا حوّلت لـ ${d.otherName}', tc.sent, C.blue),
                if (tc.hasOther) _trRow(Icons.install_mobile_rounded, '${d.otherName} استلم', tc.received, C.emerald),
                if (tc.hasOther && tc.sent != tc.received)
                  _trWarn('فرق ${balanceGuard.text((tc.sent - tc.received).abs())} — غالباً في تحويل لسه ماتسجلش عند ${d.otherName} (أو اتسجل في شهر تاني).'),
              ],
              if (tc.otherSent > 0 || tc.ownReceived > 0) ...[
                if (tc.sent > 0 || tc.received > 0) const Divider(height: 14),
                if (tc.hasOther) _trRow(Icons.send_to_mobile_rounded, '${d.otherName} حوّل ليّا', tc.otherSent, C.blue),
                _trRow(Icons.install_mobile_rounded, 'انا استلمت', tc.ownReceived, C.emerald),
                if (tc.hasOther && tc.otherSent != tc.ownReceived)
                  _trWarn('فرق ${balanceGuard.text((tc.otherSent - tc.ownReceived).abs())} — دوس «تحديث» أو «استلم تحويل» عشان تسجّل اللي ناقص.'),
              ],
              const SizedBox(height: 6),
              const Text('التحويلات دي مش بتتحسب صرف — صرف كل تليفون بيتحسب مرة واحدة من نسخته.',
                  style: TextStyle(color: C.muted, fontSize: 11.5)),
            ]),
          ),
        ),
      if (all.byGroup.isNotEmpty) ...[
        const SectionTitle('حسب النوع'),
        for (final e in (all.byGroup.entries.toList()..sort((a, b) => b.value.compareTo(a.value))))
          _bar(e.key, e.value, maxG, e.key == kGroupHome ? C.gold : e.key == kGroupWork ? C.blue : e.key == kGroupPersonal ? C.emerald : C.violet),
      ],
      if (all.byCategory.isNotEmpty) ...[
        const SectionTitle('حسب البند'),
        Container(
          decoration: BoxDecoration(color: C.card, borderRadius: BorderRadius.circular(18), border: Border.all(color: C.line)),
          child: Column(children: [
            for (final e in (all.byCategory.entries.toList()..sort((a, b) => b.value.compareTo(a.value))))
              ListTile(dense: true, title: Text(e.key), trailing: Text(egp(e.value), style: const TextStyle(fontWeight: FontWeight.w800))),
          ]),
        ),
      ],
      if (all.byPerson.isNotEmpty) ...[
        const SectionTitle('الأسرة (صرف كل فرد)'),
        Container(
          decoration: BoxDecoration(color: C.card, borderRadius: BorderRadius.circular(18), border: Border.all(color: C.line)),
          child: Column(children: [
            for (final e in (all.byPerson.entries.toList()..sort((a, b) => b.value.compareTo(a.value))))
              ListTile(
                  dense: true,
                  leading: const Icon(Icons.person_rounded, color: C.emerald),
                  title: Text(e.key),
                  trailing: Text(egp(e.value), style: const TextStyle(fontWeight: FontWeight.w800))),
          ]),
        ),
      ],
      const SectionTitle('فلوس داخلة ورايحة'),
      Container(
        decoration: BoxDecoration(color: C.card, borderRadius: BorderRadius.circular(18), border: Border.all(color: C.line)),
        child: Column(children: [
          ListTile(dense: true, title: const Text('اتضاف رصيد'), trailing: MaskedAmount(keyId: 'report:flow', text: egp(all.added), showIcon: false, style: const TextStyle(color: C.emerald, fontWeight: FontWeight.w800))),
          ListTile(dense: true, title: const Text('سلف اتدفعت'), trailing: MaskedAmount(keyId: 'report:flow', text: egp(all.advancesGiven), showIcon: false, style: const TextStyle(color: C.violet, fontWeight: FontWeight.w800))),
          ListTile(dense: true, title: const Text('سلف رجعت'), trailing: MaskedAmount(keyId: 'report:flow', text: egp(all.advancesBack), showIcon: false, style: const TextStyle(color: C.emerald, fontWeight: FontWeight.w800))),
          ListTile(dense: true, title: const Text('تحويلات بين الأماكن (مش صرف)'), trailing: MaskedAmount(keyId: 'report:flow', text: egp(all.transfers), showIcon: false, style: const TextStyle(color: C.blue, fontWeight: FontWeight.w800))),
          if (own.toPhone > 0)
            ListTile(dense: true, title: Text('اتحول لـ ${d.otherName} (مش صرف)'), trailing: MaskedAmount(keyId: 'report:flow', text: egp(own.toPhone), showIcon: false, style: const TextStyle(color: C.blue, fontWeight: FontWeight.w800))),
          if (own.fromPhone > 0)
            ListTile(dense: true, title: Text('اتاستلم من ${d.otherName} (مش صرف)'), trailing: MaskedAmount(keyId: 'report:flow', text: egp(own.fromPhone), showIcon: false, style: const TextStyle(color: C.emerald, fontWeight: FontWeight.w800))),
          if (own.trustIn > 0)
            ListTile(dense: true, title: const Text('فلوس أمانة اتاستلمت (مش دخل)'), trailing: MaskedAmount(keyId: 'report:flow', text: egp(own.trustIn), showIcon: false, style: const TextStyle(color: C.mine, fontWeight: FontWeight.w800))),
          if (own.trustPay > 0)
            ListTile(dense: true, title: const Text('اتدفع من الأمانات (مش صرف)'), trailing: MaskedAmount(keyId: 'report:flow', text: egp(own.trustPay), showIcon: false, style: const TextStyle(color: C.mine, fontWeight: FontWeight.w800))),
          if (own.saved > 0 || own.unsaved > 0)
            ListTile(dense: true, title: const Text('التحويش (مش صرف)'), trailing: MaskedAmount(keyId: 'report:flow', text: egp(own.saved - own.unsaved), showIcon: false, style: const TextStyle(color: C.blue, fontWeight: FontWeight.w800))),
          if (own.jamPaid > 0 || own.jamGot > 0)
            ListTile(dense: true, title: const Text('الجمعيات: دفعت / قبضت'), trailing: MaskedAmount(keyId: 'report:flow', text: '${money(own.jamPaid)} / ${money(own.jamGot)}', showIcon: false, style: const TextStyle(color: C.blue, fontWeight: FontWeight.w800))),
        ]),
      ),
      const SizedBox(height: 16),
      FilledButton.tonalIcon(
        style: FilledButton.styleFrom(padding: const EdgeInsets.symmetric(vertical: 14)),
        onPressed: busy ? null : exportExcel,
        icon: const Icon(Icons.table_view_rounded),
        label: const Text('طلّع شيت Excel للشهر'),
      ),
    ]);
  }

  Widget _phoneRow(String name, MonthSummary s, Color c, {VoidCallback? onRemove}) => Padding(
        padding: const EdgeInsets.only(bottom: 8),
        child: Container(
          padding: const EdgeInsets.fromLTRB(12, 10, 6, 10),
          decoration: BoxDecoration(color: C.card, borderRadius: BorderRadius.circular(18), border: Border.all(color: c.withValues(alpha: 0.5))),
          child: Row(children: [
            Icon(Icons.phone_android_rounded, color: c),
            const SizedBox(width: 10),
            Expanded(
                child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
              Text(name, style: const TextStyle(fontWeight: FontWeight.w800), maxLines: 1, overflow: TextOverflow.ellipsis),
              Text('${s.count} عملية', style: const TextStyle(color: C.muted, fontSize: 12)),
            ])),
            Text(egp(s.totalSpend), style: TextStyle(fontWeight: FontWeight.w900, color: c)),
            if (onRemove != null) IconButton(onPressed: onRemove, icon: const Icon(Icons.close_rounded, color: C.muted, size: 20)),
          ]),
        ),
      );

  Widget _bar(String l, int v, int maxV, Color c) => Padding(
        padding: const EdgeInsets.only(bottom: 10),
        child: Column(crossAxisAlignment: CrossAxisAlignment.stretch, children: [
          Row(children: [
            Text(l, style: const TextStyle(fontWeight: FontWeight.w700)),
            const Spacer(),
            Text(egp(v), style: TextStyle(fontWeight: FontWeight.w800, color: c)),
          ]),
          const SizedBox(height: 4),
          ClipRRect(
            borderRadius: BorderRadius.circular(8),
            child: LinearProgressIndicator(value: v / maxV, minHeight: 10, color: c, backgroundColor: C.bg2),
          ),
        ]),
      );
}

// ==================== ابدأ بأرصدتك ====================

/// النص اللي اتكتب ← قروش (يقبل سالب «-»، فاضي = صفر)
int? parseOpening(String raw) {
  final t = raw.trim();
  if (t.isEmpty) return 0;
  final neg = t.startsWith('-');
  final v = parseMoney(neg ? t.substring(1) : t);
  if (v == null) return null;
  return neg ? -v : v;
}

class StartBalancesScreen extends StatefulWidget {
  final MoneyData data;
  const StartBalancesScreen({super.key, required this.data});
  @override
  State<StartBalancesScreen> createState() => _StartBalancesScreenState();
}

class _StartBalancesScreenState extends State<StartBalancesScreen> {
  final ctl = <String, TextEditingController>{};
  final err = <String, String?>{};
  MoneyData get d => widget.data;

  @override
  void initState() {
    super.initState();
    for (final p in d.activePlaces) {
      ctl[p.id] = TextEditingController(text: p.opening == 0 ? '' : money(p.opening).replaceAll(',', ''));
    }
  }

  @override
  void dispose() {
    for (final c in ctl.values) {
      c.dispose();
    }
    super.dispose();
  }

  int get total => ctl.values.fold(0, (s, c) => s + (parseOpening(c.text) ?? 0));

  void save() {
    final vals = <String, int?>{};
    var bad = false;
    ctl.forEach((id, c) {
      final v = parseOpening(c.text);
      err[id] = v == null ? 'رقم مش مفهوم' : null;
      if (v == null) bad = true;
      vals[id] = v;
    });
    setState(() {});
    if (bad) return;
    d.setOpenings(vals);
    Navigator.pop(context, true);
  }

  @override
  Widget build(BuildContext context) {
    final places = d.activePlaces;
    return Scaffold(
      appBar: AppBar(title: const Text('ابدأ بأرصدتك')),
      body: ListView(padding: const EdgeInsets.fromLTRB(16, 8, 16, 120), children: [
        const Text('اكتب الفلوس اللي معاك دلوقتي في كل مكان. ده «رصيد البداية» — وبعد كده سجّل المصروف والسحب والإضافة عادي.',
            style: TextStyle(color: C.muted)),
        if (d.txns.isNotEmpty)
          const Padding(
            padding: EdgeInsets.only(top: 8),
            child: Text('خد بالك: عندك عمليات متسجلة — رصيد المكان = البداية + العمليات.',
                style: TextStyle(color: C.gold, fontSize: 12)),
          ),
        const SizedBox(height: 12),
        for (final p in places)
          Padding(
            padding: const EdgeInsets.only(bottom: 12),
            child: TextField(
              controller: ctl[p.id],
              keyboardType: const TextInputType.numberWithOptions(decimal: true, signed: true),
              inputFormatters: [FilteringTextInputFormatter.allow(RegExp(r'[0-9٠-٩۰-۹.,٫،\-]'))],
              onChanged: (_) => setState(() => err[p.id] = null),
              style: const TextStyle(fontSize: 20, fontWeight: FontWeight.w800),
              decoration: InputDecoration(
                labelText: p.name,
                prefixIcon: Icon(placeIcon(p.kind), color: placeColor(p.kind)),
                suffixText: 'جنيه',
                hintText: '0',
                errorText: err[p.id],
              ),
            ),
          ),
        Container(
          padding: const EdgeInsets.all(14),
          decoration: BoxDecoration(
              color: C.card, borderRadius: BorderRadius.circular(18), border: Border.all(color: C.gold.withValues(alpha: 0.5))),
          child: Row(children: [
            const Text('الإجمالي', style: TextStyle(fontWeight: FontWeight.w800)),
            const Spacer(),
            Text(egp(total), style: const TextStyle(fontSize: 20, fontWeight: FontWeight.w900, color: C.gold)),
          ]),
        ),
        const SizedBox(height: 8),
        const Text('عايز مكان تاني (فودافون كاش، بنك تاني…)؟ ضيفه من الإعدادات في جزء «الأماكن»، وهيظهر هنا.',
            style: TextStyle(color: C.muted, fontSize: 12)),
      ]),
      bottomNavigationBar: SafeArea(
        child: Padding(
          padding: const EdgeInsets.fromLTRB(16, 6, 16, 12),
          child: FilledButton.icon(
            style: FilledButton.styleFrom(padding: const EdgeInsets.symmetric(vertical: 16)),
            onPressed: save,
            icon: const Icon(Icons.check_rounded),
            label: const Text('احفظ الأرصدة', style: TextStyle(fontSize: 17, fontWeight: FontWeight.w800)),
          ),
        ),
      ),
    );
  }
}

// ==================== الإعدادات ====================

class SettingsScreen extends StatefulWidget {
  final _HomeShellState shell;
  const SettingsScreen({super.key, required this.shell});
  @override
  State<SettingsScreen> createState() => _SettingsScreenState();
}

class _SettingsScreenState extends State<SettingsScreen> {
  MoneyData get d => widget.shell.own;

  Future<void> save() async {
    await widget.shell.persist();
    if (mounted) setState(() {});
  }

  // ---------- v6: إخفاء الأرصدة برقم سري ----------
  Future<void> togglePin(bool on) async {
    if (on) {
      final pin = await askNewPin(context);
      if (pin == null || !mounted) return;
      d.setPin(pin);
      balanceGuard.hideAll(force: true);
      await save();
      if (mounted) toast(context, 'الأرصدة بقت مخفية — دوس على أي رقم واكتب الرقم السري عشان يبان');
    } else {
      if (!await askPin(context, title: 'الرقم السري الحالي')) return;
      d.clearPin();
      balanceGuard.hideAll();
      await save();
      if (mounted) toast(context, 'الأرصدة بقت ظاهرة على طول');
    }
  }

  Future<void> changePin() async {
    if (!await askPin(context, title: 'الرقم السري الحالي')) return;
    if (!mounted) return;
    final pin = await askNewPin(context);
    if (pin == null || !mounted) return;
    d.setPin(pin);
    balanceGuard.hideAll(force: true);
    await save();
    if (mounted) toast(context, 'اتغيّر الرقم السري');
  }

  Future<void> forgotPin() async {
    final ok = await confirmDialog(
        context,
        'نسيت الرقم السري؟',
        'مفيش طريقة نرجّع بيها الرقم (مش متسجّل في أي حتة، متخزّن متشفّر بس).\n'
            'اللي ممكن نعمله: نلغي إخفاء الأرصدة، وبعدها تعمل رقم جديد لو حابب.\n\n'
            'خلي بالك: الإخفاء ده للأرصدة بس — العمليات والمبالغ في السجل ظاهرة عادي لأي حد ماسك الموبايل.',
        yes: 'الغي الإخفاء',
        danger: true);
    if (!ok) return;
    d.clearPin();
    balanceGuard.hideAll(force: true);
    await save();
    if (mounted) toast(context, 'اتلغى الإخفاء — تقدر تعمل رقم جديد من هنا');
  }

  Future<void> editPlace({Place? p}) async {
    // v6: رصيد البداية رقم رصيد ← محتاج الرقم السري لو الإخفاء شغال
    if (p != null && p.opening != 0 && balanceGuard.enabled && !await askPin(context, title: 'الرقم السري عشان تعدّل الرصيد')) return;
    if (!mounted) return;
    final name = TextEditingController(text: p?.name ?? '');
    final open = TextEditingController(text: p == null || p.opening == 0 ? '' : money(p.opening).replaceAll(',', ''));
    var kind = p?.kind ?? kPlaceOther;
    final r = await showDialog<bool>(
      context: context,
      builder: (c) => StatefulBuilder(
        builder: (c, set) => AlertDialog(
          title: Text(p == null ? 'مكان جديد' : 'تعديل ${p.name}', style: const TextStyle(fontWeight: FontWeight.w800)),
          content: SingleChildScrollView(
            child: Column(mainAxisSize: MainAxisSize.min, crossAxisAlignment: CrossAxisAlignment.stretch, children: [
              TextField(controller: name, decoration: const InputDecoration(labelText: 'الاسم (مثلاً: فودافون كاش، البنك الأهلي)')),
              const SizedBox(height: 10),
              Wrap(spacing: 6, runSpacing: 6, children: [
                for (final k in const [
                  [kPlaceCash, 'كاش'],
                  [kPlaceBank, 'بنك'],
                  [kPlaceWallet, 'محفظة'],
                  [kPlaceOther, 'تاني'],
                ])
                  ChoiceChip(
                    avatar: Icon(placeIcon(k[0]), size: 16, color: placeColor(k[0])),
                    label: Text(k[1]),
                    selected: kind == k[0],
                    showCheckmark: false,
                    onSelected: (_) => set(() => kind = k[0]),
                  ),
              ]),
              const SizedBox(height: 10),
              TextField(
                controller: open,
                keyboardType: const TextInputType.numberWithOptions(decimal: true, signed: true),
                decoration: const InputDecoration(labelText: 'رصيد البداية', suffixText: 'جنيه'),
              ),
              const SizedBox(height: 6),
              const Text('رصيد البداية = الفلوس اللي كانت في المكان قبل ما تبدأ تسجّل. بعد كده استخدم «إضافة رصيد» و«سحب».',
                  style: TextStyle(color: C.muted, fontSize: 12)),
            ]),
          ),
          actions: [
            TextButton(onPressed: () => Navigator.pop(c, false), child: const Text('إلغاء')),
            FilledButton(onPressed: () => Navigator.pop(c, true), child: const Text('حفظ')),
          ],
        ),
      ),
    );
    if (r != true || name.text.trim().isEmpty) return;
    final raw = open.text.trim();
    final neg = raw.startsWith('-');
    final v = parseMoney(neg ? raw.substring(1) : raw) ?? 0;
    if (p == null) {
      d.places.add(Place(id: newId('pl'), name: name.text.trim(), kind: kind, opening: neg ? -v : v));
    } else {
      p.name = name.text.trim();
      p.kind = kind;
      p.opening = neg ? -v : v;
    }
    await save();
  }

  Future<void> removePlace(Place p) async {
    final used = d.txns.any((t) => t.placeId == p.id || t.toPlaceId == p.id);
    if (used) {
      final ok = await confirmDialog(context, 'المكان ده عليه عمليات',
          'مش هيتمسح عشان الحساب مايتلخبطش — هيتخبى من الاختيارات (رصيده الحالي ${balanceGuard.text(d.balanceOf(p.id))} هيفضل في الإجمالي). تخبيه؟',
          yes: 'خبيه');
      if (!ok) return;
      p.archived = true;
    } else {
      final ok = await confirmDialog(context, 'تمسح «${p.name}»؟', 'مفيش عليه عمليات', yes: 'امسح', danger: true);
      if (!ok) return;
      d.places.remove(p);
    }
    await save();
  }

  Future<void> editPerson({Person? p}) async {
    final name = TextEditingController(text: p?.name ?? '');
    var fam = p?.family ?? true;
    var child = p?.child ?? false;
    final ok = await showDialog<bool>(
      context: context,
      builder: (c) => StatefulBuilder(
        builder: (c, set) => AlertDialog(
          title: Text(p == null ? 'شخص جديد' : 'تعديل', style: const TextStyle(fontWeight: FontWeight.w800)),
          content: Column(mainAxisSize: MainAxisSize.min, children: [
            TextField(controller: name, autofocus: true, decoration: const InputDecoration(labelText: 'الاسم')),
            SwitchListTile(
                contentPadding: EdgeInsets.zero,
                title: const Text('من الأسرة'),
                subtitle: const Text('بيظهر في «لمين؟» وفي تقرير الأسرة', style: TextStyle(fontSize: 12, color: C.muted)),
                value: fam,
                onChanged: (v) => set(() => fam = v)),
            SwitchListTile(contentPadding: EdgeInsets.zero, title: const Text('طفل'), value: child, onChanged: (v) => set(() => child = v)),
          ]),
          actions: [
            TextButton(onPressed: () => Navigator.pop(c, false), child: const Text('إلغاء')),
            FilledButton(onPressed: () => Navigator.pop(c, true), child: const Text('حفظ')),
          ],
        ),
      ),
    );
    final nm = cleanLabel(name.text);
    if (ok != true || nm.isEmpty) return;
    final dup = d.people.any((x) => x != p && sameLabel(x.name, nm));
    if (dup) {
      if (mounted) toast(context, '«$nm» موجود قبل كده في القايمة', bad: true);
      return;
    }
    if (p == null) {
      d.people.add(Person(id: newId('pe'), name: nm, family: fam, child: child));
    } else {
      p.name = nm;
      p.family = fam;
      p.child = child;
    }
    await save();
  }

  Future<void> removePerson(Person p) async {
    if (d.txns.any((t) => t.personId == p.id)) {
      toast(context, 'مينفعش يتمسح — عليه عمليات. تقدر تغيّر اسمه بس', bad: true);
      return;
    }
    final ok = await confirmDialog(context, 'تمسح ${p.name}؟', '', yes: 'امسح', danger: true);
    if (!ok) return;
    d.people.remove(p);
    await save();
  }

  Future<void> manageCategories(String g) async {
    await Navigator.push(
        context,
        MaterialPageRoute(
            builder: (_) => ChoicesScreen(
                  title: 'بنود $g',
                  list: d.categories.putIfAbsent(g, () => []),
                  addTitle: 'بند جديد في «$g»',
                  deleteNote: 'العمليات القديمة هتفضل باسم البند ده.',
                  onRename: (a, b) {
                    for (final t in d.txns) {
                      if (t.group == g && t.category == a) t.category = b;
                    }
                  },
                )));
    await save();
  }

  Future<void> manageList(String title, List<String> list, String addTitle) async {
    await Navigator.push(
        context, MaterialPageRoute(builder: (_) => ChoicesScreen(title: title, list: list, addTitle: addTitle)));
    await save();
  }

  Future<void> backupNow() async {
    await getAppFolder(requestPermissions: true);
    final f = await writeAutoBackup(d);
    try {
      final dir = await getAppFolder(requestPermissions: false);
      final m = File('${dir.path}/$kManualBackupName');
      await m.writeAsString(jsonEncode(backupPayload(d)), flush: true);
      if (!mounted) return;
      final share = await confirmDialog(context, 'اتعملت نسخة', 'اتحفظت في ${m.path}\nتبعتها لنفسك على واتساب كمان؟',
          yes: 'ابعتها', no: 'خلاص');
      if (share) await Share.shareXFiles([XFile(m.path, mimeType: 'application/json')]);
    } catch (e) {
      if (mounted) toast(context, f == null ? 'النسخة ماتعملتش — اسمح بصلاحية الملفات' : 'اتعملت نسخة تلقائية', bad: f == null);
    }
  }

  Future<void> restore() async {
    // v6: النسخة القديمة ممكن تكون من غير رقم سري ← محتاج الرقم الحالي
    if (balanceGuard.enabled && !await askPin(context, title: 'الرقم السري عشان ترجّع نسخة')) return;
    await getAppFolder(requestPermissions: true);
    final list = await listBackups();
    if (!mounted) return;
    if (list.isEmpty) {
      toast(context, 'مفيش نسخ لقيناها', bad: true);
      return;
    }
    final pick = await showModalBottomSheet<FoundFile>(
      context: context,
      isScrollControlled: true,
      builder: (c) => SafeArea(
        child: Padding(
          padding: const EdgeInsets.all(16),
          child: Column(mainAxisSize: MainAxisSize.min, crossAxisAlignment: CrossAxisAlignment.stretch, children: [
            const Text('اختار النسخة', style: TextStyle(fontSize: 18, fontWeight: FontWeight.w800)),
            Flexible(
              child: ListView(shrinkWrap: true, children: [
                for (final b in list)
                  ListTile(leading: const Icon(Icons.backup_rounded, color: C.emerald), title: Text(b.label), onTap: () => Navigator.pop(c, b)),
              ]),
            ),
          ]),
        ),
      ),
    );
    if (pick == null || !mounted) return;
    final ok = await confirmDialog(context, 'ترجّع النسخة دي؟',
        '${pick.label}\n\nالبيانات الحالية هتتحفظ الأول في نسخة «قبل الاسترجاع».',
        yes: 'رجّعها', danger: true);
    if (!ok) return;
    await writeSafetyBackup(d);
    final nd = MoneyData.fromJson(pick.json);
    if (nd.role.isEmpty) nd.role = d.role;
    if (!mounted) return;
    Navigator.pop(context);
    await widget.shell.widget.onReplace(nd);
  }

  @override
  Widget build(BuildContext context) {
    return Scaffold(
      appBar: AppBar(title: const Text('الإعدادات')),
      body: ListView(padding: const EdgeInsets.fromLTRB(16, 4, 16, 40), children: [
        SectionTitle('الأماكن (الأرصدة)',
            trailing: TextButton.icon(onPressed: () => editPlace(), icon: const Icon(Icons.add_rounded), label: const Text('مكان'))),
        for (final p in d.places)
          ListTile(
            leading: Icon(placeIcon(p.kind), color: p.archived ? C.muted : placeColor(p.kind)),
            title: Text(p.name + (p.archived ? ' (مخفي)' : ''), style: const TextStyle(fontWeight: FontWeight.w700)),
            subtitle: Text('الرصيد ${balanceGuard.text(d.balanceOf(p.id))} • البداية ${balanceGuard.text(p.opening)}', style: const TextStyle(color: C.muted, fontSize: 12)),
            onTap: () => editPlace(p: p),
            trailing: p.archived
                ? TextButton(
                    onPressed: () async {
                      p.archived = false;
                      await save();
                    },
                    child: const Text('رجّعه'))
                : IconButton(icon: const Icon(Icons.delete_outline_rounded), onPressed: () => removePlace(p)),
          ),
        OutlinedButton.icon(
          onPressed: () async {
            if (balanceGuard.enabled && !await askPin(context, title: 'الرقم السري عشان تشوف الأرصدة')) return;
            if (!context.mounted) return;
            final ok = await Navigator.push<bool>(context, MaterialPageRoute(builder: (_) => StartBalancesScreen(data: d)));
            if (ok == true) await save();
          },
          icon: const Icon(Icons.edit_note_rounded),
          label: const Text('اكتب رصيد البداية لكل الأماكن مرة واحدة'),
        ),
        SectionTitle('الأسرة والناس',
            trailing: TextButton.icon(onPressed: () => editPerson(), icon: const Icon(Icons.add_rounded), label: const Text('شخص'))),
        if (d.people.isEmpty) const Text('ضيف الأطفال وأفراد الأسرة عشان تعرف صرف كل واحد', style: TextStyle(color: C.muted)),
        for (final p in d.people)
          ListTile(
            leading: Icon(p.child ? Icons.child_care_rounded : (p.family ? Icons.family_restroom_rounded : Icons.person_outline_rounded),
                color: p.child ? C.gold : C.emerald),
            title: Text(p.name),
            subtitle: Text(p.family ? (p.child ? 'طفل' : 'من الأسرة') : 'مش من الأسرة (سلف)', style: const TextStyle(color: C.muted, fontSize: 12)),
            onTap: () => editPerson(p: p),
            trailing: IconButton(icon: const Icon(Icons.delete_outline_rounded), onPressed: () => removePerson(p)),
          ),
        const SectionTitle('بنود المصروفات'),
        for (final g in kGroups)
          ListTile(
            leading: const Icon(Icons.category_rounded, color: C.gold),
            title: Text('بنود $g'),
            subtitle: Text((d.categories[g] ?? []).join('، '), maxLines: 1, overflow: TextOverflow.ellipsis, style: const TextStyle(color: C.muted, fontSize: 12)),
            onTap: () => manageCategories(g),
          ),
        const SectionTitle('الاختيارات المحفوظة'),
        const Text('أي حاجة بتكتبها جديدة وانت بتسجل بتتحفظ هنا لوحدها — تقدر تعدلها أو تمسحها.',
            style: TextStyle(color: C.muted, fontSize: 12)),
        ListTile(
          leading: const Icon(Icons.south_west_rounded, color: C.emerald),
          title: const Text('الفلوس جاية منين (إضافة رصيد)'),
          subtitle: Text(d.sources.isEmpty ? 'لسه مفيش' : d.sources.join('، '),
              maxLines: 1, overflow: TextOverflow.ellipsis, style: const TextStyle(color: C.muted, fontSize: 12)),
          onTap: () => manageList('الفلوس جاية منين', d.sources, 'مصدر جديد'),
        ),
        ListTile(
          leading: const Icon(Icons.outbox_rounded, color: C.red),
          title: const Text('أسباب السحب'),
          subtitle: Text(d.reasons.isEmpty ? 'لسه مفيش' : d.reasons.join('، '),
              maxLines: 1, overflow: TextOverflow.ellipsis, style: const TextStyle(color: C.muted, fontSize: 12)),
          onTap: () => manageList('أسباب السحب', d.reasons, 'سبب جديد'),
        ),
        ListTile(
          leading: const Icon(Icons.shopping_basket_rounded, color: C.emerald),
          title: const Text('الأصناف (تفاصيل الصرف)'),
          subtitle: Text(d.itemNames.isEmpty ? 'لسه مفيش' : d.itemNames.join('، '),
              maxLines: 1, overflow: TextOverflow.ellipsis, style: const TextStyle(color: C.muted, fontSize: 12)),
          onTap: () => manageList('الأصناف', d.itemNames, 'صنف جديد'),
        ),
        ListTile(
          leading: const Icon(Icons.receipt_long_rounded, color: C.gold),
          title: const Text('أسماء الفواتير'),
          subtitle: Text(d.billNames.isEmpty ? 'لسه مفيش' : d.billNames.join('، '),
              maxLines: 1, overflow: TextOverflow.ellipsis, style: const TextStyle(color: C.muted, fontSize: 12)),
          onTap: () => manageList('أسماء الفواتير', d.billNames, 'اسم فاتورة جديد'),
        ),
        SectionTitle('المزامنة مع ${d.otherName}'),
        const Text('«تحديث» بياخد آخر نسخة من التليفون التاني من فولدر الاستلام. '
            '«ابعت نسختي» بتبعت عملياتك وأرصدتك عشان التليفون التاني يقدر يتفرج عليها.',
            style: TextStyle(color: C.muted, fontSize: 12)),
        const SizedBox(height: 8),
        FilledButton.icon(
          style: FilledButton.styleFrom(padding: const EdgeInsets.symmetric(vertical: 13)),
          onPressed: () async {
            await widget.shell.syncNow();
            if (mounted) setState(() {});
          },
          icon: const Icon(Icons.sync_rounded),
          label: const Text('تحديث', style: TextStyle(fontWeight: FontWeight.w800)),
        ),
        const SizedBox(height: 8),
        OutlinedButton.icon(
          style: OutlinedButton.styleFrom(padding: const EdgeInsets.symmetric(vertical: 13)),
          onPressed: widget.shell.sendCopy,
          icon: const Icon(Icons.ios_share_rounded),
          label: Text('ابعت نسختي لـ ${d.otherName}', textAlign: TextAlign.center, softWrap: true,
              style: const TextStyle(fontWeight: FontWeight.w700)),
        ),
        const SizedBox(height: 8),
        OutlinedButton.icon(
          style: OutlinedButton.styleFrom(
              padding: const EdgeInsets.symmetric(vertical: 13), side: BorderSide(color: C.blue.withValues(alpha: 0.7))),
          onPressed: () async {
            await widget.shell.openForm(tToPhone);
            if (mounted) setState(() {});
          },
          icon: const Icon(Icons.send_to_mobile_rounded, color: C.blue),
          label: Text('حوّل فلوس لـ ${d.otherName}', textAlign: TextAlign.center, softWrap: true,
              style: const TextStyle(fontWeight: FontWeight.w800)),
        ),
        const SizedBox(height: 8),
        OutlinedButton.icon(
          style: OutlinedButton.styleFrom(padding: const EdgeInsets.symmetric(vertical: 12)),
          onPressed: () async {
            await widget.shell.receiveTransfer();
            if (mounted) setState(() {});
          },
          icon: const Icon(Icons.install_mobile_rounded, color: C.emerald),
          label: Text('استلم تحويل من ${d.otherName}', textAlign: TextAlign.center, softWrap: true),
        ),
        const SectionTitle('القوايم بين التليفونين'),
        const Text('ابعت الأسرة والبنود والفواتير والأماكن لتليفون تاني بدل ما تكتبهم من جديد. '
            'من غير أي فلوس: لا أرصدة ولا عمليات ولا سلف.',
            style: TextStyle(color: C.muted, fontSize: 12)),
        const SizedBox(height: 8),
        FilledButton.tonalIcon(
          onPressed: () => sendListsFile(context, d),
          icon: const Icon(Icons.ios_share_rounded),
          label: const Text('ابعت القوايم لتليفون تاني'),
        ),
        const SizedBox(height: 8),
        OutlinedButton.icon(
          onPressed: () async {
            final changed = await receiveListsFlow(context, d);
            if (changed) await save();
          },
          icon: const Icon(Icons.playlist_add_rounded),
          label: const Text('استلم القوايم من تليفون تاني'),
        ),
        const SectionTitle('التنبيهات'),
        SwitchListTile(
          title: const Text('نبّهني بمواعيد الدفع', style: TextStyle(fontWeight: FontWeight.w700)),
          subtitle: const Text('الفواتير (بتاعتي وبتاعة الأمانات) والأقساط والجمعيات: يوم قبلها بالليل ويومها الصبح • '
              'المتكرر يوم ميعاده • والميزانية لما تعدّي 80% و100%. ممكن تتأخر شوية (Android بيوفّر البطارية).',
              style: TextStyle(color: C.muted, fontSize: 12)),
          value: d.remindersOn,
          onChanged: (v) async {
            if (v) {
              final ok = await Notifier.requestPermission();
              if (!ok) {
                if (mounted) toast(context, 'لازم تسمح بالإشعارات للتطبيق من إعدادات الموبايل', bad: true);
                return;
              }
            }
            d.remindersOn = v;
            await save();
            await Notifier.reschedule(d);
            if (mounted) toast(context, v ? 'اتجدول ${d.reminderPlan(DateTime.now()).length} تنبيه' : 'التنبيهات اتقفلت');
          },
        ),
        ListTile(
          leading: const Icon(Icons.install_mobile_rounded, color: C.emerald),
          title: const Text('التحويلات اللي جاية تدخل فين؟'),
          subtitle: Text(d.placeById(d.transferInPlaceId) == null ? 'اسألني كل مرة' : d.placeName(d.transferInPlaceId),
              style: const TextStyle(color: C.muted)),
          onTap: () async {
            final r = await showModalBottomSheet<String>(
              context: context,
              builder: (c) => SafeArea(
                child: Column(mainAxisSize: MainAxisSize.min, children: [
                  ListTile(title: const Text('اسألني كل مرة'), onTap: () => Navigator.pop(c, '')),
                  for (final p in d.activePlaces) ListTile(leading: Icon(placeIcon(p.kind)), title: Text(p.name), onTap: () => Navigator.pop(c, p.id)),
                ]),
              ),
            );
            if (r == null) return;
            d.transferInPlaceId = r;
            await save();
          },
        ),
        if (d.trIgnored.isNotEmpty)
          ListTile(
            leading: const Icon(Icons.restore_rounded, color: C.muted),
            title: Text('رجّع التحويلات اللي اتجاهلت (${d.trIgnored.length})'),
            onTap: () async {
              d.trIgnored.clear();
              await save();
            },
          ),
        const ListTile(
          leading: Icon(Icons.touch_app_rounded, color: C.gold),
          title: Text('اختصار سريع من أيقونة التطبيق'),
          subtitle: Text('دوس مطوّل على أيقونة A2R Money: «مصروف» أو «🎤 قول المصروف» — وتقدر تسحب الاختصار على الشاشة الرئيسية.',
              style: TextStyle(color: C.muted, fontSize: 12)),
        ),
        const SectionTitle('التليفون ده'),
        ListTile(
          leading: const Icon(Icons.badge_rounded, color: C.emerald),
          title: const Text('اسم التليفون'),
          subtitle: Text(d.phoneName, style: const TextStyle(color: C.muted)),
          onTap: () async {
            final n = await askText(context, 'اسم التليفون', initial: d.phoneName);
            if (n == null) return;
            d.phoneName = n;
            await save();
          },
        ),
        ListTile(
          leading: const Icon(Icons.folder_special_rounded, color: C.gold),
          title: const Text('فولدر الاستلام (للتحديث)'),
          subtitle: Text(d.syncFolder.isEmpty ? 'لسه ماتحددش — هيتسأل أول مرة تدوس «تحديث»' : d.syncFolder,
              style: const TextStyle(color: C.muted, fontSize: 12)),
          onTap: () async {
            await widget.shell.chooseSyncFolder();
            if (mounted) setState(() {});
          },
        ),
        const SectionTitle('إخفاء الأرصدة'),
        SwitchListTile(
          secondary: const Icon(Icons.lock_rounded, color: C.gold),
          title: const Text('إخفاء الأرصدة برقم سري'),
          subtitle: const Text('الأرصدة تبان «••••••» — دوس على رصيد أي مكان واكتب الرقم السري: المكان ده بس يبان هو وعملياته ويفضل باين لحد ما تقفل البرنامج (أو تدوس عليه تخبّيه)',
              style: TextStyle(color: C.muted, fontSize: 12)),
          value: d.hasPin,
          onChanged: togglePin,
        ),
        if (d.hasPin) ...[
          ListTile(
            leading: const Icon(Icons.password_rounded, color: C.emerald),
            title: const Text('غيّر الرقم السري'),
            onTap: changePin,
          ),
          ListTile(
            leading: const Icon(Icons.help_outline_rounded, color: C.muted),
            title: const Text('نسيت الرقم السري؟'),
            onTap: forgotPin,
          ),
        ],
        const SectionTitle('النسخ الاحتياطي'),
        const Text('نسخة تلقائية كل يوم في «A2R Money/Backups» (آخر ١٤ يوم).', style: TextStyle(color: C.muted, fontSize: 12)),
        const SizedBox(height: 8),
        FilledButton.tonalIcon(onPressed: backupNow, icon: const Icon(Icons.save_rounded), label: const Text('اعمل نسخة دلوقتي')),
        const SizedBox(height: 8),
        OutlinedButton.icon(onPressed: restore, icon: const Icon(Icons.restore_rounded), label: const Text('رجّع نسخة')),
        const SizedBox(height: 24),
        const Center(child: BrandHeader(small: true)),
        const SizedBox(height: 4),
        const Center(child: Text('الإصدار $kAppVersion', style: TextStyle(color: C.muted, fontSize: 12))),
      ]),
    );
  }
}

/// قايمة اختيارات (بنود / مصادر الفلوس / أسباب السحب / أسماء الفواتير): إضافة، تعديل، مسح، ترتيب — من غير تكرار
class ChoicesScreen extends StatefulWidget {
  final String title;
  final List<String> list;
  final String addTitle;
  final String deleteNote;
  final void Function(String oldName, String newName)? onRename;
  const ChoicesScreen({
    super.key,
    required this.title,
    required this.list,
    this.addTitle = 'اختيار جديد',
    this.deleteNote = 'العمليات القديمة هتفضل زي ما هي.',
    this.onRename,
  });
  @override
  State<ChoicesScreen> createState() => _ChoicesScreenState();
}

class _ChoicesScreenState extends State<ChoicesScreen> {
  List<String> get list => widget.list;

  bool _taken(String n, {String? except}) =>
      list.any((x) => x != except && sameLabel(x, n));

  @override
  Widget build(BuildContext context) {
    return Scaffold(
      appBar: AppBar(title: Text(widget.title)),
      floatingActionButton: FloatingActionButton(
        onPressed: () async {
          final n = await askText(context, widget.addTitle);
          if (n == null) return;
          if (_taken(n)) {
            if (context.mounted) toast(context, '«${cleanLabel(n)}» موجود قبل كده');
            return;
          }
          setState(() => addChoice(list, n));
        },
        child: const Icon(Icons.add_rounded),
      ),
      body: list.isEmpty
          ? const Center(
              child: Padding(
              padding: EdgeInsets.all(24),
              child: Text('لسه مفيش — أول ما تكتب حاجة جديدة في التسجيل هتتحفظ هنا لوحدها',
                  textAlign: TextAlign.center, style: TextStyle(color: C.muted)),
            ))
          : ReorderableListView(
              padding: const EdgeInsets.fromLTRB(16, 6, 16, 90),
              onReorderItem: (a, b) => setState(() => list.insert(b, list.removeAt(a))),
              children: [
                for (final c in list)
                  ListTile(
                    key: ValueKey(c),
                    title: Text(c),
                    leading: IconButton(
                      tooltip: 'تعديل',
                      icon: const Icon(Icons.edit_rounded, size: 20),
                      onPressed: () async {
                        final n0 = await askText(context, 'تغيير الاسم', initial: c);
                        if (n0 == null) return;
                        final n = cleanLabel(n0);
                        if (n.isEmpty || n == c) return;
                        if (_taken(n, except: c)) {
                          if (context.mounted) toast(context, '«$n» موجود قبل كده');
                          return;
                        }
                        setState(() {
                          list[list.indexOf(c)] = n;
                          widget.onRename?.call(c, n);
                        });
                      },
                    ),
                    trailing: IconButton(
                      tooltip: 'مسح',
                      icon: const Icon(Icons.delete_outline_rounded),
                      onPressed: () async {
                        final ok = await confirmDialog(context, 'تمسح «$c»؟', widget.deleteNote, yes: 'امسح', danger: true);
                        if (ok) setState(() => list.remove(c));
                      },
                    ),
                  ),
              ],
            ),
    );
  }
}

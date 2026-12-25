/**
 * DSPダッシュボード用 GA4 + Search Console 自動取得スクリプト（Google Apps Script）
 * ------------------------------------------------------------------
 * 役割：GA4とサーチコンソール(GSC)のデータを定期取得し、ダッシュボードが読める
 *       JSON を生成します。出力は (1) ウェブアプリのURL（☁️最新を取得で読む）と
 *       (2) Googleドライブのファイル（📥 JSON読み込みで読む）の両方に対応。
 *
 * 【2026-09 追加】月次定例レポート用の集計（ga4[サイト].report）
 *   ・年月×チャネルのセッション数（P5 チャネル別セッション数推移）
 *   ・月別のコラム／事例ページのパフォーマンス（P8/P9 上位10位）
 *   ・月別のランディングページ×参照元/メディア（P6）
 *   追加部分はファイル末尾の「▼▼▼ 月次定例レポート用の追加」にまとめています。
 *
 * 【2026-10 追加】訪問企業データ（ga4[サイト].docodoco）
 *   ・どこどこJP（BtoB2設定）の組織名・業種大分類・売上高 ＋ uSonarの社名・法人番号・資本金
 *   ・企業×閲覧日×閲覧ページ（visits）と、業種×年月（industryMonthly）
 *   追加部分はファイル末尾の「▼▼▼ 訪問企業データの追加」にまとめています。
 *
 * 【2026-11 追加】エンゲージメント（ga4[サイト].engagement）
 *   ・直帰率・エンゲージメント率・エンゲージメント時間・閲覧ページ数（サイト全体／チャネル別の月次）
 *   ・DSP広告（SCH・IS）の流入の月次・LP別の月次 … DSPの判定項目「LPの直帰率の低下」「LPの滞在時間の延長」用
 *   ・デバイス別（PC＝desktop／SP＝mobile）の月次（サイト全体・DSP流入）… PCとSPの予算配分の見直しの効果を見る用
 *   追加部分はファイル末尾の「▼▼▼ エンゲージメントの追加」にまとめています。
 *   ※「エンゲージメント」「直帰率」は GA4 の指標で、Search Console（GSC）にはありません。
 *   既存の出力項目（daily/channels/sources/aiMonthly/seoMonthly/report/docodoco/gsc）は変更していません。
 *
 * 事前準備（詳細は手順書 AppsScript_setup_guide.md 参照）：
 *   1) GA4プロパティとGSCサイトに閲覧権限のあるGoogleアカウントで作成
 *   2) 拡張サービス「Analytics Data API」をON（サービス名: AnalyticsData）
 *   3) appsscript.json に GSC 用スコープを追加（手順書参照）
 *   4) 下の CONFIG を自社の値に書き換え
 *   5) run_buildJson を一度手動実行して認証 → トリガーで定期実行
 */

// ============ CONFIG（ここだけ書き換え） ============
var CONFIG = {
  // GA4：サイト識別子 → GA4プロパティID（数字のみ）。サイト識別子はドメインを推奨（ダッシュボードが事業名に自動変換）
  ga4Properties: {
    'uniform.onward-cd.co.jp':  '456801598',   // UN
    'school.onward-cd.co.jp':   '456543598',   // SCH
    'medical.onward-cd.co.jp':  '434136175',   // MED
    'solution.onward-cd.co.jp': '444043577',   // IS
    'onward-cd.co.jp':          '534387764'    // コーポレート
  },
  // GSC：登録プロパティのURL（末尾スラッシュ含む形 or sc-domain: 形式）
  gscSites: [
    'https://uniform.onward-cd.co.jp/',
    'https://school.onward-cd.co.jp/',
    'https://medical.onward-cd.co.jp/',
    'https://solution.onward-cd.co.jp/',
    'https://onward-cd.co.jp/'
  ],
  lookbackDays: 800,                // GA4の取得期間（日数）。配信前（2025/05〜）との比較のため長め
  gscLookbackDays: 480,             // GSCの取得期間（日数）。GSC自体の保存は約16か月（それ以前は返らない）
  queryMonthlyRowLimit: 500,        // 月別クエリ（指名検索の月次推移用）の取得件数／月
  ga4ConversionMetric: 'keyEvents', // 新しいGA4は 'keyEvents'。0件なら 'conversions' に変更
  brandRegex: /(オンワード|onward|raffiria|ラフィーリア|インサイトセールス|insight)/i, // 指名(ブランド)判定
  // 外部AIアシスタント（ChatGPT/Perplexity等）からの流入判定に使う参照元ホスト
  aiSourceRegex: /(chatgpt\.com|chat\.openai\.com|openai\.com|perplexity\.ai|gemini\.google\.com|bard\.google\.com|copilot\.microsoft\.com|bing\.com\/chat|you\.com|claude\.ai|poe\.com|phind\.com)/i,
  driveFileName: 'dsp_dashboard_auto.json', // ドライブ保存名（📥用）
  driveFolderId: ''                 // 空ならマイドライブ直下。特定フォルダに置くならフォルダIDを指定
};
// ===================================================

function isoDaysAgo(n){ var d=new Date(); d.setDate(d.getDate()-n); return Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy-MM-dd'); }
function isoToday(){ return Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd'); }

/** メイン：JSONを組み立ててドライブへ保存（トリガーはこれを呼ぶ） */
function run_buildJson(){
  var payload = buildPayload();
  saveToDrive_(JSON.stringify(payload));
  Logger.log('生成完了: GA4 %s サイト / GSC %s サイト',
    Object.keys(payload.ga4).length, Object.keys(payload.gsc).length);
  return payload;
}

/** ウェブアプリ：デプロイ後のURLに GET すると JSON を返す（☁️最新を取得 用） */
function doGet(e){
  var payload = buildPayload();
  return ContentService.createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function buildPayload(){
  var out = { type:'auto', generated: new Date().toISOString(), ga4:{}, gsc:{} };
  var start = isoDaysAgo(CONFIG.lookbackDays), end = isoToday();
  var gscStart = isoDaysAgo(CONFIG.gscLookbackDays);
  // GA4
  for (var site in CONFIG.ga4Properties){
    try { out.ga4[site] = fetchGa4_(CONFIG.ga4Properties[site], start, end); }
    catch(err){ Logger.log('GA4失敗 %s: %s', site, err); }
  }
  // GSC
  for (var i=0;i<CONFIG.gscSites.length;i++){
    var url = CONFIG.gscSites[i];
    try {
      var key = url.replace(/^https?:\/\//,'').replace(/^sc-domain:/,'').replace(/\/$/,'');
      out.gsc[key] = fetchGsc_(url, gscStart, end);
    } catch(err){ Logger.log('GSC失敗 %s: %s', url, err); }
  }
  return out;
}

/** GA4：Analytics Data API（拡張サービス AnalyticsData） */
function fetchGa4_(propertyId, start, end){
  var cvMetric = CONFIG.ga4ConversionMetric;
  // 日次 sessions / users
  var rDaily = AnalyticsData.Properties.runReport({
    dateRanges:[{startDate:start, endDate:end}],
    dimensions:[{name:'date'}],
    metrics:[{name:'sessions'},{name:'totalUsers'}],
    orderBys:[{dimension:{dimensionName:'date'}}],
    limit: 1000
  }, 'properties/'+propertyId);
  var daily = (rDaily.rows||[]).map(function(row){
    var d = row.dimensionValues[0].value; // yyyymmdd
    return { date: d.slice(0,4)+'-'+d.slice(4,6)+'-'+d.slice(6,8),
             sessions:+row.metricValues[0].value, users:+row.metricValues[1].value };
  });
  // 合計 sessions / users / conversions
  var rTot = AnalyticsData.Properties.runReport({
    dateRanges:[{startDate:start, endDate:end}],
    metrics:[{name:'sessions'},{name:'totalUsers'},{name:cvMetric}]
  }, 'properties/'+propertyId);
  var tv = (rTot.rows&&rTot.rows[0]) ? rTot.rows[0].metricValues : [{value:0},{value:0},{value:0}];
  var totals = { sessions:+tv[0].value, users:+tv[1].value, conversions:+tv[2].value };
  // チャネル別 sessions / conversions
  var rCh = AnalyticsData.Properties.runReport({
    dateRanges:[{startDate:start, endDate:end}],
    dimensions:[{name:'sessionDefaultChannelGroup'}],
    metrics:[{name:'sessions'},{name:cvMetric}],
    orderBys:[{metric:{metricName:'sessions'}, desc:true}],
    limit: 20
  }, 'properties/'+propertyId);
  var channels = (rCh.rows||[]).map(function(row){
    return { name: row.dimensionValues[0].value,
             sessions:+row.metricValues[0].value, conversions:+row.metricValues[1].value };
  });
  // 参照元別 sessions（AI流入=外部AIアシスタントの判定に使用）
  var sources = [];
  try {
    var rSrc = AnalyticsData.Properties.runReport({
      dateRanges:[{startDate:start, endDate:end}],
      dimensions:[{name:'sessionSource'}],
      metrics:[{name:'sessions'},{name:cvMetric}],
      orderBys:[{metric:{metricName:'sessions'}, desc:true}],
      limit: 300
    }, 'properties/'+propertyId);
    sources = (rSrc.rows||[]).map(function(row){
      var nm = row.dimensionValues[0].value;
      return { name:nm, sessions:+row.metricValues[0].value, conversions:+row.metricValues[1].value,
               ai: CONFIG.aiSourceRegex.test(nm) };
    });
  } catch(err){ Logger.log('GA4 sources失敗 %s: %s', propertyId, err); }
  // 外部AI流入の月次（yearMonth × 参照元、AIホストのみ）
  var aiMonthly = [];
  try {
    var rAiM = AnalyticsData.Properties.runReport({
      dateRanges:[{startDate:start, endDate:end}],
      dimensions:[{name:'yearMonth'},{name:'sessionSource'}],
      metrics:[{name:'sessions'},{name:cvMetric}],
      dimensionFilter:{ filter:{ fieldName:'sessionSource',
        stringFilter:{ matchType:'PARTIAL_REGEXP',
          value:'chatgpt|openai|perplexity|gemini|bard|copilot|bing\\.com/chat|you\\.com|claude\\.ai|poe\\.com|phind' } } },
      limit: 2000
    }, 'properties/'+propertyId);
    var aiMap = {};
    (rAiM.rows||[]).forEach(function(row){
      var ym = row.dimensionValues[0].value; // yyyymm
      var key = ym.slice(0,4)+'/'+ym.slice(4,6);
      aiMap[key] = aiMap[key] || { ym:key, sessions:0, conversions:0 };
      aiMap[key].sessions += +row.metricValues[0].value;
      aiMap[key].conversions += +row.metricValues[1].value;
    });
    aiMonthly = Object.keys(aiMap).sort().map(function(k){ return aiMap[k]; });
  } catch(err){ Logger.log('GA4 aiMonthly失敗 %s: %s', propertyId, err); }
  // 検索エンジン流入(Organic Search)の月次
  var seoMonthly = [];
  try {
    var rSeoM = AnalyticsData.Properties.runReport({
      dateRanges:[{startDate:start, endDate:end}],
      dimensions:[{name:'yearMonth'},{name:'sessionDefaultChannelGroup'}],
      metrics:[{name:'sessions'}],
      limit: 2000
    }, 'properties/'+propertyId);
    var seoMap = {};
    (rSeoM.rows||[]).forEach(function(row){
      var ym = row.dimensionValues[0].value, ch = row.dimensionValues[1].value;
      if (ch !== 'Organic Search') return;
      var key = ym.slice(0,4)+'/'+ym.slice(4,6);
      seoMap[key] = (seoMap[key]||0) + (+row.metricValues[0].value);
    });
    seoMonthly = Object.keys(seoMap).sort().map(function(k){ return { ym:k, sessions:seoMap[k] }; });
  } catch(err){ Logger.log('GA4 seoMonthly失敗 %s: %s', propertyId, err); }
  // 【追加】月次定例レポート用
  var report = null;
  try { report = fetchMonthlyReport_(propertyId, start, end); }
  catch(err){ Logger.log('GA4 report失敗 %s: %s', propertyId, err); }
  // 【追加 2026-10】訪問企業データ（どこどこJP＋uSonar）
  var docodoco = null;
  try { docodoco = fetchDocodoco_(propertyId, end); }
  catch(err){ Logger.log('GA4 docodoco失敗 %s: %s', propertyId, err); docodoco = { error: String(err) }; }
  // 【追加 2026-11】エンゲージメント（直帰率・エンゲージメント率など）
  var engagement = null;
  try { engagement = fetchEngagement_(propertyId, start, end); }
  catch(err){ Logger.log('GA4 engagement失敗 %s: %s', propertyId, err); engagement = { error: String(err) }; }
  return { period: start+'〜'+end, totals: totals, daily: daily, channels: channels,
           sources: sources, aiMonthly: aiMonthly, seoMonthly: seoMonthly, report: report,
           docodoco: docodoco, engagement: engagement };
}

/** GSC：Search Console API（UrlFetch + OAuthトークン） */
function fetchGsc_(siteUrl, start, end){
  var base = 'https://www.googleapis.com/webmasters/v3/sites/'+encodeURIComponent(siteUrl)+'/searchAnalytics/query';
  function q(body){
    var res = UrlFetchApp.fetch(base, {
      method:'post', contentType:'application/json',
      headers:{ Authorization:'Bearer '+ScriptApp.getOAuthToken() },
      payload: JSON.stringify(body), muteHttpExceptions:true
    });
    var code = res.getResponseCode();
    if (code!==200) throw new Error('GSC '+code+': '+res.getContentText().slice(0,200));
    return JSON.parse(res.getContentText()).rows || [];
  }
  var daily = q({startDate:start, endDate:end, dimensions:['date'], rowLimit:1000}).map(function(r){
    return { date:r.keys[0], clk:r.clicks, imp:r.impressions, ctr:r.ctr, pos:r.position };
  });
  var queries = q({startDate:start, endDate:end, dimensions:['query'], rowLimit:1000}).map(function(r){
    return { q:r.keys[0], clk:r.clicks, imp:r.impressions, ctr:r.ctr, pos:r.position,
             brand: CONFIG.brandRegex.test(r.keys[0]) };
  });
  var pages = q({startDate:start, endDate:end, dimensions:['page'], rowLimit:100}).map(function(r){
    return { page:r.keys[0], clk:r.clicks, imp:r.impressions, ctr:r.ctr, pos:r.position };
  });
  var device = q({startDate:start, endDate:end, dimensions:['device'], rowLimit:10}).map(function(r){
    return { name:r.keys[0], clk:r.clicks, imp:r.impressions, ctr:r.ctr };
  });
  // 月別の上位クエリ（指名検索の月次推移用）。ダッシュボード側で月単位に蓄積するため、GSCの保存期間を過ぎても消えない
  var queryMonthly = [];
  try {
    monthList_(start, end).forEach(function(m){
      var rows = q({startDate:m.start, endDate:m.end, dimensions:['query'], rowLimit:CONFIG.queryMonthlyRowLimit});
      queryMonthly.push({ ym:m.ym, start:m.start, end:m.end, complete:m.complete,
        queries: rows.map(function(r){ return { q:r.keys[0], clk:r.clicks, imp:r.impressions }; }) });
    });
  } catch(err){ Logger.log('GSC queryMonthly失敗 %s: %s', siteUrl, err); }
  function agg(arr){ return { imp:arr.reduce(function(s,x){return s+x.imp;},0),
                              clk:arr.reduce(function(s,x){return s+x.clk;},0), n:arr.length }; }
  var brand = agg(queries.filter(function(x){return x.brand;}));
  var generic = agg(queries.filter(function(x){return !x.brand;}));
  var siteKey = siteUrl.replace(/^https?:\/\//,'').replace(/^sc-domain:/,'').replace(/\/$/,'');
  return { site:siteKey, period:start+'〜'+end, daily:daily,
           queries:queries.slice(0,300), pages:pages.slice(0,40),
           device:device, brand:brand, generic:generic, queryMonthly:queryMonthly };
}

/** start〜end を暦月に区切る（yyyy-MM-dd）。当月など途中の月は complete:false */
function monthList_(start, end){
  var out = [], s = new Date(start+'T00:00:00'), e = new Date(end+'T00:00:00');
  var cur = new Date(s.getFullYear(), s.getMonth(), 1);
  while (cur <= e){
    var mStart = cur < s ? s : cur;
    var last = new Date(cur.getFullYear(), cur.getMonth()+1, 0);
    var mEnd = last > e ? e : last;
    var f = function(d){ return Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy-MM-dd'); };
    out.push({ ym: Utilities.formatDate(cur, 'Asia/Tokyo', 'yyyy/MM'), start:f(mStart), end:f(mEnd),
               complete: mStart.getDate()===1 && mEnd.getTime()===last.getTime() });
    cur = new Date(cur.getFullYear(), cur.getMonth()+1, 1);
  }
  return out;
}

/** ドライブ保存（📥 JSON読み込み 用の共有ファイル） */
function saveToDrive_(text){
  var name = CONFIG.driveFileName;
  var folder = CONFIG.driveFolderId ? DriveApp.getFolderById(CONFIG.driveFolderId) : DriveApp.getRootFolder();
  var it = folder.getFilesByName(name);
  if (it.hasNext()) { it.next().setContent(text); }
  else { folder.createFile(name, text, MimeType.PLAIN_TEXT); }
}

/** 定期実行トリガーを作成（例：毎日午前6時） */
function setupDailyTrigger(){
  ScriptApp.getProjectTriggers().forEach(function(t){
    if (t.getHandlerFunction()==='run_buildJson') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('run_buildJson').timeBased().everyDays(1).atHour(6).create();
  Logger.log('毎日6時のトリガーを作成しました');
}

// ===================================================================
//  ▼▼▼ 月次定例レポート用の追加（2026-09 追加） ▼▼▼
//  出力：payload.ga4[サイト].report = {
//    channelMonthly: [{ym:'2026/08', ch:'Organic Search', sessions:123}, ...]   … P5 チャネル別セッション数推移
//    months: [{ym, start, end, complete,
//              pages:[{path,title,views,sessions,viewsPerSession,users,activeUsers,engagementSec,scrollUsers}],  … P8/P9 上位10位
//              landing:[{page,sourceMedium(=ユーザーの最初の参照元/メディア),sessions,activeUsers,newUsers,engagementSec}], landingTotal:{...}（当月の全体合計）}]   … P6・月間セッション数
//  }
// ===================================================================
var REPORT_CONFIG = {
  monthsBack: 3,                 // ページ別・ランディングページ別を取る月数（当月を含まない完了月の数）
  pagePathRegex: 'column|case',  // コラム・事例ページの判定（ページパスに含む文字）
  pageLimit: 300,                // 1か月あたりのページ行数の上限
  landingLimit: 30               // 1か月あたりのランディングページ×参照元の行数
};

function fetchMonthlyReport_(propertyId, start, end){
  var prop = 'properties/'+propertyId;
  var out = { channelMonthly: [], months: [] };
  // (1) 年月 × チャネル
  var rCh = AnalyticsData.Properties.runReport({
    dateRanges:[{startDate:start, endDate:end}],
    dimensions:[{name:'yearMonth'},{name:'sessionDefaultChannelGroup'}],
    metrics:[{name:'sessions'}],
    limit: 5000
  }, prop);
  out.channelMonthly = (rCh.rows||[]).map(function(row){
    var ym = row.dimensionValues[0].value;
    return { ym: ym.slice(0,4)+'/'+ym.slice(4,6), ch: row.dimensionValues[1].value, sessions: +row.metricValues[0].value };
  });
  // (2) 月ごとのページ別・ランディングページ別
  var now = new Date();
  var mStart = new Date(now.getFullYear(), now.getMonth()-REPORT_CONFIG.monthsBack, 1);
  var list = monthList_(Utilities.formatDate(mStart,'Asia/Tokyo','yyyy-MM-dd'), end);
  var pathFilter = { filter:{ fieldName:'unifiedPagePathScreen',
    stringFilter:{ matchType:'PARTIAL_REGEXP', value: REPORT_CONFIG.pagePathRegex } } };
  list.forEach(function(m){
    var mo = { ym:m.ym, start:m.start, end:m.end, complete:m.complete, pages:[], landing:[], landingTotal:null };
    try {
      var rP = AnalyticsData.Properties.runReport({
        dateRanges:[{startDate:m.start, endDate:m.end}],
        dimensions:[{name:'unifiedPagePathScreen'},{name:'pageTitle'}],
        metrics:[{name:'screenPageViews'},{name:'sessions'},{name:'screenPageViewsPerSession'},
                 {name:'totalUsers'},{name:'activeUsers'},{name:'userEngagementDuration'}],
        dimensionFilter: pathFilter,
        orderBys:[{metric:{metricName:'screenPageViews'}, desc:true}],
        limit: REPORT_CONFIG.pageLimit
      }, prop);
      // 90%スクロール（拡張計測の scroll イベント）のユーザー数
      var rS = AnalyticsData.Properties.runReport({
        dateRanges:[{startDate:m.start, endDate:m.end}],
        dimensions:[{name:'unifiedPagePathScreen'},{name:'pageTitle'}],
        metrics:[{name:'totalUsers'}],
        dimensionFilter:{ andGroup:{ expressions:[ pathFilter,
          { filter:{ fieldName:'eventName', stringFilter:{ matchType:'EXACT', value:'scroll' } } } ] } },
        limit: REPORT_CONFIG.pageLimit*2
      }, prop);
      var scroll = {};
      (rS.rows||[]).forEach(function(row){
        scroll[row.dimensionValues[0].value+'\t'+row.dimensionValues[1].value] = +row.metricValues[0].value;
      });
      mo.pages = (rP.rows||[]).map(function(row){
        var p = row.dimensionValues[0].value, t = row.dimensionValues[1].value, v = row.metricValues;
        return { path:p, title:t, views:+v[0].value, sessions:+v[1].value, viewsPerSession:+v[2].value,
                 users:+v[3].value, activeUsers:+v[4].value, engagementSec:+v[5].value,
                 scrollUsers: scroll[p+'\t'+t]||0 };
      });
    } catch(err){ Logger.log('GA4 pages失敗 %s %s: %s', propertyId, m.ym, err); }
    try {
      var rL = AnalyticsData.Properties.runReport({
        dateRanges:[{startDate:m.start, endDate:m.end}],
        dimensions:[{name:'landingPage'},{name:'firstUserSourceMedium'}],  // GA4探索画面と同じ「ランディング ページ」×「ユーザーの最初の参照元 / メディア」   // 広告パラメータ等を除いたページ単位（GA4画面の「ランディング ページ」と同じ）
        metrics:[{name:'sessions'},{name:'activeUsers'},{name:'newUsers'},{name:'userEngagementDuration'}],
        orderBys:[{metric:{metricName:'sessions'}, desc:true}],
        metricAggregations:['TOTAL'],
        limit: REPORT_CONFIG.landingLimit
      }, prop);
      mo.landing = (rL.rows||[]).map(function(row){
        var v = row.metricValues;
        return { page:row.dimensionValues[0].value, sourceMedium:row.dimensionValues[1].value,
                 sessions:+v[0].value, activeUsers:+v[1].value, newUsers:+v[2].value, engagementSec:+v[3].value };
      });
      var tt = rL.totals && rL.totals[0] ? rL.totals[0].metricValues : null;
      if (tt) mo.landingTotal = { sessions:+tt[0].value, activeUsers:+tt[1].value, newUsers:+tt[2].value, engagementSec:+tt[3].value };
    } catch(err){ Logger.log('GA4 landing失敗 %s %s: %s', propertyId, m.ym, err); }
    out.months.push(mo);
  });
  return out;
}
// ▲▲▲ 月次定例レポート用の追加 ここまで ▲▲▲

// ===================================================================
//  ▼▼▼ 訪問企業データの追加（2026-10 追加） ▼▼▼
//  前提：GTMタグ「イベント_GA4_どこどこ」（どこどこJP BtoB2設定）と uSonar ライブアクセスが、
//        組織名などをGA4のユーザープロパティ（範囲：ユーザー）として送信していること
//
//  出力：payload.ga4[サイト].docodoco = {
//    dims:      実際に使ったGA4ディメンション名（プロパティごとに自動判定した結果）
//    period:    取得期間
//    rowCount / truncated: GA4側の総行数／上限で切ったかどうか
//    visits: [{date, org, industry, sales, usCompany, houjin, capital, path, views, sessions}]  … 企業×閲覧日×閲覧ページ
//       org/industry/sales = どこどこJP（組織名・業種大分類・売上高）
//       usCompany/houjin/capital = uSonar（社名・法人番号・資本金）
//    industryMonthly: [{ym, industry, sessions}]   … どこどこJPの業種大分類×年月
//  }
//  確認用：debug_listCustomDims を実行すると、各プロパティのカスタムディメンション一覧がログに出ます
// ===================================================================
var DOCODOCO_CONFIG = {
  enabled: true,
  lookbackDays: 90,     // visits の取得期間（日）。長くするとJSONが大きくなります
  // 取得する項目。api は候補を上から順に試し、プロパティに登録されている最初のものを使用。
  // 見つからない場合は、説明欄が src に一致するカスタムディメンションの中から、表示名（ui）で探します。
  dims: {
    org:       { api:['customUser:組織名'],                     src:/どこどこ/,  ui:[/^組織名$/] },
    industry:  { api:['customUser:業種大分類'],                 src:/どこどこ/,  ui:[/^業種大分類$/] },
    // GTMは「売上高」で送信。GA4に「売上金」で登録されているプロパティもあるため両方を候補にする
    sales:     { api:['customUser:売上高','customUser:売上金'], src:/どこどこ/,  ui:[/^売上(高|金)$/] },
    usCompany: { api:['customUser:us_company_name'],            src:/uSonar/i,  ui:[/^社名$/] },
    houjin:    { api:['customUser:us_corporate_number'],        src:/uSonar/i,  ui:[/^法人番号$/] },
    capital:   { api:['customUser:us_capital'],                 src:/uSonar/i,  ui:[/^資本金/] }
  },
  // ISP回線などを除外したい場合の組織名の正規表現（例：/(NTT|KDDI|ソフトバンク).*回線/）。不要なら null
  excludeOrgRegex: /(オンワード樫山|オンワードコーポレートデザイン)/,
  // 除外する法人番号（社内・グループ会社のアクセスなど）。例：['7010001108009']
  excludeHoujin: ['7010001108009', '8010601042176'],   // （株）オンワード樫山、（株）オンワードコーポレートデザイン
  // 「値なし」として空欄に置き換える値（uSonarは未判定時に空白や0を返すことがある）
  blankValues: ['(not set)', '0'],
  rowLimit: 10000,      // 1リクエストの行数
  maxRows: 10000        // 1サイトあたりの最大行数（JSON肥大化の防止）
};

/** 確認用：各プロパティのカスタムディメンション（apiName／表示名／説明）をログに出す */
function debug_listCustomDims(){
  for (var site in CONFIG.ga4Properties){
    try {
      var md = AnalyticsData.Properties.getMetadata('properties/'+CONFIG.ga4Properties[site]+'/metadata');
      var custom = (md.dimensions||[]).filter(function(d){ return d.customDefinition; });
      if (!custom.length) Logger.log('%s\t（カスタムディメンションなし）', site);
      custom.forEach(function(d){ Logger.log('%s\t%s\t%s\t%s', site, d.apiName, d.uiName, d.description||''); });
      var dims = resolveDocodocoDims_(CONFIG.ga4Properties[site]);
      Logger.log('%s\t→ 使用するディメンション: %s', site, JSON.stringify(dims));
    } catch(err){ Logger.log('metadata失敗 %s: %s', site, err); }
  }
}

/** プロパティごとに使用するディメンション名を決める（未登録の項目は空文字） */
function resolveDocodocoDims_(propertyId){
  var md = AnalyticsData.Properties.getMetadata('properties/'+propertyId+'/metadata');
  var custom = (md.dimensions||[]).filter(function(d){ return d.customDefinition; });
  var exists = {}; custom.forEach(function(d){ exists[d.apiName] = true; });
  var dims = {};
  for (var k in DOCODOCO_CONFIG.dims){
    var spec = DOCODOCO_CONFIG.dims[k], found = '';
    (spec.api||[]).some(function(a){ if (exists[a]) { found = a; return true; } return false; });
    if (!found){
      var cand = custom.filter(function(d){ return spec.src.test(d.description||''); });
      (spec.ui||[]).some(function(re){
        var hit = cand.filter(function(d){ return re.test(d.uiName||''); })[0];
        if (hit) { found = hit.apiName; return true; }
        return false;
      });
    }
    dims[k] = found;
  }
  return dims;
}

/** 値が空・(not set) でない条件 */
function notBlank_(dim){
  return { notExpression:{ orGroup:{ expressions:[
    { filter:{ fieldName:dim, stringFilter:{ matchType:'EXACT', value:'(not set)' } } },
    { filter:{ fieldName:dim, emptyFilter:{} } }
  ] } } };
}

/** メイン：企業×閲覧日×閲覧ページ ＋ 業種×年月 */
function fetchDocodoco_(propertyId, end){
  if (!DOCODOCO_CONFIG.enabled) return null;
  var prop = 'properties/'+propertyId;
  var dims = resolveDocodocoDims_(propertyId);
  if (!dims.org && !dims.usCompany){
    return { error:'組織名（どこどこJP）・社名（uSonar）のカスタムディメンションが見つかりません。debug_listCustomDims で確認してください', dims:dims };
  }
  var start = isoDaysAgo(DOCODOCO_CONFIG.lookbackDays);

  // どこどこJPの組織名 または uSonarの社名 のどちらかが取れている行だけを対象にする
  var conds = [];
  if (dims.org) conds.push(notBlank_(dims.org));
  if (dims.usCompany) conds.push(notBlank_(dims.usCompany));
  var companyFilter = conds.length === 1 ? conds[0] : { orGroup:{ expressions: conds } };

  // (1) 企業×閲覧日×閲覧ページ（GA4 APIのディメンション上限9個以内：最大8個）
  var keys = ['org','industry','sales','usCompany','houjin','capital'];
  var dimList = [{name:'date'}], idx = {};
  keys.forEach(function(k){ if (dims[k]) { idx[k] = dimList.length; dimList.push({name:dims[k]}); } });
  var pathIdx = dimList.length; dimList.push({name:'unifiedPagePathScreen'});

  var visits = [], offset = 0, total = 0;
  do {
    var r = AnalyticsData.Properties.runReport({
      dateRanges:[{startDate:start, endDate:end}],
      dimensions: dimList,
      metrics:[{name:'screenPageViews'}, {name:'sessions'}],
      dimensionFilter: companyFilter,
      orderBys:[{dimension:{dimensionName:'date'}, desc:true}],
      limit: DOCODOCO_CONFIG.rowLimit,
      offset: offset
    }, prop);
    total = r.rowCount || 0;
    (r.rows||[]).forEach(function(row){
      var dv = row.dimensionValues, d = dv[0].value;
      var v = {
        date: d.slice(0,4)+'-'+d.slice(4,6)+'-'+d.slice(6,8),
        org:'', industry:'', sales:'', usCompany:'', houjin:'', capital:'',
        path: dv[pathIdx].value,
        views: +row.metricValues[0].value,
        sessions: +row.metricValues[1].value
      };
      keys.forEach(function(k){
        if (idx[k] !== undefined){
          var val = String(dv[idx[k]].value || '').trim();
          v[k] = (DOCODOCO_CONFIG.blankValues.indexOf(val) >= 0) ? '' : val;
        }
      });
      if (DOCODOCO_CONFIG.excludeOrgRegex && v.org && DOCODOCO_CONFIG.excludeOrgRegex.test(v.org) && !v.usCompany) return;
      if (v.houjin && DOCODOCO_CONFIG.excludeHoujin.indexOf(v.houjin) >= 0) return;
      if (!v.org && !v.usCompany && !v.houjin) return;   // 空白だけの行は除外
      visits.push(v);
    });
    offset += DOCODOCO_CONFIG.rowLimit;
  } while (offset < total && offset < DOCODOCO_CONFIG.maxRows);

  // (2) どこどこJPの業種大分類×年月（期間はGA4本体と同じ CONFIG.lookbackDays）
  var industryMonthly = [];
  if (dims.industry){
    try {
      var rI = AnalyticsData.Properties.runReport({
        dateRanges:[{startDate:isoDaysAgo(CONFIG.lookbackDays), endDate:end}],
        dimensions:[{name:'yearMonth'}, {name:dims.industry}],
        metrics:[{name:'sessions'}],
        dimensionFilter: notBlank_(dims.industry),
        limit: 5000
      }, prop);
      industryMonthly = (rI.rows||[]).map(function(row){
        var ym = row.dimensionValues[0].value;
        return { ym: ym.slice(0,4)+'/'+ym.slice(4,6), industry: row.dimensionValues[1].value,
                 sessions: +row.metricValues[0].value };
      });
    } catch(err){ Logger.log('docodoco industryMonthly失敗 %s: %s', propertyId, err); }
  }

  return { dims:dims, period:start+'〜'+end, rowCount:total, truncated: total > offset,
           visits:visits, industryMonthly:industryMonthly };
}
// ▲▲▲ 訪問企業データの追加 ここまで ▲▲▲

// ===================================================================
//  ▼▼▼ エンゲージメントの追加（2026-11 追加） ▼▼▼
//  目的：DSP広告の判定項目「LPの直帰率の低下」「LPの滞在時間の延長」に使うデータを、GA4から取る。
//  ※「エンゲージメント」「直帰率」は GA4 の指標で、Search Console（GSC）にはありません。
//    GA4の直帰率＝エンゲージしなかったセッションの割合＝1−エンゲージメント率。
//    「エンゲージしたセッション」＝10秒以上の滞在、またはコンバージョン、または2ページ以上の閲覧
//
//  出力：payload.ga4[サイト].engagement = {
//    period:         取得期間
//    monthly:        [{ym:'2026/10', sessions, engagedSessions, engagementRate, bounceRate, engagementSec, avgEngagementSec, viewsPerSession}]   … サイト全体の月次
//    channelMonthly: [{ym, ch:'Display', ...同じ指標}]                                                                                        … チャネル別の月次
//    dspMonthly:     [{ym, sourceMedium:'admatrix / display', ...}]                                                                           … DSP流入の月次（DSP対象サイトのみ）
//    dspLanding:     [{ym, page:'/', sourceMedium, ...}]                                                                                      … DSP流入のLP別の月次（DSP対象サイトのみ）
//    deviceMonthly:  [{ym, device:'desktop'|'mobile'|'tablet', ...同じ指標}]                                                                  … デバイス別（PC／SP）の月次（サイト全体）
//    dspDevice:      [{ym, device, sourceMedium, ...}]                                                                                        … DSP流入のデバイス別（PC／SP）の月次（DSP対象サイトのみ）
//  }
//  指標：sessions＝セッション数／engagedSessions＝エンゲージしたセッション数／engagementRate・bounceRate＝0〜1の割合
//        engagementSec＝エンゲージメント時間の合計（秒）／avgEngagementSec＝1セッションあたり（秒）／viewsPerSession＝1セッションあたりの閲覧ページ数
//  メモ：「次ページ遷移率」（月次レポートの約15%）は、GA4のAPIに直接の指標がありません。当面は viewsPerSession（回遊）と
//        直帰率で代替します（セッション単位で「2ページ以上見た割合」が必要なら、GA4の探索レポートか BigQuery エクスポートが必要）。
//  確認用：debug_engagement（ログに出す）／run_buildEngagementJson（単独の確認用ファイル dsp_dashboard_engagement.json を出す）
// ===================================================================
var ENGAGEMENT_CONFIG = {
  enabled: true,
  // DSP広告を実施しているサイト（CONFIG.ga4Properties のキー）。SCH と IS のみ
  dspSites: ['school.onward-cd.co.jp', 'solution.onward-cd.co.jp'],
  // DSP流入の判定（GA4の「セッションの参照元 / メディア」に含まれる文字列。例：admatrix / display）
  dspSourceMediumRegex: 'admatrix',
  rowLimit: 10000,        // 1リクエストの行数
  maxRows: 50000          // 1つの集計あたりの最大行数（JSONの肥大化の防止）
};

var ENG_METRICS = [
  { name: 'sessions' }, { name: 'engagedSessions' }, { name: 'engagementRate' },
  { name: 'bounceRate' }, { name: 'userEngagementDuration' }, { name: 'screenPageViewsPerSession' }
];

/** metricValues（ENG_METRICS の順）→ 出力の形 */
function engMetrics_(mv){
  var sessions = +mv[0].value, dur = +mv[4].value;
  return {
    sessions: sessions,
    engagedSessions: +mv[1].value,
    engagementRate: +mv[2].value,
    bounceRate: +mv[3].value,
    engagementSec: dur,
    avgEngagementSec: sessions ? dur / sessions : 0,
    viewsPerSession: +mv[5].value
  };
}

/** yyyymm → 'yyyy/MM' */
function engYm_(v){ return v.slice(0, 4) + '/' + v.slice(4, 6); }

/** runReport をページ送りで全件取得する */
function engRun_(prop, req){
  var rows = [], offset = 0, total = 0;
  do {
    req.limit = ENGAGEMENT_CONFIG.rowLimit;
    req.offset = offset;
    var r = AnalyticsData.Properties.runReport(req, prop);
    total = r.rowCount || 0;
    rows = rows.concat(r.rows || []);
    offset += ENGAGEMENT_CONFIG.rowLimit;
  } while (offset < total && offset < ENGAGEMENT_CONFIG.maxRows);
  return rows;
}

/** このプロパティがDSP対象サイトか */
function engIsDspProperty_(propertyId){
  return ENGAGEMENT_CONFIG.dspSites.some(function(site){
    return String(CONFIG.ga4Properties[site]) === String(propertyId);
  });
}

/** メイン：fetchGa4_ から呼ぶ（start/end は fetchGa4_ と同じ期間） */
function fetchEngagement_(propertyId, start, end){
  if (!ENGAGEMENT_CONFIG.enabled) return null;
  var prop = 'properties/' + propertyId;
  var range = [{ startDate: start, endDate: end }];
  var out = { period: start + '〜' + end, monthly: [], channelMonthly: [], dspMonthly: [], dspLanding: [], deviceMonthly: [], dspDevice: [] };

  // (1) サイト全体の月次
  out.monthly = engRun_(prop, {
    dateRanges: range, dimensions: [{ name: 'yearMonth' }], metrics: ENG_METRICS,
    orderBys: [{ dimension: { dimensionName: 'yearMonth' } }]
  }).map(function(row){
    var o = engMetrics_(row.metricValues); o.ym = engYm_(row.dimensionValues[0].value); return o;
  });

  // (2) チャネル別の月次
  out.channelMonthly = engRun_(prop, {
    dateRanges: range, dimensions: [{ name: 'yearMonth' }, { name: 'sessionDefaultChannelGroup' }], metrics: ENG_METRICS
  }).map(function(row){
    var o = engMetrics_(row.metricValues);
    o.ym = engYm_(row.dimensionValues[0].value); o.ch = row.dimensionValues[1].value; return o;
  });

  // (2b) デバイス別（PC＝desktop／SP＝mobile／tablet）の月次（サイト全体）
  try {
    out.deviceMonthly = engRun_(prop, {
      dateRanges: range, dimensions: [{ name: 'yearMonth' }, { name: 'deviceCategory' }], metrics: ENG_METRICS
    }).map(function(row){
      var o = engMetrics_(row.metricValues);
      o.ym = engYm_(row.dimensionValues[0].value); o.device = row.dimensionValues[1].value; return o;
    });
  } catch(err){ Logger.log('GA4 deviceMonthly失敗 %s: %s', propertyId, err); }

  // (3)(4)(5) DSP流入（DSP対象サイトのみ）
  if (engIsDspProperty_(propertyId)){
    var dspFilter = { filter: { fieldName: 'sessionSourceMedium',
      stringFilter: { matchType: 'PARTIAL_REGEXP', value: ENGAGEMENT_CONFIG.dspSourceMediumRegex, caseSensitive: false } } };
    try {
      out.dspMonthly = engRun_(prop, {
        dateRanges: range, dimensions: [{ name: 'yearMonth' }, { name: 'sessionSourceMedium' }], metrics: ENG_METRICS,
        dimensionFilter: dspFilter
      }).map(function(row){
        var o = engMetrics_(row.metricValues);
        o.ym = engYm_(row.dimensionValues[0].value); o.sourceMedium = row.dimensionValues[1].value; return o;
      });
    } catch(err){ Logger.log('GA4 dspMonthly失敗 %s: %s', propertyId, err); }
    try {
      out.dspLanding = engRun_(prop, {
        dateRanges: range,
        dimensions: [{ name: 'yearMonth' }, { name: 'landingPage' }, { name: 'sessionSourceMedium' }],
        metrics: ENG_METRICS, dimensionFilter: dspFilter
      }).map(function(row){
        var o = engMetrics_(row.metricValues);
        o.ym = engYm_(row.dimensionValues[0].value); o.page = row.dimensionValues[1].value;
        o.sourceMedium = row.dimensionValues[2].value; return o;
      });
    } catch(err){ Logger.log('GA4 dspLanding失敗 %s: %s', propertyId, err); }
    try {
      out.dspDevice = engRun_(prop, {
        dateRanges: range,
        dimensions: [{ name: 'yearMonth' }, { name: 'deviceCategory' }, { name: 'sessionSourceMedium' }],
        metrics: ENG_METRICS, dimensionFilter: dspFilter
      }).map(function(row){
        var o = engMetrics_(row.metricValues);
        o.ym = engYm_(row.dimensionValues[0].value); o.device = row.dimensionValues[1].value;
        o.sourceMedium = row.dimensionValues[2].value; return o;
      });
    } catch(err){ Logger.log('GA4 dspDevice失敗 %s: %s', propertyId, err); }
  }
  return out;
}

/** 確認用：DSP対象サイトの直近月の値をログに出す（先にこれを実行して認証・値を確認する） */
function debug_engagement(){
  var start = isoDaysAgo(120), end = isoToday();
  ENGAGEMENT_CONFIG.dspSites.forEach(function(site){
    var pid = CONFIG.ga4Properties[site];
    var e = fetchEngagement_(pid, start, end);
    Logger.log('== %s（property %s）期間 %s', site, pid, e.period);
    e.monthly.forEach(function(m){
      Logger.log('  サイト全体 %s  セッション%s  エンゲージ率%s%%  直帰率%s%%  平均エンゲージ%s秒  閲覧/セッション%s',
        m.ym, m.sessions, (m.engagementRate * 100).toFixed(1), (m.bounceRate * 100).toFixed(1), m.avgEngagementSec.toFixed(1), m.viewsPerSession.toFixed(2));
    });
    e.dspMonthly.forEach(function(m){
      Logger.log('  DSP %s  %s  セッション%s  エンゲージ率%s%%  直帰率%s%%  平均エンゲージ%s秒  閲覧/セッション%s',
        m.ym, m.sourceMedium, m.sessions, (m.engagementRate * 100).toFixed(1), (m.bounceRate * 100).toFixed(1), m.avgEngagementSec.toFixed(1), m.viewsPerSession.toFixed(2));
    });
    e.dspDevice.filter(function(m){ return m.sourceMedium === 'admatrix / display' && m.ym >= '2026/09'; })
      .sort(function(a, b){ return a.ym < b.ym ? -1 : a.ym > b.ym ? 1 : (a.device < b.device ? -1 : 1); }).forEach(function(m){
      Logger.log('  DSP端末別 %s  %s  セッション%s  直帰率%s%%  平均エンゲージ%s秒  閲覧/セッション%s',
        m.ym, m.device, m.sessions, (m.bounceRate * 100).toFixed(1), m.avgEngagementSec.toFixed(1), m.viewsPerSession.toFixed(2));
    });
    var top = e.dspLanding.slice().sort(function(a, b){ return b.sessions - a.sessions; }).slice(0, 5);
    top.forEach(function(m){
      Logger.log('  DSPのLP上位 %s  %s  セッション%s  直帰率%s%%', m.ym, m.page, m.sessions, (m.bounceRate * 100).toFixed(1));
    });
  });
}

/** 単独で確認用ファイル dsp_dashboard_engagement.json をドライブに出力する（既存の run_buildJson とは独立） */
function run_buildEngagementJson(){
  var start = isoDaysAgo(CONFIG.lookbackDays), end = isoToday();
  var out = { type: 'engagement', generated: new Date().toISOString(), ga4: {} };
  for (var site in CONFIG.ga4Properties){
    try { out.ga4[site] = fetchEngagement_(CONFIG.ga4Properties[site], start, end); }
    catch(err){ Logger.log('GA4 engagement失敗 %s: %s', site, err); }
  }
  var name = 'dsp_dashboard_engagement.json', text = JSON.stringify(out);
  var folder = CONFIG.driveFolderId ? DriveApp.getFolderById(CONFIG.driveFolderId) : DriveApp.getRootFolder();
  var it = folder.getFilesByName(name);
  if (it.hasNext()) { it.next().setContent(text); } else { folder.createFile(name, text, MimeType.PLAIN_TEXT); }
  Logger.log('生成完了: %s サイト → %s', Object.keys(out.ga4).length, name);
}
// ▲▲▲ エンゲージメントの追加 ここまで ▲▲▲

// ▼▼▼ ページ別の検索語の追加（2026-11 コラムのメインKWをSearch Consoleで補う用）▼▼▼
/**
 * 役割：コラムのページごとに「どんな検索語で表示・クリックされたか」を取得して、
 *       ドライブに gsc_page_query_<事業>.json を出力する（既存の run_buildJson とは独立。既存の出力項目は変えない）。
 *   ・Search Console の「ページ × 検索語」を、サイトごとに次の2つの期間で取得する（月ごとには取らない＝実行時間を短くするため）
 *       all    ＝ GSCに残っている全期間（CONFIG.gscLookbackDays 日）
 *       recent ＝ 直近 PAGE_QUERY_CONFIG.recentDays 日
 *   ・ページのURLに PAGE_QUERY_CONFIG.pageContains（既定 /column/）を含むものだけ。対象は4事業のサイト（UN・SCH・MED・IS）
 *   ・ページごとに、クリック数（同数なら表示回数）の多い上位 topPerPage 件の検索語だけ残す
 *   ・指名検索（CONFIG.brandRegex）は b:1 の印を付ける（除くのは読む側）
 *   ・取得の直前・直後に実行ログへ書く（止まった場所が分かる）。実行時間が maxSeconds を超えそうなら、そこまでを保存して止める
 * 使い方：まず debug_pageQuery（数秒で終わる確認用。UNだけ）→ 事業ごとに run_pageQuery_UN / _SCH / _MED / _IS を1つずつ手動で実行
 *        （まとめて全部なら run_buildPageQueryJson。長引くので、事業ごとの実行をおすすめ）。進み具合は「実行ログ」に出る。
 * 出力の形：{type:'gsc_page_query', generated, partial, params, sites:{<サイト>:{windows:{all:{start,end,truncated,rows:[...]},recent:{...}}}}}
 *   rows の1行＝[ページURL, 検索語, クリック数, 表示回数, 平均順位, 指名(0/1)]
 */
var PAGE_QUERY_CONFIG = {
  pageContains: '/column/',          // このURLの一部を含むページだけ取る
  topPerPage: 30,                    // ページごとに残す検索語の数
  recentDays: 90,                    // 「直近」の日数
  rowLimit: 5000,                    // 1回の取得件数（小さくして、1回ごとの待ちを短くする）
  maxPages: 4,                       // 1つの期間で何回まで続きを取るか（rowLimit × maxPages 行まで。クリックの多い順に取るので、残りは長い裾野）
  maxSeconds: 240,                   // 実行時間の上限（Apps Script は6分で強制終了されるため、手前で止める）
  sites: { UN:'uniform.onward-cd.co.jp', SCH:'school.onward-cd.co.jp', MED:'medical.onward-cd.co.jp', IS:'solution.onward-cd.co.jp' }
};

function pqLog_(msg){ console.log(msg); Logger.log(msg); }

/** サイト識別子（ドメイン）→ CONFIG.gscSites のURL */
function pqSiteUrl_(domain){
  for (var i=0;i<CONFIG.gscSites.length;i++){
    if (CONFIG.gscSites[i].indexOf(domain) >= 0) return CONFIG.gscSites[i];
  }
  throw new Error('CONFIG.gscSites に '+domain+' がありません');
}

/** 1つのサイト・1つの期間の「ページ×検索語」を取得（続きがあれば rowLimit ずつ最大 maxPages 回）。戻り値：{rows, truncated} */
function fetchPageQuery_(siteUrl, start, end, rowLimit, maxPages, deadline){
  var base = 'https://www.googleapis.com/webmasters/v3/sites/'+encodeURIComponent(siteUrl)+'/searchAnalytics/query';
  var all = [], startRow = 0, truncated = false;
  for (var pg=0; pg<maxPages; pg++){
    if (deadline && new Date().getTime() > deadline){ truncated = true; pqLog_('    時間切れのため、ここで止めます'); break; }
    pqLog_('    '+start+'〜'+end+' '+(pg+1)+'回目：取得中…');
    var t1 = new Date().getTime();
    var res = UrlFetchApp.fetch(base, {
      method:'post', contentType:'application/json',
      headers:{ Authorization:'Bearer '+ScriptApp.getOAuthToken() },
      payload: JSON.stringify({
        startDate:start, endDate:end, dimensions:['page','query'],
        dimensionFilterGroups:[{ filters:[{ dimension:'page', operator:'contains', expression:PAGE_QUERY_CONFIG.pageContains }] }],
        rowLimit:rowLimit, startRow:startRow
      }),
      muteHttpExceptions:true
    });
    var code = res.getResponseCode();
    if (code!==200) throw new Error('GSC '+code+': '+res.getContentText().slice(0,200));
    var rows = JSON.parse(res.getContentText()).rows || [];
    pqLog_('    　→ '+rows.length+' 行（'+((new Date().getTime()-t1)/1000).toFixed(1)+' 秒）');
    all = all.concat(rows);
    if (rows.length < rowLimit) break;
    startRow += rows.length;
    if (pg === maxPages-1) truncated = true;
  }
  // ページごとにまとめ、クリック数→表示回数の順に並べて上位だけ残す
  var byPage = {};
  all.forEach(function(r){ (byPage[r.keys[0]] = byPage[r.keys[0]] || []).push(r); });
  var out = [];
  Object.keys(byPage).forEach(function(p){
    byPage[p].sort(function(a,b){ return (b.clicks-a.clicks) || (b.impressions-a.impressions); });
    byPage[p].slice(0, PAGE_QUERY_CONFIG.topPerPage).forEach(function(r){
      out.push([p, r.keys[1], r.clicks, r.impressions, Math.round(r.position*10)/10, CONFIG.brandRegex.test(r.keys[1]) ? 1 : 0]);
    });
  });
  return { rows: out, truncated: truncated };
}

/** 指定した事業（コードの配列）を取得して、ドライブに gsc_page_query_<名前>.json を出力する。サイトが終わるたびに保存する */
function buildPageQuery_(codes, fileSuffix){
  var t0 = new Date().getTime(), deadline = t0 + PAGE_QUERY_CONFIG.maxSeconds*1000;
  var end = isoToday();
  var wins = [ { label:'all', start:isoDaysAgo(CONFIG.gscLookbackDays) }, { label:'recent', start:isoDaysAgo(PAGE_QUERY_CONFIG.recentDays) } ];
  var out = { type:'gsc_page_query', generated:new Date().toISOString(), partial:false,
              params:{ pageContains:PAGE_QUERY_CONFIG.pageContains, topPerPage:PAGE_QUERY_CONFIG.topPerPage, end:end, windows:wins },
              sites:{} };
  var fileName = 'gsc_page_query_'+fileSuffix+'.json';
  pqLog_('開始：'+codes.join('・')+'（'+wins.length+' 期間ずつ）→ '+fileName);
  codes.forEach(function(code){
    var domain = PAGE_QUERY_CONFIG.sites[code], url = pqSiteUrl_(domain);
    out.sites[domain] = { windows: {} };
    pqLog_(code+'（'+domain+'）');
    for (var j=0;j<wins.length;j++){
      if (new Date().getTime() > deadline){ out.partial = true; pqLog_('  時間切れのため '+wins[j].label+' は未取得'); continue; }
      try {
        var r = fetchPageQuery_(url, wins[j].start, end, PAGE_QUERY_CONFIG.rowLimit, PAGE_QUERY_CONFIG.maxPages, deadline);
        out.sites[domain].windows[wins[j].label] = { start:wins[j].start, end:end, truncated:r.truncated, rows:r.rows };
        if (r.truncated) out.partial = true;
        pqLog_('  '+wins[j].label+'：'+r.rows.length+' 行を残しました'+(r.truncated ? '（途中まで）' : ''));
      } catch(err){ out.partial = true; pqLog_('  '+wins[j].label+' 失敗：'+err); }
    }
    pqSave_(fileName, out);   // サイトが終わるたびに保存（途中で止まっても、ここまでは残る）
    pqLog_('  保存しました（経過 '+Math.round((new Date().getTime()-t0)/1000)+' 秒）');
  });
  pqLog_('生成完了：'+fileName+'（'+Math.round((new Date().getTime()-t0)/1000)+' 秒'+(out.partial ? '・一部未取得あり' : '')+'）');
}

function pqSave_(fileName, obj){
  var text = JSON.stringify(obj);
  var folder = CONFIG.driveFolderId ? DriveApp.getFolderById(CONFIG.driveFolderId) : DriveApp.getRootFolder();
  var it = folder.getFilesByName(fileName);
  if (it.hasNext()) { it.next().setContent(text); } else { folder.createFile(fileName, text, MimeType.PLAIN_TEXT); }
}

/** 事業ごとに実行（おすすめ）。それぞれ gsc_page_query_UN.json などを出力する */
function run_pageQuery_UN(){ buildPageQuery_(['UN'], 'UN'); }
function run_pageQuery_SCH(){ buildPageQuery_(['SCH'], 'SCH'); }
function run_pageQuery_MED(){ buildPageQuery_(['MED'], 'MED'); }
function run_pageQuery_IS(){ buildPageQuery_(['IS'], 'IS'); }
/** 4事業をまとめて実行（gsc_page_query_ALL.json）。時間切れで途中までになりやすいので、事業ごとの実行をおすすめ */
function run_buildPageQueryJson(){ buildPageQuery_(['UN','SCH','MED','IS'], 'ALL'); }

/** 確認用（数秒で終わる）：UNの直近14日について、ページ別の上位の検索語を最大10行ログに出す。ファイルは作らない */
function debug_pageQuery(){
  var url = pqSiteUrl_(PAGE_QUERY_CONFIG.sites.UN), t0 = new Date().getTime();
  pqLog_('確認開始：'+url);
  var r = fetchPageQuery_(url, isoDaysAgo(14), isoToday(), 50, 1, t0 + 60000);
  pqLog_(r.rows.length+' 行（'+((new Date().getTime()-t0)/1000).toFixed(1)+' 秒）');
  r.rows.slice(0, 10).forEach(function(x){ pqLog_('  '+x[0]+'  「'+x[1]+'」  クリック'+x[2]+'  表示'+x[3]+'  順位'+x[4]+(x[5] ? '（指名）' : '')); });
  pqLog_('確認終了');
}
// ▲▲▲ ページ別の検索語の追加 ここまで ▲▲▲

// ▼▼▼ ページ×設計KW の合致チェック用の追加（2026-12）▼▼▼
/**
 * 役割：設計KW（施策開始時に「この語で見つけてほしい」と決めた狙いのKW）が入っているコラムについて、
 *       Search Console の「そのページの検索語」を【全部】取って、ドライブに gsc_page_kw_<事業>.json を出力する。
 *       （上のページ別の検索語は上位30件で切っているため、設計KWが30位より下だと「表示ゼロ」と取り違える。それを防ぐ）
 *   ・対象ページは下の PAGEKW_TARGETS（ファイルの一番下。Python の make_pagekw_targets.py が、対応表Excelから作り直す）
 *   ・期間は2つ：all＝GSCに残っている全期間（CONFIG.gscLookbackDays 日）／recent＝直近 PAGEKW_CONFIG.recentDays 日
 *   ・設計KWとの照合（表記ゆれの吸収・判定）は取得後に手元の Python で行う。ここでは検索語・クリック数・表示回数・平均順位をそのまま出す
 *   ・Search Console は、ごく少ない検索語を匿名化して返さない。ここに出てこない＝表示ゼロとは限らない（「ほぼ表示なし」として扱う）
 * 使い方：まず debug_pageKw（数秒。UNの1ページだけ・ファイルは作らない）→ 事業ごとに run_pageKw_UN / _SCH / _MED / _IS を1つずつ手動で実行。
 *        出力された gsc_page_kw_*.json を 00_data に置く。進み具合は「実行ログ」に出る。
 * 出力の形：{type:'gsc_page_kw', generated, partial, params, sites:{<ドメイン>:{pages:{<URL>:{all:{start,end,truncated,rows:[[検索語,クリック,表示,順位],...]}, recent:{...}}}}}}
 */
var PAGEKW_CONFIG = {
  recentDays: 90,        // 「直近」の日数
  rowLimit: 25000,       // 1回の取得件数（Search Console の上限）
  maxPages: 2,           // 続きを取る回数の上限（1ページの検索語が rowLimit × maxPages 行を超えることはまず無い）
  maxSeconds: 240,       // 実行時間の上限（Apps Script は6分で強制終了されるため、手前で止める）
  sites: { UN:'uniform.onward-cd.co.jp', SCH:'school.onward-cd.co.jp', MED:'medical.onward-cd.co.jp', IS:'solution.onward-cd.co.jp' }
};

/** 1つのページ×1つの期間の検索語を全部取得。戻り値：{rows:[[検索語,クリック,表示,順位]...], truncated} */
function fetchPageKw_(siteUrl, pageUrl, start, end, deadline){
  var base = 'https://www.googleapis.com/webmasters/v3/sites/'+encodeURIComponent(siteUrl)+'/searchAnalytics/query';
  var out = [], startRow = 0, truncated = false;
  for (var pg=0; pg<PAGEKW_CONFIG.maxPages; pg++){
    if (deadline && new Date().getTime() > deadline){ truncated = true; break; }
    var res = UrlFetchApp.fetch(base, {
      method:'post', contentType:'application/json',
      headers:{ Authorization:'Bearer '+ScriptApp.getOAuthToken() },
      payload: JSON.stringify({
        startDate:start, endDate:end, dimensions:['query'],
        dimensionFilterGroups:[{ filters:[{ dimension:'page', operator:'equals', expression:pageUrl }] }],
        rowLimit:PAGEKW_CONFIG.rowLimit, startRow:startRow
      }),
      muteHttpExceptions:true
    });
    var code = res.getResponseCode();
    if (code!==200) throw new Error('GSC '+code+': '+res.getContentText().slice(0,200));
    var rows = JSON.parse(res.getContentText()).rows || [];
    rows.forEach(function(r){ out.push([r.keys[0], r.clicks, r.impressions, Math.round(r.position*10)/10]); });
    if (rows.length < PAGEKW_CONFIG.rowLimit) break;
    startRow += rows.length;
    if (pg === PAGEKW_CONFIG.maxPages-1) truncated = true;
  }
  return { rows: out, truncated: truncated };
}

/** 指定した事業の対象ページを順に取得して、gsc_page_kw_<事業>.json を出力する。10ページごとに保存する（途中で止まっても、ここまでは残る） */
function buildPageKw_(code){
  var t0 = new Date().getTime(), deadline = t0 + PAGEKW_CONFIG.maxSeconds*1000;
  var end = isoToday();
  var wins = [ { label:'all', start:isoDaysAgo(CONFIG.gscLookbackDays) }, { label:'recent', start:isoDaysAgo(PAGEKW_CONFIG.recentDays) } ];
  var domain = PAGEKW_CONFIG.sites[code], siteUrl = pqSiteUrl_(domain);
  var targets = PAGEKW_TARGETS[code] || [];
  var out = { type:'gsc_page_kw', generated:new Date().toISOString(), partial:false,
              params:{ end:end, windows:wins, targets:targets.length }, sites:{} };
  out.sites[domain] = { pages:{} };
  var fileName = 'gsc_page_kw_'+code+'.json';
  pqLog_('開始：'+code+'（'+domain+'）対象ページ '+targets.length+' 件 → '+fileName);
  for (var i=0;i<targets.length;i++){
    var u = targets[i];
    if (new Date().getTime() > deadline){ out.partial = true; pqLog_('  時間切れのため、'+(i+1)+' 件目以降は未取得'); break; }
    var one = {};
    for (var j=0;j<wins.length;j++){
      try {
        var r = fetchPageKw_(siteUrl, u, wins[j].start, end, deadline);
        one[wins[j].label] = { start:wins[j].start, end:end, truncated:r.truncated, rows:r.rows };
        if (r.truncated) out.partial = true;
      } catch(err){ out.partial = true; one[wins[j].label] = { error:String(err) }; pqLog_('  失敗 '+u+' '+wins[j].label+'：'+err); }
    }
    out.sites[domain].pages[u] = one;
    pqLog_('  '+(i+1)+'/'+targets.length+' '+u+'　全期間 '+(one.all&&one.all.rows?one.all.rows.length:'-')+' 語／直近 '+(one.recent&&one.recent.rows?one.recent.rows.length:'-')+' 語');
    if ((i+1)%10===0) pqSave_(fileName, out);
  }
  pqSave_(fileName, out);
  pqLog_('生成完了：'+fileName+'（'+Math.round((new Date().getTime()-t0)/1000)+' 秒'+(out.partial ? '・一部未取得あり' : '')+'）');
}

/** 事業ごとに実行（それぞれ gsc_page_kw_UN.json などを出力） */
function run_pageKw_UN(){ buildPageKw_('UN'); }
function run_pageKw_SCH(){ buildPageKw_('SCH'); }
function run_pageKw_MED(){ buildPageKw_('MED'); }
function run_pageKw_IS(){ buildPageKw_('IS'); }

/** 確認用（数秒で終わる）：UNの最初のページの直近90日の検索語を、上位10件ログに出す。ファイルは作らない */
function debug_pageKw(){
  var u = (PAGEKW_TARGETS.UN||[])[0];
  if (!u){ pqLog_('UN の対象ページがありません（PAGEKW_TARGETS を確認）'); return; }
  var t0 = new Date().getTime();
  var r = fetchPageKw_(pqSiteUrl_(PAGEKW_CONFIG.sites.UN), u, isoDaysAgo(PAGEKW_CONFIG.recentDays), isoToday(), t0+60000);
  r.rows.sort(function(a,b){ return (b[1]-a[1]) || (b[2]-a[2]); });
  pqLog_(u+'：'+r.rows.length+' 語（'+((new Date().getTime()-t0)/1000).toFixed(1)+' 秒）');
  r.rows.slice(0,10).forEach(function(x){ pqLog_('  「'+x[0]+'」 クリック'+x[1]+' 表示'+x[2]+' 順位'+x[3]); });
}

// ▼ PAGEKW_TARGETS ▼（ここは自動で書き換わる。手で直さない：python ai_analysis/make_pagekw_targets.py）
var PAGEKW_TARGETS = {
  "UN": [
   "https://uniform.onward-cd.co.jp/column/cool_work_clothes/",
   "https://uniform.onward-cd.co.jp/column/stylish_uniform/",
   "https://uniform.onward-cd.co.jp/column/improving_corporate_image/",
   "https://uniform.onward-cd.co.jp/column/uniform_selection_point/",
   "https://uniform.onward-cd.co.jp/column/uniform_color_design/",
   "https://uniform.onward-cd.co.jp/column/comfortable_uniform/",
   "https://uniform.onward-cd.co.jp/column/passenger_transport_industry_uniforms/",
   "https://uniform.onward-cd.co.jp/column/ecovadis_acquisition/",
   "https://uniform.onward-cd.co.jp/column/women-work-clothes/",
   "https://uniform.onward-cd.co.jp/column/heat-measures/",
   "https://uniform.onward-cd.co.jp/column/pmi-inner-branding"
  ],
  "SCH": [
   "https://school.onward-cd.co.jp/column/heat-measures/"
  ],
  "MED": [
   "https://medical.onward-cd.co.jp/column/nurse_motivation_decline/",
   "https://medical.onward-cd.co.jp/column/trust_relationship/",
   "https://medical.onward-cd.co.jp/column/demand_white_coats/",
   "https://medical.onward-cd.co.jp/column/white_coat_size_points/",
   "https://medical.onward-cd.co.jp/column/proper_washing_white_coats/",
   "https://medical.onward-cd.co.jp/column/popular_medical_lab_coats/",
   "https://medical.onward-cd.co.jp/column/nurses_clothes_different_colors/",
   "https://medical.onward-cd.co.jp/column/measures_to_prevent_see_through/",
   "https://medical.onward-cd.co.jp/column/nursing_work_style_reform/",
   "https://medical.onward-cd.co.jp/column/ecovadis/",
   "https://medical.onward-cd.co.jp/column/optimize/",
   "https://medical.onward-cd.co.jp/column/medical-wear-reform-turnover-data/",
   "https://medical.onward-cd.co.jp/column/cool-scrub/",
   "https://medical.onward-cd.co.jp/column/hospital-employee-turnover-rate/",
   "https://medical.onward-cd.co.jp/column/hospital-branding/",
   "https://medical.onward-cd.co.jp/column/raffiria-recommended-wear/",
   "https://medical.onward-cd.co.jp/column/raffiria-recommended-scrub-pants/",
   "https://medical.onward-cd.co.jp/column/long-lasting-scrub/",
   "https://medical.onward-cd.co.jp/column/stable-supply-of-medical-uniforms/"
  ],
  "IS": [
   "https://solution.onward-cd.co.jp/column/success_stories_by_industry",
   "https://solution.onward-cd.co.jp/column/results_promotional_tools/",
   "https://solution.onward-cd.co.jp/column/novelty-planning-guide",
   "https://solution.onward-cd.co.jp/column/ux-redesign",
   "https://solution.onward-cd.co.jp/column/coffret/",
   "https://solution.onward-cd.co.jp/column/ecovadis_acquisition/",
   "https://solution.onward-cd.co.jp/column/practical_knowledge_for_enterprise_companies/",
   "https://solution.onward-cd.co.jp/column/brand-experience-store-design/",
   "https://solution.onward-cd.co.jp/column/novelty-design"
  ]
};
// ▲ PAGEKW_TARGETS ▲
// ▲▲▲ ページ×設計KW の合致チェック用の追加 ここまで ▲▲▲

// ===================================================================
//  ▼▼▼ GA4のイベント名の確認用（2026-12 追加） ▼▼▼
//  目的：コラム・事例の KPI「90％読了」「ページ内CTAクリック」を、ページ別に取るための
//        GA4のイベント名（と、CTAを見分ける項目）を確かめる。数値の取得はまだしない。
//  使い方：debug_ga4Events を1回実行 → 実行ログをそのままClaudeへ貼る（個人情報は出ません）。
//  出すもの（UN・SCH・MED・ISの4サイトそれぞれ、直近90日）：
//    (1) イベントに付いているカスタムディメンション（customEvent:…）の一覧
//    (2) イベント名ごとの回数（上位60）
//    (3) リンククリック（linkClasses）のうち、"cta" を含むものの上位（CTAのclass名＝cta_…が取れているか）
// ===================================================================
function debug_ga4Events(){
  var end = isoToday(), start = isoDaysAgo(90);
  for (var site in CONFIG.ga4Properties){
    if (site === 'onward-cd.co.jp') continue;
    var prop = 'properties/' + CONFIG.ga4Properties[site];
    Logger.log('===== %s  %s 〜 %s', site, start, end);
    try {
      var md = AnalyticsData.Properties.getMetadata(prop + '/metadata');
      var ce = (md.dimensions||[]).filter(function(d){ return d.apiName.indexOf('customEvent:') === 0; });
      Logger.log('(1) イベントのカスタムディメンション %s 件', ce.length);
      ce.forEach(function(d){ Logger.log('   %s\t%s\t%s', d.apiName, d.uiName, d.description||''); });
      var hasLink = (md.dimensions||[]).some(function(d){ return d.apiName === 'linkClasses'; });
      Logger.log('   linkClasses ディメンション：%s', hasLink ? 'あり' : 'なし');
    } catch(err){ Logger.log('(1) 失敗: %s', err); }
    try {
      var r = AnalyticsData.Properties.runReport({
        dateRanges:[{startDate:start, endDate:end}],
        dimensions:[{name:'eventName'}],
        metrics:[{name:'eventCount'},{name:'totalUsers'}],
        orderBys:[{metric:{metricName:'eventCount'}, desc:true}],
        limit: 60
      }, prop);
      Logger.log('(2) イベント名（回数／ユーザー数）');
      (r.rows||[]).forEach(function(row){ Logger.log('   %s\t%s\t%s', row.dimensionValues[0].value, row.metricValues[0].value, row.metricValues[1].value); });
    } catch(err){ Logger.log('(2) 失敗: %s', err); }
    try {
      var r3 = AnalyticsData.Properties.runReport({
        dateRanges:[{startDate:start, endDate:end}],
        dimensions:[{name:'eventName'},{name:'linkClasses'}],
        metrics:[{name:'eventCount'}],
        dimensionFilter:{ filter:{ fieldName:'linkClasses', stringFilter:{ matchType:'CONTAINS', value:'cta', caseSensitive:false } } },
        orderBys:[{metric:{metricName:'eventCount'}, desc:true}],
        limit: 40
      }, prop);
      Logger.log('(3) linkClasses に "cta" を含むクリック（イベント名／class／回数）');
      if (!(r3.rows||[]).length) Logger.log('   （なし）');
      (r3.rows||[]).forEach(function(row){ Logger.log('   %s\t%s\t%s', row.dimensionValues[0].value, row.dimensionValues[1].value, row.metricValues[0].value); });
    } catch(err){ Logger.log('(3) 失敗: %s', err); }
  }
}
// ▲▲▲ GA4のイベント名の確認用 ここまで ▲▲▲

// ===================================================================
//  ▼▼▼ コラム・実績事例の「ページ別の実績」の取得（2026-12 追加） ▼▼▼
//  役割：施策管理表のKPI欄（セッション数・オーガニックセッション数・90％読了・CTAクリック・メインKWの検索結果）を、
//        施策ごとの検証期間で自動入力するための元データを、ページ別・月別に取って kpi_page_<事業>.json に出力する。
//  期間：検証期間【1】＝公開日+1か月の月初〜月末（コラム・実績事例）／【2】＝公開日+3か月の月初〜月末（コラムだけ）。
//        対象ページと期間は、下の KPIPAGE_TARGETS（自動で書き換わる。python ai_analysis/make_kpi_page_targets.py --apply）。
//  取るもの：
//    GA4（ページ×月）：sessions／totalUsers／オーガニック検索のsessions／scroll（90％スクロール）のユーザー数・回数／
//                      cta_click の回数・ユーザー数（CTAの種類 customEvent:cta_cv 別。cnt=問合せ・svc-doc=資料・wp1…=WP 等）
//    Search Console（ページ×期間）：全体のクリック数・表示回数・平均順位 と、検索語の上位300件（メインKWの判定は手元のPythonで行う）
//  読了率・CTAクリック率の「割り算」はここではしない（元の数だけ出す）。Looker Studio の定義と合わせる判断は、手元で行う。
//  使い方：まず debug_kpiPage（数秒。ファイルは作らない）→ 事業ごとに run_kpiPage_UN／_SCH／_MED／_IS を手動で1つずつ実行 →
//          できた kpi_page_*.json を 00_data に置く。
//  ※ 完了していない月（月末が3日以内）は取りません。GA4は2024-09-21〜、GSCは約16か月前までしか取れません（それ以前は空で返ります）。
// ===================================================================
var KPIPAGE_CONFIG = {
  maxSeconds: 270,
  gscRowLimit: 25000,
  topQueries: 300,   // 保存する検索語の数（クリック数の多い順）。設計KWが上位に無くても拾えるよう、多めに残す（2026-12-01 に10→300）
  pagePathRegex: '/(column|case|news)/',
  sites: { UN:'uniform.onward-cd.co.jp', SCH:'school.onward-cd.co.jp', MED:'medical.onward-cd.co.jp', IS:'solution.onward-cd.co.jp' }
};

/** GA4：1か月ぶんの「ページ別」の数を取る。戻り値：{ パス: [sessions, users, 有機sessions, scrollユーザー, scroll回数, cta回数, ctaユーザー, {cv:回数}] } */
function kpGa4Month_(prop, start, end){
  var pathDim = { name:'unifiedPagePathScreen' };
  var pathFilter = { filter:{ fieldName:'unifiedPagePathScreen', stringFilter:{ matchType:'PARTIAL_REGEXP', value:KPIPAGE_CONFIG.pagePathRegex } } };
  var dr = [{ startDate:start, endDate:end }];
  var out = {};
  function row_(path){ return out[path] = out[path] || [0,0,0,0,0,0,0,{}]; }
  function run_(dims, metrics, extraFilter){
    var flt = extraFilter ? { andGroup:{ expressions:[ pathFilter, extraFilter ] } } : pathFilter;
    return (AnalyticsData.Properties.runReport({ dateRanges:dr, dimensions:dims, metrics:metrics, dimensionFilter:flt, limit:10000 }, prop).rows || []);
  }
  run_([pathDim], [{name:'sessions'},{name:'totalUsers'}]).forEach(function(r){
    var o = row_(r.dimensionValues[0].value); o[0] += +r.metricValues[0].value; o[1] += +r.metricValues[1].value;
  });
  run_([pathDim], [{name:'sessions'}], { filter:{ fieldName:'sessionDefaultChannelGroup', stringFilter:{ matchType:'EXACT', value:'Organic Search' } } }).forEach(function(r){
    row_(r.dimensionValues[0].value)[2] += +r.metricValues[0].value;
  });
  run_([pathDim], [{name:'totalUsers'},{name:'eventCount'}], { filter:{ fieldName:'eventName', stringFilter:{ matchType:'EXACT', value:'scroll' } } }).forEach(function(r){
    var o = row_(r.dimensionValues[0].value); o[3] += +r.metricValues[0].value; o[4] += +r.metricValues[1].value;
  });
  run_([pathDim, {name:'customEvent:cta_cv'}], [{name:'eventCount'},{name:'totalUsers'}], { filter:{ fieldName:'eventName', stringFilter:{ matchType:'EXACT', value:'cta_click' } } }).forEach(function(r){
    var o = row_(r.dimensionValues[0].value), cv = r.dimensionValues[1].value || '(not set)', n = +r.metricValues[0].value;
    o[5] += n; o[6] += +r.metricValues[1].value;   // ユーザー数はCTA種類をまたぐと重複するので、参考値
    o[7][cv] = (o[7][cv] || 0) + n;
  });
  return out;
}

/** Search Console：1ページ×1期間。戻り値：{clicks, impr, pos(表示回数で重みづけた平均順位), n(検索語の数), top:[[検索語,クリック,表示,順位]...]} */
function kpGsc_(siteUrl, pageUrl, start, end){
  var base = 'https://www.googleapis.com/webmasters/v3/sites/'+encodeURIComponent(siteUrl)+'/searchAnalytics/query';
  var res = UrlFetchApp.fetch(base, {
    method:'post', contentType:'application/json', headers:{ Authorization:'Bearer '+ScriptApp.getOAuthToken() },
    payload: JSON.stringify({ startDate:start, endDate:end, dimensions:['query'],
      dimensionFilterGroups:[{ filters:[{ dimension:'page', operator:'equals', expression:pageUrl }] }], rowLimit:KPIPAGE_CONFIG.gscRowLimit }),
    muteHttpExceptions:true
  });
  if (res.getResponseCode() !== 200) throw new Error('GSC '+res.getResponseCode()+': '+res.getContentText().slice(0,200));
  var rows = JSON.parse(res.getContentText()).rows || [];
  var c = 0, im = 0, ps = 0;
  rows.forEach(function(r){ c += r.clicks; im += r.impressions; ps += r.position * r.impressions; });
  rows.sort(function(a,b){ return (b.clicks-a.clicks) || (b.impressions-a.impressions); });
  return { clicks:c, impr:im, pos: im ? Math.round(ps/im*10)/10 : null, n:rows.length,
           top: rows.slice(0, KPIPAGE_CONFIG.topQueries).map(function(r){ return [r.keys[0], r.clicks, r.impressions, Math.round(r.position*10)/10]; }) };
}

function kpWindowOk_(w){ return w[1] <= isoDaysAgo(3) && w[0] >= '2024-10-01'; }   // 月末が3日より前（＝完了した月）で、GA4のデータがある（2024-09-21〜）月だけ取る
function kpGscOk_(w){ return w[0] >= isoDaysAgo(CONFIG.gscLookbackDays); }          // Search Console が残している期間（約16か月）だけ取る

function buildKpiPage_(code){
  var t0 = new Date().getTime(), deadline = t0 + KPIPAGE_CONFIG.maxSeconds*1000;
  var domain = KPIPAGE_CONFIG.sites[code], siteUrl = pqSiteUrl_(domain), prop = 'properties/'+CONFIG.ga4Properties[domain];
  var targets = KPIPAGE_TARGETS[code] || [];
  var out = { type:'kpi_page', generated:new Date().toISOString(), partial:false, params:{ code:code, targets:targets.length }, sites:{} };
  out.sites[domain] = { ga4:{}, gsc:{} };
  var fileName = 'kpi_page_'+code+'.json';
  pqLog_('開始：'+code+'（'+domain+'）対象施策 '+targets.length+' 件 → '+fileName);
  // (1) GA4：必要な月だけ（月ごとに4回の問い合わせ）
  var months = {};
  targets.forEach(function(t){ t.w.forEach(function(w){ if (kpWindowOk_(w)) months[w[0]] = w[1]; }); });
  Object.keys(months).sort().forEach(function(st){
    if (new Date().getTime() > deadline){ out.partial = true; return; }
    try { out.sites[domain].ga4[st.slice(0,7)] = kpGa4Month_(prop, st, months[st]); }
    catch(err){ out.partial = true; out.sites[domain].ga4[st.slice(0,7)] = { error:String(err) }; pqLog_('  GA4 '+st.slice(0,7)+' 失敗：'+err); }
  });
  pqLog_('  GA4：'+Object.keys(out.sites[domain].ga4).length+' か月ぶん（経過 '+Math.round((new Date().getTime()-t0)/1000)+' 秒）');
  pqSave_(fileName, out);
  // (2) Search Console：ページ×期間
  var n = 0;
  for (var i=0;i<targets.length;i++){
    var t = targets[i];
    for (var j=0;j<t.w.length;j++){
      var w = t.w[j]; if (!kpWindowOk_(w) || !kpGscOk_(w)) continue;
      var key = t.url+'|'+w[0]+'|'+w[1];
      if (out.sites[domain].gsc[key]) continue;
      if (new Date().getTime() > deadline){ out.partial = true; continue; }
      try { out.sites[domain].gsc[key] = kpGsc_(siteUrl, t.url, w[0], w[1]); n++; }
      catch(err){ out.partial = true; out.sites[domain].gsc[key] = { error:String(err) }; pqLog_('  GSC 失敗 '+key+'：'+err); }
    }
    if ((i+1)%15===0){ pqSave_(fileName, out); pqLog_('  GSC '+(i+1)+'/'+targets.length+' 施策'); }
  }
  pqSave_(fileName, out);
  pqLog_('生成完了：'+fileName+'（GSC '+n+' 件・'+Math.round((new Date().getTime()-t0)/1000)+' 秒'+(out.partial ? '・一部未取得あり（もう一度実行すると続きを取れません。時間切れなら事業を分けて実行）' : '')+'）');
}

function run_kpiPage_UN(){ buildKpiPage_('UN'); }
function run_kpiPage_SCH(){ buildKpiPage_('SCH'); }
function run_kpiPage_MED(){ buildKpiPage_('MED'); }
function run_kpiPage_IS(){ buildKpiPage_('IS'); }

/** 確認用（数秒）：UNの最初の対象施策について、GA4とSearch Consoleの値を1件だけログに出す。ファイルは作らない */
function debug_kpiPage(){
  var t = (KPIPAGE_TARGETS.UN||[])[0];
  if (!t){ pqLog_('UN の対象がありません（KPIPAGE_TARGETS を確認）'); return; }
  var w = t.w.filter(kpWindowOk_)[0];
  if (!w){ pqLog_('UN の最初の施策は、完了した月がまだありません'); return; }
  var domain = KPIPAGE_CONFIG.sites.UN;
  pqLog_('施策No.'+t.no+'｜'+t.url+'｜'+w[0]+'〜'+w[1]);
  var g = kpGa4Month_('properties/'+CONFIG.ga4Properties[domain], w[0], w[1]);
  var path = Object.keys(g).filter(function(p){ return t.url.indexOf(p.replace(/\/$/,'')) >= 0; })[0];
  pqLog_('GA4（パス '+path+'）[sessions, users, オーガニックsessions, scrollユーザー, scroll回数, cta回数, ctaユーザー, CV種類別]：'+JSON.stringify(g[path]||null)+'／ページ数 '+Object.keys(g).length);
  var s = kpGsc_(pqSiteUrl_(domain), t.url, w[0], w[1]);
  pqLog_('GSC：クリック'+s.clicks+' 表示'+s.impr+' 順位'+s.pos+' 検索語'+s.n+'件 上位：'+JSON.stringify(s.top.slice(0,3)));
}

// ▼ KPIPAGE_TARGETS ▼（ここは自動で書き換わる。手で直さない：python ai_analysis/make_kpi_page_targets.py --apply）
var KPIPAGE_TARGETS = {"UN":[{"no":"1","cat":"コラム","url":"https://uniform.onward-cd.co.jp/news/site_open/","w":[["2024-10-01","2024-10-31"],["2024-12-01","2024-12-31"]]},{"no":"35","cat":"コラム","url":"https://uniform.onward-cd.co.jp/column/stylish_uniform/","w":[["2025-07-01","2025-07-31"],["2025-09-01","2025-09-30"]]},{"no":"36","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/jr-plus/","w":[["2025-06-01","2025-06-30"],["2025-08-01","2025-08-31"]]},{"no":"37","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/mebs/","w":[["2025-06-01","2025-06-30"],["2025-08-01","2025-08-31"]]},{"no":"38","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/lifecorp/","w":[["2025-07-01","2025-07-31"],["2025-09-01","2025-09-30"]]},{"no":"39","cat":"コラム","url":"https://uniform.onward-cd.co.jp/column/improving_corporate_image/","w":[["2025-07-01","2025-07-31"],["2025-09-01","2025-09-30"]]},{"no":"45","cat":"コラム","url":"https://uniform.onward-cd.co.jp/column/uniform_selection_point/","w":[["2025-08-01","2025-08-31"],["2025-10-01","2025-10-31"]]},{"no":"49","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/qracian/","w":[["2025-08-01","2025-08-31"],["2025-10-01","2025-10-31"]]},{"no":"50","cat":"コラム","url":"https://uniform.onward-cd.co.jp/column/cool_work_clothes/","w":[["2025-08-01","2025-08-31"],["2025-10-01","2025-10-31"]]},{"no":"57","cat":"コラム","url":"https://uniform.onward-cd.co.jp/column/uniform_color_design/","w":[["2026-02-01","2026-02-28"],["2026-04-01","2026-04-30"]]},{"no":"58","cat":"コラム","url":"https://uniform.onward-cd.co.jp/column/comfortable_uniform/","w":[["2026-02-01","2026-02-28"],["2026-04-01","2026-04-30"]]},{"no":"59","cat":"コラム","url":"https://uniform.onward-cd.co.jp/column/passenger_transport_industry_uniforms/","w":[["2026-04-01","2026-04-30"],["2026-06-01","2026-06-30"]]},{"no":"63","cat":"コラム","url":"https://uniform.onward-cd.co.jp/column/ecovadis_acquisition/","w":[["2026-02-01","2026-02-28"],["2026-04-01","2026-04-30"]]},{"no":"64","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/fujitec/","w":[["2026-03-01","2026-03-31"],["2026-05-01","2026-05-31"]]},{"no":"65","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/renaissance/","w":[["2026-01-01","2026-01-31"],["2026-03-01","2026-03-31"]]},{"no":"66","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/tohocinemas","w":[["2026-02-01","2026-02-28"],["2026-04-01","2026-04-30"]]},{"no":"85","cat":"コラム","url":"https://uniform.onward-cd.co.jp/column/uniform-renewal-recruitment-case","w":[["2026-04-01","2026-04-30"],["2026-06-01","2026-06-30"]]},{"no":"88","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/lupicia/","w":[["2026-01-01","2026-01-31"],["2026-03-01","2026-03-31"]]},{"no":"89","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/tdk_interview/","w":[["2026-04-01","2026-04-30"],["2026-06-01","2026-06-30"]]},{"no":"91","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/tdk_interview/","w":[["2024-09-01","2024-09-30"],["2024-11-01","2024-11-30"]]},{"no":"92","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/kioxia/","w":[["2024-10-01","2024-10-31"],["2024-12-01","2024-12-31"]]},{"no":"93","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/yamato_transport/","w":[["2024-10-01","2024-10-31"],["2024-12-01","2024-12-31"]]},{"no":"94","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/csp/","w":[["2024-10-01","2024-10-31"],["2024-12-01","2024-12-31"]]},{"no":"95","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/totetsu/","w":[["2024-11-01","2024-11-30"],["2025-01-01","2025-01-31"]]},{"no":"96","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/nomura-pt","w":[["2024-12-01","2024-12-31"],["2025-02-01","2025-02-28"]]},{"no":"97","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/fancl/","w":[["2025-03-01","2025-03-31"],["2025-05-01","2025-05-31"]]},{"no":"98","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/yakult/","w":[["2025-05-01","2025-05-31"],["2025-07-01","2025-07-31"]]},{"no":"99","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/studio-alice/","w":[["2025-11-01","2025-11-30"],["2026-01-01","2026-01-31"]]},{"no":"100","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/smt/","w":[["2025-11-01","2025-11-30"],["2026-01-01","2026-01-31"]]},{"no":"101","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/takano/","w":[["2025-11-01","2025-11-30"],["2026-01-01","2026-01-31"]]},{"no":"102","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/cbon/","w":[["2025-12-01","2025-12-31"],["2026-02-01","2026-02-28"]]},{"no":"103","cat":"コラム","url":"https://uniform.onward-cd.co.jp/column/jis-t-8118/","w":[["2026-03-01","2026-03-31"],["2026-05-01","2026-05-31"]]},{"no":"104","cat":"コラム","url":"https://uniform.onward-cd.co.jp/column/anniversary_event_idea/","w":[["2026-03-01","2026-03-31"],["2026-05-01","2026-05-31"]]},{"no":"110","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/doutor/","w":[["2025-12-01","2025-12-31"],["2026-02-01","2026-02-28"]]},{"no":"111","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/kanden-fa/","w":[["2025-12-01","2025-12-31"],["2026-02-01","2026-02-28"]]},{"no":"112","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/sbs-group/","w":[["2025-12-01","2025-12-31"],["2026-02-01","2026-02-28"]]},{"no":"113","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/kokuyo/","w":[["2025-12-01","2025-12-31"],["2026-02-01","2026-02-28"]]},{"no":"114","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/sotetsu-kigyo/","w":[["2026-01-01","2026-01-31"],["2026-03-01","2026-03-31"]]},{"no":"119","cat":"コラム","url":"https://uniform.onward-cd.co.jp/column/iec-workwear/","w":[["2026-04-01","2026-04-30"],["2026-06-01","2026-06-30"]]},{"no":"124","cat":"コラム","url":"https://uniform.onward-cd.co.jp/column/women-work-clothes/","w":[["2026-04-01","2026-04-30"],["2026-06-01","2026-06-30"]]},{"no":"134","cat":"コラム","url":"https://uniform.onward-cd.co.jp/column/heat-measures/","w":[["2026-05-01","2026-05-31"],["2026-07-01","2026-07-31"]]},{"no":"142","cat":"コラム","url":"https://uniform.onward-cd.co.jp/column/human-capital-management-policies/","w":[["2026-07-01","2026-07-31"],["2026-09-01","2026-09-30"]]},{"no":"153","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/ntt-east/","w":[["2026-07-01","2026-07-31"],["2026-09-01","2026-09-30"]]},{"no":"154","cat":"コラム","url":"https://uniform.onward-cd.co.jp/column/employee-engagement/","w":[["2026-07-01","2026-07-31"],["2026-09-01","2026-09-30"]]},{"no":"180","cat":"コラム","url":"https://uniform.onward-cd.co.jp/column/heat-protection-uniforms/","w":[["2026-08-01","2026-08-31"],["2026-10-01","2026-10-31"]]},{"no":"185","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/yokogawa-bridge/","w":[["2026-08-01","2026-08-31"],["2026-10-01","2026-10-31"]]},{"no":"187","cat":"コラム","url":"https://uniform.onward-cd.co.jp/column/original-workwear/","w":[["2026-09-01","2026-09-30"],["2026-11-01","2026-11-30"]]},{"no":"191","cat":"コラム","url":"https://uniform.onward-cd.co.jp/column/labor-shortage-in-the-building-maintenance-industry/","w":[["2026-10-01","2026-10-31"],["2026-12-01","2026-12-31"]]},{"no":"195","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/advantest/","w":[["2026-12-01","2026-12-31"],["2027-02-01","2027-02-28"]]},{"no":"200","cat":"コラム","url":"https://uniform.onward-cd.co.jp/column/uniform-renewal-for-an-anniversary-project/","w":[["2026-12-01","2026-12-31"],["2027-02-01","2027-02-28"]]},{"no":"201","cat":"実績事例","url":"https://uniform.onward-cd.co.jp/case/pillar/","w":[["2026-12-01","2026-12-31"],["2027-02-01","2027-02-28"]]},{"no":"202","cat":"コラム","url":"https://uniform.onward-cd.co.jp/column/pmi-inner-branding","w":[["2026-12-01","2026-12-31"],["2027-02-01","2027-02-28"]]}],"SCH":[{"no":"45","cat":"コラム","url":"https://school.onward-cd.co.jp/column/work_style_reform/","w":[["2025-08-01","2025-08-31"],["2025-10-01","2025-10-31"]]},{"no":"46","cat":"コラム","url":"https://school.onward-cd.co.jp/column/team_school/","w":[["2025-08-01","2025-08-31"],["2025-10-01","2025-10-31"]]},{"no":"53","cat":"コラム","url":"https://school.onward-cd.co.jp/column/uniform_design_universality_trend/","w":[["2026-02-01","2026-02-28"],["2026-04-01","2026-04-30"]]},{"no":"57","cat":"コラム","url":"https://school.onward-cd.co.jp/column/ecovadis_design/","w":[["2026-02-01","2026-02-28"],["2026-04-01","2026-04-30"]]},{"no":"58","cat":"実績事例","url":"https://school.onward-cd.co.jp/case/hachioji_gakuen/","w":[["2024-09-01","2024-09-30"],["2024-11-01","2024-11-30"]]},{"no":"59","cat":"実績事例","url":"https://school.onward-cd.co.jp/case/seibun/","w":[["2024-09-01","2024-09-30"],["2024-11-01","2024-11-30"]]},{"no":"60","cat":"実績事例","url":"https://school.onward-cd.co.jp/case/kankura/","w":[["2024-09-01","2024-09-30"],["2024-11-01","2024-11-30"]]},{"no":"61","cat":"実績事例","url":"https://school.onward-cd.co.jp/case/shibumaku/","w":[["2024-09-01","2024-09-30"],["2024-11-01","2024-11-30"]]},{"no":"72","cat":"コラム","url":"https://school.onward-cd.co.jp/column/uniform-renewal-applicant-report/","w":[["2026-04-01","2026-04-30"],["2026-06-01","2026-06-30"]]},{"no":"74","cat":"コラム","url":"https://school.onward-cd.co.jp/column/lgbtq-diversity-case-study/","w":[["2026-03-01","2026-03-31"],["2026-05-01","2026-05-31"]]},{"no":"76","cat":"実績事例","url":"https://school.onward-cd.co.jp/case/chusugi/","w":[["2026-01-01","2026-01-31"],["2026-03-01","2026-03-31"]]},{"no":"81","cat":"コラム","url":"https://school.onward-cd.co.jp/column/schooluniform_effect/","w":[["2026-02-01","2026-02-28"],["2026-04-01","2026-04-30"]]},{"no":"82","cat":"コラム","url":"https://school.onward-cd.co.jp/column/publicrelations/","w":[["2026-03-01","2026-03-31"],["2026-05-01","2026-05-31"]]},{"no":"86","cat":"コラム","url":"https://school.onward-cd.co.jp/column/school-uniform-renewal-branding/","w":[["2026-04-01","2026-04-30"],["2026-06-01","2026-06-30"]]},{"no":"92","cat":"コラム","url":"https://school.onward-cd.co.jp/column/heat-measures/","w":[["2026-04-01","2026-04-30"],["2026-06-01","2026-06-30"]]},{"no":"102","cat":"コラム","url":"https://school.onward-cd.co.jp/column/school-uniform-renewal-timing/","w":[["2026-06-01","2026-06-30"],["2026-08-01","2026-08-31"]]},{"no":"105","cat":"コラム","url":"https://school.onward-cd.co.jp/column/school-uniform-renewal-checkpoints/","w":[["2026-06-01","2026-06-30"],["2026-08-01","2026-08-31"]]},{"no":"117","cat":"実績事例","url":"https://school.onward-cd.co.jp/case/sakado-s-tsukuba/","w":[["2026-06-01","2026-06-30"],["2026-08-01","2026-08-31"]]},{"no":"118","cat":"コラム","url":"https://school.onward-cd.co.jp/column/school-uniform-seminar-workshop/","w":[["2026-08-01","2026-08-31"],["2026-10-01","2026-10-31"]]},{"no":"147","cat":"コラム","url":"https://school.onward-cd.co.jp/column/z-generation-survey/","w":[["2026-08-01","2026-08-31"],["2026-10-01","2026-10-31"]]},{"no":"150","cat":"コラム","url":"https://school.onward-cd.co.jp/column/school-uniform-sdgs-inquiry-learning/","w":[["2026-10-01","2026-10-31"],["2026-12-01","2026-12-31"]]},{"no":"154","cat":"実績事例","url":"https://school.onward-cd.co.jp/case/etoile/","w":[["2026-08-01","2026-08-31"],["2026-10-01","2026-10-31"]]},{"no":"163","cat":"コラム","url":"https://school.onward-cd.co.jp/column/school-uniform-renewal-reasons/","w":[["2026-11-01","2026-11-30"],["2027-01-01","2027-01-31"]]},{"no":"169","cat":"実績事例","url":"https://school.onward-cd.co.jp/case/etoile/","w":[["2026-11-01","2026-11-30"],["2027-01-01","2027-01-31"]]},{"no":"172","cat":"コラム","url":"https://school.onward-cd.co.jp/column/school-uniform-material-selection/","w":[["2026-12-01","2026-12-31"],["2027-02-01","2027-02-28"]]}],"MED":[{"no":"2","cat":"実績事例","url":"https://medical.onward-cd.co.jp/case/japanese_red_cross_narita_hospital/","w":[["2024-08-01","2024-08-31"],["2024-10-01","2024-10-31"]]},{"no":"5","cat":"実績事例","url":"https://medical.onward-cd.co.jp/case/tochigi_cancer_center/","w":[["2024-09-01","2024-09-30"],["2024-11-01","2024-11-30"]]},{"no":"22","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/nurse_turnover_rate/","w":[["2025-04-01","2025-04-30"],["2025-06-01","2025-06-30"]]},{"no":"23","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/shortage_of_human_resources/","w":[["2025-04-01","2025-04-30"],["2025-06-01","2025-06-30"]]},{"no":"34","cat":"実績事例","url":"https://medical.onward-cd.co.jp/case/dokkyo_medical_university_saitama_medical_center/","w":[["2024-12-01","2024-12-31"],["2025-02-01","2025-02-28"]]},{"no":"43","cat":"実績事例","url":"https://medical.onward-cd.co.jp/case/kyoto_prefectural_university_of_medicine_hospital/","w":[["2025-01-01","2025-01-31"],["2025-03-01","2025-03-31"]]},{"no":"45","cat":"実績事例","url":"https://medical.onward-cd.co.jp/case/yamaguchi_university_hospital/","w":[["2025-02-01","2025-02-28"],["2025-04-01","2025-04-30"]]},{"no":"64","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/ecovadis/","w":[["2026-02-01","2026-02-28"],["2026-04-01","2026-04-30"]]},{"no":"65","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/optimize/","w":[["2026-01-01","2026-01-31"],["2026-03-01","2026-03-31"]]},{"no":"67","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/nurse_turnover_rate/","w":[["2026-01-01","2026-01-31"],["2026-03-01","2026-03-31"]]},{"no":"68","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/types_of_lab_coats/","w":[["2026-01-01","2026-01-31"],["2026-03-01","2026-03-31"]]},{"no":"69","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/nurses_clothes_different_colors/","w":[["2025-10-01","2025-10-31"],["2025-12-01","2025-12-31"]]},{"no":"70","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/5things_comfortable_workplace/","w":[["2025-10-01","2025-10-31"],["2025-12-01","2025-12-31"]]},{"no":"92","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/medical-wear-reform-turnover-data/","w":[["2026-04-01","2026-04-30"],["2026-06-01","2026-06-30"]]},{"no":"99","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/medical-wear-design-workflow/","w":[["2026-04-01","2026-04-30"],["2026-06-01","2026-06-30"]]},{"no":"103","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/cool-scrub/","w":[["2026-04-01","2026-04-30"],["2026-06-01","2026-06-30"]]},{"no":"111","cat":"実績事例","url":"https://medical.onward-cd.co.jp/case/doai/","w":[["2026-03-01","2026-03-31"],["2026-05-01","2026-05-31"]]},{"no":"114","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/hospital-employee-turnover-rate/","w":[["2026-05-01","2026-05-31"],["2026-07-01","2026-07-31"]]},{"no":"122","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/hospital-branding/","w":[["2026-06-01","2026-06-30"],["2026-08-01","2026-08-31"]]},{"no":"132","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/raffiria-recommended-wear/","w":[["2026-07-01","2026-07-31"],["2026-09-01","2026-09-30"]]},{"no":"135","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/sdgs_what_hospitals_can_do/","w":[["2025-05-01","2025-05-31"],["2025-07-01","2025-07-31"]]},{"no":"136","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/improving_nurse_work_and_reducing_burden/","w":[["2025-05-01","2025-05-31"],["2025-07-01","2025-07-31"]]},{"no":"155","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/raffiria-recommended-scrub-pants/","w":[["2026-08-01","2026-08-31"],["2026-10-01","2026-10-31"]]},{"no":"161","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/hospital-uniforms-heat-management-measures/","w":[["2026-09-01","2026-09-30"],["2026-11-01","2026-11-30"]]},{"no":"165","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/long-lasting-scrub/","w":[["2026-10-01","2026-10-31"],["2026-12-01","2026-12-31"]]},{"no":"172","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/stable-supply-of-medical-uniforms/","w":[["2026-12-01","2026-12-31"],["2027-02-01","2027-02-28"]]},{"no":"198","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/nurse_turnover_rate/","w":[["2024-05-01","2024-05-31"],["2024-07-01","2024-07-31"]]},{"no":"199","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/shortage_of_human_resources/","w":[["2024-05-01","2024-05-31"],["2024-07-01","2024-07-31"]]},{"no":"200","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/5things_comfortable_workplace/","w":[["2024-06-01","2024-06-30"],["2024-08-01","2024-08-31"]]},{"no":"201","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/nurse_motivation_decline/","w":[["2024-07-01","2024-07-31"],["2024-09-01","2024-09-30"]]},{"no":"202","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/trust_relationship/","w":[["2024-07-01","2024-07-31"],["2024-09-01","2024-09-30"]]},{"no":"203","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/demand_white_coats/","w":[["2024-08-01","2024-08-31"],["2024-10-01","2024-10-31"]]},{"no":"204","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/custom_white_coat_order/","w":[["2024-08-01","2024-08-31"],["2024-10-01","2024-10-31"]]},{"no":"205","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/white_coat_heat_measures/","w":[["2024-08-01","2024-08-31"],["2024-10-01","2024-10-31"]]},{"no":"206","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/team_medical_care/","w":[["2024-09-01","2024-09-30"],["2024-11-01","2024-11-30"]]},{"no":"207","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/white_coat_size_points/","w":[["2024-10-01","2024-10-31"],["2024-12-01","2024-12-31"]]},{"no":"208","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/proper_washing_white_coats/","w":[["2024-10-01","2024-10-31"],["2024-12-01","2024-12-31"]]},{"no":"209","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/popular_medical_lab_coats/","w":[["2025-09-01","2025-09-30"],["2025-11-01","2025-11-30"]]},{"no":"210","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/key_points_for_successful_hospital_reconstruction/","w":[["2025-01-01","2025-01-31"],["2025-03-01","2025-03-31"]]},{"no":"211","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/types_of_lab_coats/","w":[["2025-02-01","2025-02-28"],["2025-04-01","2025-04-30"]]},{"no":"212","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/order_embroidered_lab_coat/","w":[["2025-02-01","2025-02-28"],["2025-04-01","2025-04-30"]]},{"no":"213","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/nurses_clothes_different_colors/","w":[["2025-03-01","2025-03-31"],["2025-05-01","2025-05-31"]]},{"no":"214","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/measures_to_prevent_see_through/","w":[["2025-04-01","2025-04-30"],["2025-06-01","2025-06-30"]]},{"no":"215","cat":"コラム","url":"https://medical.onward-cd.co.jp/column/nursing_work_style_reform/","w":[["2025-04-01","2025-04-30"],["2025-06-01","2025-06-30"]]},{"no":"218","cat":"実績事例","url":"https://medical.onward-cd.co.jp/case/md.shinshu-u/","w":[["2026-10-01","2026-10-31"],["2026-12-01","2026-12-31"]]}],"IS":[{"no":"2","cat":"実績事例","url":"https://solution.onward-cd.co.jp/case/aeon/","w":[["2024-05-01","2024-05-31"],["2024-07-01","2024-07-31"]]},{"no":"3","cat":"実績事例","url":"https://solution.onward-cd.co.jp/case/toyota/","w":[["2024-05-01","2024-05-31"],["2024-07-01","2024-07-31"]]},{"no":"4","cat":"実績事例","url":"https://solution.onward-cd.co.jp/case/happy_bag","w":[["2024-06-01","2024-06-30"],["2024-08-01","2024-08-31"]]},{"no":"5","cat":"実績事例","url":"https://solution.onward-cd.co.jp/case/fancl/","w":[["2024-06-01","2024-06-30"],["2024-08-01","2024-08-31"]]},{"no":"6","cat":"実績事例","url":"https://solution.onward-cd.co.jp/case/toyoko_inn/","w":[["2024-06-01","2024-06-30"],["2024-08-01","2024-08-31"]]},{"no":"7","cat":"実績事例","url":"https://solution.onward-cd.co.jp/case/felissimo/","w":[["2024-06-01","2024-06-30"],["2024-08-01","2024-08-31"]]},{"no":"8","cat":"実績事例","url":"https://solution.onward-cd.co.jp/case/fukoku/","w":[["2024-06-01","2024-06-30"],["2024-08-01","2024-08-31"]]},{"no":"9","cat":"実績事例","url":"https://solution.onward-cd.co.jp/case/ana/","w":[["2024-06-01","2024-06-30"],["2024-08-01","2024-08-31"]]},{"no":"72","cat":"コラム","url":"https://solution.onward-cd.co.jp/column/sales_promotion_reason_escape_4/","w":[["2026-03-01","2026-03-31"],["2026-05-01","2026-05-31"]]},{"no":"73","cat":"コラム","url":"https://solution.onward-cd.co.jp/column/lucky_bag_project_charm_implementation_points/","w":[["2026-05-01","2026-05-31"],["2026-07-01","2026-07-31"]]},{"no":"74","cat":"コラム","url":"https://solution.onward-cd.co.jp/column/success_stories_by_industry","w":[["2025-12-01","2025-12-31"],["2026-02-01","2026-02-28"]]},{"no":"75","cat":"コラム","url":"https://solution.onward-cd.co.jp/column/results_promotional_tools/","w":[["2026-04-01","2026-04-30"],["2026-06-01","2026-06-30"]]},{"no":"76","cat":"コラム","url":"https://solution.onward-cd.co.jp/column/coffret/","w":[["2026-04-01","2026-04-30"],["2026-06-01","2026-06-30"]]},{"no":"77","cat":"コラム","url":"https://solution.onward-cd.co.jp/column/ecovadis_acquisition/","w":[["2026-02-01","2026-02-28"],["2026-04-01","2026-04-30"]]},{"no":"83","cat":"実績事例","url":"https://solution.onward-cd.co.jp/case/meganetop/","w":[["2025-10-01","2025-10-31"],["2025-12-01","2025-12-31"]]},{"no":"84","cat":"実績事例","url":"https://solution.onward-cd.co.jp/case/takakibakery/","w":[["2025-11-01","2025-11-30"],["2026-01-01","2026-01-31"]]},{"no":"85","cat":"実績事例","url":"https://solution.onward-cd.co.jp/case/yakult_swallows/","w":[["2025-10-01","2025-10-31"],["2025-12-01","2025-12-31"]]},{"no":"86","cat":"実績事例","url":"https://solution.onward-cd.co.jp/case/aeon_carebears_promotion/","w":[["2025-10-01","2025-10-31"],["2025-12-01","2025-12-31"]]},{"no":"87","cat":"実績事例","url":"https://solution.onward-cd.co.jp/case/fujiofoodsystem/","w":[["2025-10-01","2025-10-31"],["2025-12-01","2025-12-31"]]},{"no":"88","cat":"実績事例","url":"https://solution.onward-cd.co.jp/case/pizzahut/","w":[["2025-10-01","2025-10-31"],["2025-12-01","2025-12-31"]]},{"no":"89","cat":"実績事例","url":"https://solution.onward-cd.co.jp/case/broncobilly/","w":[["2025-10-01","2025-10-31"],["2025-12-01","2025-12-31"]]},{"no":"90","cat":"実績事例","url":"https://solution.onward-cd.co.jp/case/takakibakery/","w":[["2025-11-01","2025-11-30"],["2026-01-01","2026-01-31"]]},{"no":"91","cat":"実績事例","url":"https://solution.onward-cd.co.jp/case/fancl_tricote/","w":[["2025-12-01","2025-12-31"],["2026-02-01","2026-02-28"]]},{"no":"96","cat":"コラム","url":"https://solution.onward-cd.co.jp/column/novelty-planning-guide","w":[["2025-10-01","2025-10-31"],["2025-12-01","2025-12-31"]]},{"no":"97","cat":"コラム","url":"https://solution.onward-cd.co.jp/column/ux-redesign","w":[["2025-10-01","2025-10-31"],["2025-12-01","2025-12-31"]]},{"no":"104","cat":"コラム","url":"https://solution.onward-cd.co.jp/column/brand-experience-store-design/","w":[["2026-04-01","2026-04-30"],["2026-06-01","2026-06-30"]]},{"no":"107","cat":"実績事例","url":"https://solution.onward-cd.co.jp/case/tenkaippin/","w":[["2026-01-01","2026-01-31"],["2026-03-01","2026-03-31"]]},{"no":"108","cat":"実績事例","url":"https://solution.onward-cd.co.jp/case/fancl-2/","w":[["2026-04-01","2026-04-30"],["2026-06-01","2026-06-30"]]},{"no":"109","cat":"実績事例","url":"https://solution.onward-cd.co.jp/case/carp/","w":[["2026-03-01","2026-03-31"],["2026-05-01","2026-05-31"]]},{"no":"110","cat":"実績事例","url":"https://solution.onward-cd.co.jp/case/bridgestone/","w":[["2026-04-01","2026-04-30"],["2026-06-01","2026-06-30"]]},{"no":"111","cat":"実績事例","url":"https://solution.onward-cd.co.jp/case/cocoichi/","w":[["2026-04-01","2026-04-30"],["2026-06-01","2026-06-30"]]},{"no":"113","cat":"コラム","url":"https://solution.onward-cd.co.jp/column/practical_knowledge_for_enterprise_companies/","w":[["2026-06-01","2026-06-30"],["2026-08-01","2026-08-31"]]},{"no":"118","cat":"コラム","url":"https://solution.onward-cd.co.jp/column/novelty-brand-experience-design","w":[["2026-05-01","2026-05-31"],["2026-07-01","2026-07-31"]]},{"no":"123","cat":"コラム","url":"https://solution.onward-cd.co.jp/column/novelty-design","w":[["2026-04-01","2026-04-30"],["2026-06-01","2026-06-30"]]},{"no":"142","cat":"コラム","url":"https://solution.onward-cd.co.jp/column/sales-promotion-merchandise-strategy/","w":[["2026-06-01","2026-06-30"],["2026-08-01","2026-08-31"]]},{"no":"160","cat":"コラム","url":"https://solution.onward-cd.co.jp/column/brand-goods-identity/","w":[["2026-08-01","2026-08-31"],["2026-10-01","2026-10-31"]]},{"no":"173","cat":"コラム","url":"https://solution.onward-cd.co.jp/column/brand-quality-control-thinking/","w":[["2026-09-01","2026-09-30"],["2026-11-01","2026-11-30"]]},{"no":"189","cat":"コラム","url":"https://solution.onward-cd.co.jp/column/brand-value-transmission-loss/","w":[["2026-10-01","2026-10-31"],["2026-12-01","2026-12-31"]]},{"no":"200","cat":"コラム","url":"https://solution.onward-cd.co.jp/column/sustainability_activities/","w":[["2024-07-01","2024-07-31"],["2024-09-01","2024-09-30"]]},{"no":"201","cat":"コラム","url":"https://solution.onward-cd.co.jp/column/sales_promotion_reason_escape_4/","w":[["2024-07-01","2024-07-31"],["2024-09-01","2024-09-30"]]},{"no":"202","cat":"コラム","url":"https://solution.onward-cd.co.jp/column/inner_branding_case_study/","w":[["2024-12-01","2024-12-31"],["2025-02-01","2025-02-28"]]},{"no":"203","cat":"コラム","url":"https://solution.onward-cd.co.jp/column/effect_of_staff_wear/","w":[["2024-11-01","2024-11-30"],["2025-01-01","2025-01-31"]]},{"no":"204","cat":"コラム","url":"https://solution.onward-cd.co.jp/column/lucky_bag_project_charm_implementation_points/","w":[["2025-03-01","2025-03-31"],["2025-05-01","2025-05-31"]]},{"no":"212","cat":"コラム","url":"https://solution.onward-cd.co.jp/column/promotional-goods-brand-touchpoint/","w":[["2026-11-01","2026-11-30"],["2027-01-01","2027-01-31"]]},{"no":"214","cat":"コラム","url":"https://solution.onward-cd.co.jp/column/insights-goods-3perspectives/","w":[["2026-11-01","2026-11-30"],["2027-01-01","2027-01-31"]]},{"no":"217","cat":"実績事例","url":"https://solution.onward-cd.co.jp/case/dennys","w":[["2026-11-01","2026-11-30"],["2027-01-01","2027-01-31"]]}]};
// ▲ KPIPAGE_TARGETS ▲
// ▲▲▲ コラム・実績事例の「ページ別の実績」の取得 ここまで ▲▲▲

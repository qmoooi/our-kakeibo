/**
 * ==========================================
 * 1. 設定情報
 * ==========================================
 * スクリプトプロパティから機密情報を取得します。
 * 公開時はこれらをプロジェクト設定から入力してください。
 */
const scriptProperties = PropertiesService.getScriptProperties();
const LINE_TOKEN      = scriptProperties.getProperty('LINE_TOKEN');
const GEMINI_API_KEY  = scriptProperties.getProperty('GEMINI_API_KEY');
const SPREADSHEET_ID  = scriptProperties.getProperty('SPREADSHEET_ID');
const SPREADSHEET_URL  = scriptProperties.getProperty('SPREADSHEET_URL');

// シート名の設定
const TEMPLATE_SHEET_NAME = 'テンプレ';
const RESULT_SHEET_NAME   = '精算';

// 家計簿のルール設定（ここを書き換えるだけでカスタマイズ可能）
const CATEGORIES = '食費, 日用品, 交際費, 交通費, 固定費, その他';
const PAYERS     = '花子, 太郎';

/**
 * LINEからのメッセージ受信（メインエントリポイント）
 */
function doPost(e) {
  const event = JSON.parse(e.postData.contents).events[0];
  if (!event || event.type !== 'message' || !event.message.text) return;

  const replyToken  = event.replyToken;
  const userMessage = event.message.text.trim();
  const userId      = event.source.userId;

  if (userMessage === "家計簿を入力する！") {
    sendLineReply(replyToken, "💰 分類 金額 名前 の順で送ってね！");
  } else if (userMessage.startsWith("精算")) { // ✨ 「精算 2026-01」などに対応
    handleSettlement(replyToken, userMessage);
  } else if (userMessage.startsWith("💰")) {
    handleExpenseInput(replyToken, userMessage, userId);
  } else if (userMessage.startsWith("エクセル")) {
    sendLineReply(replyToken, "ほい🐶\n"+SPREADSHEET_URL);
  }
}

/**
 * 2. 入力処理（支払日ベースでシートを自動決定）
 */
function handleExpenseInput(replyToken, userMessage, userId) {
  const now = new Date();
  const today = Utilities.formatDate(now, "JST", "yyyy/MM/dd");
  let data = null;
  let errorMsg = "";

  try {
    // A. AI解析（支払日・店名・分類を抽出）
    data = analyzeWithGemini(userMessage);
    if (!data.amount) throw new Error("Amount not found");
  } catch (err) {
    // B. AI失敗時のバックアップ解析（手動入力ルールに従う）
    errorMsg = err.toString();
    const parts = userMessage.replace(/　/g, " ").split(" ").filter(p => p !== "");
    data = {
      date: today,
      category: parts[1] || "未分類",
      amount: parseInt(parts[2] ? parts[2].replace(/[^0-9]/g, "") : "0"),
      payer: parts[3] || "未指定",
      item: "手動入力"
    };
  }

  // 金額が正しく取得できた場合のみ保存
  if (data.amount > 0) {
    // 支払日から保存先シート名を決定（例: "2026/02/22" -> "2026-02"）
    const dateStr = data.date || today;
    const sheetName = dateStr.substring(0, 7).replace(/\//g, "-"); 
    
    const targetSheet = getOrCreateSheet(sheetName);
    saveToSheet(targetSheet, data, userId, errorMsg);
    
    const status = errorMsg ? "⚠️ 直通保存" : "✅ AI保存";
    const itemInfo = data.item && data.item !== "手動入力" ? ` (${data.item})` : "";
    sendLineReply(replyToken, `${status}\n──────────\n📅 支払日：${dateStr}\n📂 分類：${data.category}${itemInfo}\n💰 金額：${data.amount.toLocaleString()}円\n👤 支払：${data.payer}`);
  } else {
    // 解析に完全に失敗した場合、エラーログを当月シートに残す
    const currentSheetName = today.substring(0, 7).replace(/\//g, "-");
    const currentSheet = getOrCreateSheet(currentSheetName);
    saveToSheet(currentSheet, {}, userId, `Error: ${userMessage} / ${errorMsg}`);
    sendLineReply(replyToken, "🚨 入力を読み取れませんでした。「💰 分類 金額 名前」の順で送ってみてね。");
  }
}

/**
 * 3. シートを取得、なければ【テンプレをコピーして】新規作成
 */
function getOrCreateSheet(sheetName) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(sheetName);
  
  if (!sheet) {
    const template = ss.getSheetByName(TEMPLATE_SHEET_NAME);
    if (template) {
      // テンプレをコピーしてシート名を月次にする
      sheet = template.copyTo(ss).setName(sheetName);
      // 新しいシートを左から2番目に配置（精算シートの次など）
      ss.setActiveSheet(sheet);
      ss.moveActiveSheet(2);
    } else {
      // テンプレがない場合の最小構成フォールバック
      sheet = ss.insertSheet(sheetName);
      const header = ["入力日", "支払日", "分類", "金額", "お店", "メモ", "支払者", "エラーメッセージ", "ユーザID"];
      sheet.getRange(1, 1, 1, header.length).setValues([header]);
      sheet.setFrozenRows(1);
    }
  }
  return sheet;
}

/**
 * 4. データ保存（スプレッドシートへの書き込み）
 */
function saveToSheet(sheet, data, userId, error) {
  sheet.appendRow([
    new Date(),          // A: 入力日
    data.date || "",     // B: 支払日
    data.category || "", // C: 分類
    data.amount || "",   // D: 金額
    data.item || "",     // E: お店（AI抽出）
    data.memo || "",     // F: メモ
    data.payer || "",    // G: 支払者
    error || "",         // H: エラーメッセージ
    userId || ""         // I: ユーザID
  ]);
}

/**
 * 5. 精算表示
 */
function handleSettlement(replyToken, userMessage) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(RESULT_SHEET_NAME);
    
    // 全データ取得（A列の月リストを基準にする）
    const data = sheet.getDataRange().getValues();
    
    // メッセージから検索キーワードを取得（例：「2026-02」）
    const parts = userMessage.split(/[\s　]+/);
    const targetMonth = (parts.length > 1 && parts[1].match(/^\d{4}-\d{2}$/)) 
      ? parts[1] 
      : Utilities.formatDate(new Date(), "JST", "yyyy-MM");

    let resultMessage = "";

    // シートの2行目から順にA列をチェックして、一致する行を探す
    for (let i = 1; i < data.length; i++) {
      // スプレッドシート側が日付形式の場合を考慮して文字列で比較
      const rowMonth = Utilities.formatDate(new Date(data[i][0]), "JST", "yyyy-MM");
      
      if (rowMonth === targetMonth) {
        resultMessage = data[i][6]; // G列（インデックス6）を取得
        break;
      }
    }

    if (!resultMessage) {
      sendLineReply(replyToken, `📊 ${targetMonth} のデータは精算シートに見当たりませんでした。`);
      return;
    }
    
    sendLineReply(replyToken, resultMessage);

  } catch (e) {
    sendLineReply(replyToken, "精算データの検索に失敗しました。");
  }
}
/**
 * 6. Gemini API による解析
 */
function analyzeWithGemini(text) {
  const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash-lite:generateContent?key=${GEMINI_API_KEY}`;
  const today = Utilities.formatDate(new Date(), "JST", "yyyy/MM/dd");
  
  const prompt = `家計簿メッセージから情報を抽出してください。JSON形式 {"date":"yyyy/MM/dd", "category":"分類名", "amount":数値, "item":"店名や内容", "payer":"支払者名", "memo":"備考"} で返して。
  日付指定なしは ${today}。分類は(${CATEGORIES})から、支払者は(${PAYERS})から選択。メッセージ: ${text}`;

  const payload = {
    "contents": [{ "parts": [{ "text": prompt }] }],
    "generationConfig": { "responseMimeType": "application/json" }
  };

  const response = UrlFetchApp.fetch(url, { "method": "post", "contentType": "application/json", "payload": JSON.stringify(payload) });
  return JSON.parse(JSON.parse(response.getContentText()).candidates[0].content.parts[0].text);
}

/**
 * 7. LINE Messaging API による返信
 */
function sendLineReply(token, text) {
  const url = 'https://api.line.me/v2/bot/message/reply';
  UrlFetchApp.fetch(url, {
    'method': 'post',
    'headers': {
      'Content-Type': 'application/json',
      'Authorization': `Bearer ${LINE_TOKEN}`
    },
    'payload': JSON.stringify({ 'replyToken': token, 'messages': [{ 'type': 'text', 'text': text }] })
  });
}
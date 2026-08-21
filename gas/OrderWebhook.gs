/**
 * product.html（テスト用ダミーECサイト）から送信される注文Webhookを受け取り、
 *   1. スプレッドシートに注文データを1行ずつ追記
 *   2. 「在庫表」シートのSKUが一致する行のH列（在庫数）から注文数量を減算
 * するサンプルスクリプト。
 *
 * セットアップ手順:
 *   1. 対象スプレッドシート（在庫表を含むもの）を開き、
 *      拡張機能 > Apps Script を開いてこのファイルの内容を貼り付ける
 *   2. 保存後、「デプロイ」>「新しいデプロイ」>種類「ウェブアプリ」を選択
 *        - 次のユーザーとして実行: 自分
 *        - アクセスできるユーザー: 全員
 *      でデプロイし、発行されたウェブアプリURLをコピーする
 *   3. product.html の右上の歯車アイコン（連携・設定）を開き、
 *      コピーしたURLを「Webhook URL」欄に貼り付けて保存する
 *   4. 商品ページで実際にテスト注文を行い、
 *        ・「注文データ」シートに行が追加される
 *        ・「在庫表」シートのH列（在庫数）が注文数量ぶん減っている
 *      ことを確認する
 *
 * 前提とする「在庫表」シートの構成:
 *   A列: SKU / 品番（例: BASIC-TEE）
 *   H列: 在庫数
 *
 * 注意:
 *   ブラウザ側は mode:'no-cors' で送信するためレスポンスを読み取れません。
 *   届いているかどうかは、このスプレッドシート側で確認してください。
 *   在庫数は注文数量より少ない場合でもそのまま減算します（マイナス在庫を許容）。
 */

const SPREADSHEET_ID = '1vqQ21Ov2c3HStCeNt48VT1iNWYT58L7zPR67k_yb2Oo';

const ORDER_SHEET_NAME = '注文データ';
// 注文1件につき、商品バリエーション（カラー×サイズ）ごとに1行を書き込む。
// 数量列＝その行（バリエーション）の数量、合計数量列＝注文全体の合計数量（全行で同じ値）。
const ORDER_HEADERS = [
  '受信日時', '注文番号', '注文日時', '氏名', 'メールアドレス', '郵便番号', '電話番号', '住所',
  '支払い方法', '商品名', 'カラー', 'サイズ', 'SKU', '数量', '合計数量', '小計', '送料', '合計', '在庫連携結果', 'raw JSON'
];

const STOCK_SHEET_NAME = '在庫表';
const STOCK_SKU_COL = 1; // A列
const STOCK_QTY_COL = 8; // H列
const STOCK_HEADER_ROWS = 1;

function doPost(e) {
  try {
    const raw = e && e.postData ? e.postData.contents : '';
    const data = JSON.parse(raw);

    // 疎通確認用の ping はスプレッドシートに書き込まず、正常応答のみ返す
    if (data.type === 'ping') {
      return jsonResponse({ ok: true, message: 'pong' });
    }

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const items = data.items || [];

    const stockResult = deductStock(ss, items);
    appendOrderRow(ss, data, raw, stockResult);

    return jsonResponse({ ok: true, stock: stockResult });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}

/**
 * 「在庫表」シートでSKUが一致する行のH列（在庫数）から数量を減算する。
 * 同時アクセスによる二重更新を避けるためロックを取得する。
 * @return {Array} 各明細ごとの結果ログ（{sku, qty, found, before, after}）
 */
function deductStock(ss, items) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = ss.getSheetByName(STOCK_SHEET_NAME);
    if (!sheet) {
      return items.map(function (it) {
        return { sku: it.sku, qty: it.qty, found: false, error: '「' + STOCK_SHEET_NAME + '」シートが見つかりません' };
      });
    }

    const lastRow = sheet.getLastRow();
    const skuValues = lastRow > STOCK_HEADER_ROWS
      ? sheet.getRange(STOCK_HEADER_ROWS + 1, STOCK_SKU_COL, lastRow - STOCK_HEADER_ROWS, 1).getValues()
      : [];

    const results = [];
    items.forEach(function (it) {
      let rowIndex = -1;
      for (let i = 0; i < skuValues.length; i++) {
        if (String(skuValues[i][0]).trim() === String(it.sku).trim()) {
          rowIndex = STOCK_HEADER_ROWS + 1 + i;
          break;
        }
      }
      if (rowIndex === -1) {
        results.push({ sku: it.sku, qty: it.qty, found: false });
        return;
      }
      const qtyCell = sheet.getRange(rowIndex, STOCK_QTY_COL);
      const before = Number(qtyCell.getValue()) || 0;
      const after = before - Number(it.qty || 0);
      qtyCell.setValue(after);
      results.push({ sku: it.sku, qty: it.qty, found: true, row: rowIndex, before: before, after: after });
    });
    return results;
  } finally {
    lock.releaseLock();
  }
}

function appendOrderRow(ss, data, raw, stockResult) {
  const sheet = getOrCreateOrderSheet(ss);
  const items = data.items || [];
  const receivedAt = new Date();

  const totalQty = items.reduce(function (sum, it) {
    return sum + (Number(it.qty) || 0);
  }, 0);

  const commonFields = [
    receivedAt,
    data.orderId || '',
    data.orderDate || '',
    data.customer ? data.customer.name : '',
    data.customer ? data.customer.email : '',
    data.customer ? data.customer.zip : '',
    data.customer ? data.customer.phone : '',
    data.customer ? data.customer.address : '',
    data.paymentMethod || ''
  ];

  // 商品バリエーション（カラー×サイズ）ごとに1行ずつ書き込む
  items.forEach(function (it, i) {
    const r = stockResult[i];
    const stockText = !r ? '' : (!r.found ? r.sku + ': 該当行なし' : r.before + ' → ' + r.after);

    sheet.appendRow(
      commonFields.concat([
        it.name || '',
        it.color || '',
        it.size || '',
        it.sku || '',
        it.qty || 0,
        totalQty,
        data.subtotal || 0,
        data.shipping || 0,
        data.total || 0,
        stockText,
        raw
      ])
    );
  });
}

function getOrCreateOrderSheet(ss) {
  let sheet = ss.getSheetByName(ORDER_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(ORDER_SHEET_NAME);
    sheet.appendRow(ORDER_HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/**
 * 注文書（承認付き）用 Apps Script（試作）
 *
 * 設置方法（1回だけ）:
 *  1. スプレッドシート「注文書（承認付き）【試作】」を開く
 *  2. 上のメニュー [拡張機能] > [Apps Script] を開く
 *  3. 開いた画面の code.gs の中身をすべて消し、このファイルの内容を全部貼り付ける
 *  4. 下の CONFIG（承認者のメールアドレス・資材のメールアドレス）を書き換える
 *  5. 保存ボタン（フロッピーのアイコン）を押す
 *  6. スプレッドシートに戻ってページを再読み込みする
 *  7. 初めて動くとき、Google アカウントへの許可を求められます
 *     （メール送信とシート操作の許可です。「許可」を押してください）
 *
 * 仕組み:
 *  ・注文台帳の K列（ステータス）は「下書き → 承認待ち → 承認済み → 発注済み → 入荷済み」の順にだけ進みます
 *  ・承認は対面（アナログ）で行います。承認者が確認してから、だれかが K列を「承認済み」にします。
 *    スクリプトは順序だけをチェックし、だれが操作したかは判別しません。
 *    （共有PCで同じアカウントを使うため、メールアドレスでは本人確認ができません）
 *  ・「承認済み」には「承認待ち」からしか進めません
 *  ・「発注済み」には「承認済み」を経由していないと進めません
 *    （ただし「承認ルール」シートの C列が「可」の発注者は、承認なしで発注できます）
 *  ・「入荷済み」には「発注済み」からしか進めません
 *  ・承認依頼（承認待ち）のメールは、資材と承認者全員に届きます
 *    （承認者のメールアドレスが登録されていないときは、資材にだけ届きます）
 *  ・下書き以外の行は、注文内容を変更できません（承認後に内容が変わるのを防ぐ）。
 *    変えられるのはステータス（K列）・入荷予定日（M列）・入荷済みチェック（N列）だけです。
 *    修正したいときはステータスを「下書き」に戻してから直します。
 *    下書き以外で内容を変えようとすると、元に戻して警告を出します
 *  ・「承認済み」になったときに L列（承認日時）に日時が入ります
 *  ・型式を入れると、名称・メーカー・単位が空のときだけ型式マスタの履歴から自動で入ります
 *    （名称は型式マスタの A列。型式キーに品名が入っているものから取り出したもので、
 *     品名がない型式は空欄のままです。型式の前後の空白も取ります。
 *     プルダウンの表示文字列が入っていたら型式だけ残します）
 *  ・「発注済み」になったとき、新しい型式は型式マスタへ自動で登録されます
 *    （すでにある型式は注文回数が+1されます。メーカー・単位はマスタが空欄のときだけ補います。
 *     型式のプルダウンの範囲は B2:B2000 まで広げてあるので、登録された型式は次から選べます）
 *  ・ステータスが「入荷済み」になると、その行は「入荷済みリスト」へ自動で移ります
 *    （注文台帳からは消えます。入荷済みリストは注文台帳と同じ並び・色で、編集できません。
 *     入荷済みリストを触ろうとすると元に戻して警告を出します）
 *  ・Googleフォーム「注文フォーム（承認付き）」からも注文できます
 *    （アカウントなしで送信できます。回答は onFormSubmit で注文台帳の空き行へ
 *     「下書き」として入り、資材にメールで知らせます。
 *     フォームと注文台帳をつなぐには、runLinkForm() を Apps Script で1回だけ実行します。
 *     フォームの型式は注文台帳と同じプルダウン（型式マスタの549件＋その他）。
 *     一覧にない型式は「一覧にない型式」の欄へ入れる。
 *     フォームのプルダウンは型式マスタと自動では連動しない（増えたら更新が必要））
 *  ・発注者が入力する列は C〜I（名称・型式・メーカー・数量・単位・発注者・備考）です。
 *    備考は発注者（H列）の右隣の I列にあります
 *  ・GitHub Pages 版ポータル（帯なし・高速）用の JSON API もある
 *    （doGet?action=list で一覧を JSON/JSONP で返し、doPost で書き込む。
 *     一覧は 300 秒キャッシュし、書き込み時にキャッシュを消す。
 *     画面は github-pages/index.html を GitHub Pages に置く）
 */

// ===== 設定：ここだけ書き換えてください =====
const CONFIG = {
  SHIZAI_EMAIL: 'sankishizai@gmail.com', // 資材の通知先（要確認）
  // 承認者の名前 → メールアドレス。Google アカウントのメールアドレスを入れます。
  // 「承認ルール」シートの E列にメールアドレスを入れた場合は、そちらが優先されます。
  APPROVER_EMAIL: {
    // 例: '平澤': 'hirasawa@sanki-d.co.jp',
  },
};
// ===========================================

const SHEET_ORDER = '注文台帳';
const SHEET_ARRIVED = '入荷済みリスト';
const FORM_ID = '18HrF1wcoyA2adCEz_mSMev1GB1vcBmFReJCiovKTq4w'; // 注文フォーム（Googleフォーム）のID
const SHEET_RULE = '承認ルール';
const SHEET_CONFIG = '設定・通知';
const COL_STATUS = 11;   // K ステータス
const COL_APPROVER = 10; // J 承認者
const COL_APPROVED_AT = 12; // L 承認日時
const COL_ORDERER = 8;   // H 発注者
const COL_REMARK = 9;    // I 備考
const COL_MODEL = 4;     // D 型式
const COL_NAME = 3;      // C 名称
const COL_MAKER = 5;     // E メーカー
const COL_UNIT = 7;      // G 単位
const COL_CHECK = 15;    // O 整合性チェック
const COL_ORDER_DATE = 2;  // B 注文日
const COL_ARRIVED = 14;    // N 入荷済み
const COL_ARRIVED_DATE = 20; // T 入荷日
const COL_ETA = 13;        // M 入荷予定日
const COL_MAKER_NORM = 21; // U メーカー（正規化）
const SHEET_MODEL = '型式マスタ';
// 数式の列（A・J・O・P・Q・R・S・U）
const FORMULA_COLS = [1, 10, 15, 16, 17, 18, 19, 21];
// 数式のひな形（{r} は行番号）。上の行からコピーするのではなく、ここから直接書き込む。
// 行を消して数式がなくなったときでも、型式を入れ直せば復活する。3行目でも使える。
const FORMULA_TEMPLATES = {
  1: '="注文-"&TEXT(ROW()-2,"0000")',
  10: '=IF(H{r}="","",IFERROR(IF(VLOOKUP(H{r},承認ルール!$A:$C,3,FALSE)="可","承認不要","可の7人のいずれか"),"未設定"))',
  15: '=IFERROR(LET(d,D{r},m,IFERROR(VLOOKUP(d,\'型式マスタ\'!B:C,2,FALSE),""),mm,IF(m="","",IFERROR(VLOOKUP(m,\'メーカー別名\'!A:B,2,FALSE),m)),IF(d="","",IF(ISNA(MATCH(d,\'型式マスタ\'!B:B,0)),"新規：履歴なし（要確認）",IF(G{r}="","単位なし",IF(AND(m<>"",mm<>U{r}),"要確認：メーカー不一致",IF(AND(S{r}<>"",S{r}<>U{r}),"要確認：メーカー不一致（在庫）","OK")))))),"エラー")',
  16: '=IFERROR(VLOOKUP(D{r},\'在庫マスタ\'!A:D,4,FALSE),"")',
  17: '=IF(D{r}="","",HYPERLINK("https://www.monotaro.com/s/?q="&ENCODEURL(D{r}),"モノタロウ"))',
  18: '=IF(D{r}="","",HYPERLINK("https://www.misumi-ec.com/vona2/result/?Keyword="&ENCODEURL(D{r}),"ミスミ"))',
  19: '=IFERROR(VLOOKUP(D{r},\'在庫マスタ\'!A:B,2,FALSE),"")',
  21: '=IFERROR(VLOOKUP(E{r},\'メーカー別名\'!A:B,2,FALSE),E{r})'
};

const FLOW = ['下書き', '承認待ち', '承認済み', '発注済み', '入荷済み', 'キャンセル'];

function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  // 入荷済みリストは自動で作られる一覧で、編集できない。触ったら元に戻す。
  if (sheet.getName() === SHEET_ARRIVED) {
    const aRow = e.range.getRow();
    const aCol = e.range.getColumn();
    const aSingle = e.range.getNumRows() === 1 && e.range.getNumColumns() === 1;
    if (aSingle) {
      if (aCol === 17 || aCol === 18) {
        // モノタロウ・ミスミのリンクは数式なので、数式を立て直す
        const url = aCol === 17
          ? 'https://www.monotaro.com/s/?q='
          : 'https://www.misumi-ec.com/vona2/result/?Keyword=';
        const label = aCol === 17 ? 'モノタロウ' : 'ミスミ';
        e.range.setFormula('=IF(D' + aRow + '="","",HYPERLINK("' + url + '"&ENCODEURL(D' + aRow + '),"' + label + '"))');
      } else if (e.oldValue !== undefined) {
        e.range.setValue(e.oldValue);
      } else {
        e.range.setValue('');
      }
    }
    SpreadsheetApp.getActiveSpreadsheet().toast(
      aSingle ? '入荷済みリストは編集できません。入荷した注文は注文台帳のステータスを「入荷済み」にすると自動でここに移ります。'
              : '入荷済みリストは編集できません。Ctrl+Z で元に戻してください。', '注文書', 8);
    return;
  }
  if (sheet.getName() !== SHEET_ORDER) return;
  const row = e.range.getRow();
  if (row < 3) return; // 1行目は説明、2行目は見出し
  const col = e.range.getColumn();
  const nRows = e.range.getNumRows();
  const nCols = e.range.getNumColumns();
  const single = nRows === 1 && nCols === 1;
  // 下書き以外の行は、注文内容を変更できない（承認後に内容が変わるのを防ぐ）。
  // 変えられるのはステータス（K列）・入荷予定日（M列）・入荷済みチェック（N列）だけ。
  // 修正したいときはステータスを「下書き」に戻してから直します。
  // 複数行の貼り付けのときは、範囲内のすべての行を調べる。
  if (col !== COL_STATUS && col !== COL_ETA && col !== COL_ARRIVED) {
    let locked = false;
    for (let r = row; r < row + nRows; r++) {
      const st = sheet.getRange(r, COL_STATUS).getValue();
      if (st && st !== '下書き') { locked = true; break; }
    }
    if (locked) {
      if (single) {
        if (FORMULA_COLS.indexOf(col) >= 0) {
          // 数式の列は、ひな形から立て直す
          const t = FORMULA_TEMPLATES[col];
          if (t) e.range.setFormula(t.replace(/\{r\}/g, row));
          else if (e.oldValue !== undefined) e.range.setValue(e.oldValue);
          else e.range.setValue('');
        } else if (e.oldValue !== undefined) {
          e.range.setValue(e.oldValue);
        } else {
          e.range.setValue('');
        }
      }
      SpreadsheetApp.getActiveSpreadsheet().toast(
        single ? '下書き以外の行は変更できません。修正するときはステータスを「下書き」に戻してください。'
               : '下書き以外の行は変更できません。Ctrl+Z で元に戻してください。', '注文書', 8);
      return;
    }
  }
  // 型式が入った行は、数式の列を立て直し、名称・メーカー・単位を型式マスタから自動で入れる。
  // 複数行の貼り付けのときは、範囲内のすべての行を1行ずつ処理する。
  if (col <= COL_MODEL && COL_MODEL < col + nCols) {
    const dVals = sheet.getRange(row, COL_MODEL, nRows, 1).getValues();
    for (let i = 0; i < nRows; i++) {
      if (dVals[i][0]) processModelRow_(sheet, row + i, dVals[i][0]);
    }
    invalidatePortalCache_();
  }
  // 入荷済み：チェックを入れた日を入荷日に自動で入れる。チェックを外したら入荷日を消す
  if (col === COL_ARRIVED) {
    if (e.value === true || e.value === 'TRUE') {
      if (!sheet.getRange(row, COL_ARRIVED_DATE).getValue()) sheet.getRange(row, COL_ARRIVED_DATE).setValue(new Date());
    } else {
      sheet.getRange(row, COL_ARRIVED_DATE).setValue('');
    }
  }
  // ステータスの変更だけをここから先で扱う
  if (col !== COL_STATUS) { invalidatePortalCache_(); return; }
  const newStatus = e.value;
  const oldStatus = e.oldValue;
  if (!newStatus || newStatus === oldStatus) return;
  if (FLOW.indexOf(newStatus) < 0) { revert_(e, oldStatus, 'ステータスは一覧から選んでください。'); return; }
  // 承認は対面で行うため、だれが操作したかはチェックしない。順序だけを守る。
  if (newStatus === '承認済み') {
    if (oldStatus !== '承認待ち') { revert_(e, oldStatus, '「承認済み」には「承認待ち」からしか進めません。'); return; }
    sheet.getRange(row, COL_APPROVED_AT).setValue(new Date());
  }
  if (newStatus === '発注済み') {
    // 承認なしで発注できるのは「承認ルール」シートの C列が「可」の発注者だけ。
    // それ以外は「承認済み」を経由していないと発注できない。
    const orderer = sheet.getRange(row, COL_ORDERER).getValue();
    const canSkip = ruleFor_(String(orderer)).canSkip;
    if (oldStatus !== '承認済み' && !canSkip) { revert_(e, oldStatus, '承認されていません。「承認済み」になってから発注してください。'); return; }
    // 発注が確定したので、型式を型式マスタへ登録する
    registerModel_(sheet, row);
  }
  if (newStatus === '入荷済み') {
    if (oldStatus !== '発注済み') { revert_(e, oldStatus, '「入荷済み」には「発注済み」からしか進めません。'); return; }
  }
  if (newStatus === '承認待ち' && oldStatus !== '下書き' && oldStatus !== '承認待ち') {
    revert_(e, oldStatus, '「承認待ち」には下書きからしか戻せません。'); return;
  }
  notify_(sheet, row, oldStatus, newStatus);
  invalidatePortalCache_();
  // 入荷済みになったら、その行を入荷済みリストへ移す（注文台帳からは消える）
  if (newStatus === '入荷済み') archiveRow_(sheet, row);
}

// 型式が入った行の処理（1行分）。数式の列がまだなければひな形から立て直し、
// 型式の前後の空白を取り、名称・メーカー・単位を型式マスタから自動で入れる。
// 注文日が空なら当日を入れる。複数行の貼り付けのときは、onEdit が範囲内のすべての行でこれを呼ぶ。
function processModelRow_(sheet, r, raw) {
  if (!sheet.getRange(r, 1).getFormula()) copyFormulas_(sheet, r);
  let model = String(raw).trim();
  if (model.indexOf(' ｜ ') >= 0) model = model.split(' ｜ ')[0].trim();
  if (model !== String(raw)) sheet.getRange(r, COL_MODEL).setValue(model);
  fillFromMaster_(sheet, r, model);
  // 注文日：型式を入れた日を自動で入れる（空のときだけ。手で入れた日付は上書きしない）
  if (!sheet.getRange(r, COL_ORDER_DATE).getValue()) {
    sheet.getRange(r, COL_ORDER_DATE).setValue(new Date());
  }
}

// 名称・メーカー・単位を型式マスタの履歴から自動で入れる。
// マスタにある型式：空欄または「該当なし」のセルにマスタの値を入れる。
// マスタにない型式：空欄または「該当なし」の名称・メーカーに「該当なし」を入れる（単位は空欄のまま）。
function fillFromMaster_(sheet, row, model) {
  // 型式が空のときは「該当なし」を書かない（型式を消しただけで名称・メーカーが
  // 「該当なし」になるのを防ぐ）。該当なしは、型式が入っているのにマスタにないときだけ。
  if (!String(model || '').trim()) return;
  const hist = lookupModel_(model);
  if (hist) {
    const name = sheet.getRange(row, COL_NAME).getValue();
    if (!name || name === '該当なし') sheet.getRange(row, COL_NAME).setValue(hist.name);
    const maker = sheet.getRange(row, COL_MAKER).getValue();
    if (!maker || maker === '該当なし') sheet.getRange(row, COL_MAKER).setValue(hist.maker);
    const unit = sheet.getRange(row, COL_UNIT).getValue();
    if (!unit || unit === '該当なし') sheet.getRange(row, COL_UNIT).setValue(hist.unit);
  } else {
    const name = sheet.getRange(row, COL_NAME).getValue();
    if (!name || name === '該当なし') sheet.getRange(row, COL_NAME).setValue('該当なし');
    const maker = sheet.getRange(row, COL_MAKER).getValue();
    if (!maker || maker === '該当なし') sheet.getRange(row, COL_MAKER).setValue('該当なし');
  }
}

// 型式マスタから型式を引く。{ name, maker, unit } を返す。なければ null。
// 型式マスタの列：A名称・B型式キー・Cメーカー・D単位・E注文回数。
// 完全一致がなければ、型式を含むマスタの行を探す
// （「TA0.34-10TQ」と打っても、マスタの「フェルール端子 TA0.34-10TQ」から拾える）。
// 完全一致の行に名称がないときは、型式を含む行の名称を使う。
function lookupModel_(model) {
  if (!model) return null;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const m = ss.getSheetByName('型式マスタ');
  if (!m) return null;
  const vals = m.getRange(2, 1, m.getLastRow() - 1, 5).getValues();
  const key = String(model).trim();
  let found = null;
  for (const r of vals) {
    if (String(r[1] || '').trim() === key) { found = { name: r[0] || '', maker: r[2] || '', unit: r[3] || '' }; break; }
  }
  if (found) {
    // マスタのメーカーが「該当なし」のときは、空欄と同じ扱いにする
    if (found.maker === '該当なし') found.maker = '';
    if (!found.name) {
      for (const r of vals) {
        if (String(r[1] || '').indexOf(key) >= 0 && r[0]) { found.name = r[0]; break; }
      }
    }
    return found;
  }
  for (const r of vals) {
    if (String(r[1] || '').indexOf(key) >= 0) {
      const m2 = { name: r[0] || '', maker: r[2] || '', unit: r[3] || '' };
      if (m2.maker === '該当なし') m2.maker = '';
      return m2;
    }
  }
  return null;
}

// 発注された型式を型式マスタへ登録する（新規なら追加、あれば注文回数を+1）。
// メーカー・単位はマスタが空欄のときだけ補う。発注済みのときだけ呼ぶ。
// 入力ミスやテスト行がマスタに入るのを防ぐため、型式を入れた時点では登録しない。
function registerModel_(sheet, row) {
  const model = String(sheet.getRange(row, COL_MODEL).getValue() || '').trim();
  if (!model) return;
  let maker = String(sheet.getRange(row, COL_MAKER_NORM).getValue() || sheet.getRange(row, COL_MAKER).getValue() || '').trim();
  if (maker === '該当なし') maker = ''; // 「該当なし」はマスタに登録しない
  let unit = String(sheet.getRange(row, COL_UNIT).getValue() || '').trim();
  if (unit === '該当なし') unit = '';
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const m = ss.getSheetByName(SHEET_MODEL);
  if (!m) return;
  const last = m.getLastRow();
  const vals = m.getRange(2, 1, last - 1, 5).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (String(vals[i][1] || '').trim() === model) {
      m.getRange(i + 2, 5).setValue((Number(vals[i][4]) || 0) + 1);
      if ((!vals[i][2] || vals[i][2] === '該当なし') && maker) m.getRange(i + 2, 3).setValue(maker);
      if ((!vals[i][3] || vals[i][3] === '該当なし') && unit) m.getRange(i + 2, 4).setValue(unit);
      invalidatePortalCache_();
      return;
    }
  }
  // 新規：末尾に追加（名称は型式キーから品名を抜き出す）
  m.appendRow([extractName_(model), model, maker, unit, 1]);
  invalidatePortalCache_();
}

// 型式キーから品名らしい部分を抜き出す（「フェルール端子 TA0.34-10TQ」→「フェルール端子」）。
// 品名がない型式は '' を返す。
function extractName_(key) {
  const s = String(key || '').replace(/[（(][^）)]*[）)]/g, ' ');
  const toks = s.split(/[ 　]+/).filter(function (t) { return t; });
  const parts = [];
  for (const t of toks) {
    if (/\d/.test(t)) break;
    if (/^[A-Z0-9\-./×Φ#()]+$/.test(t) && t.length >= 2) break;
    if (t.indexOf('No.') === 0) break;
    parts.push(t);
  }
  const name = parts.join('');
  return /[ぁ-んァ-ン一-鿿]/.test(name) ? name : '';
}

// 「承認ルール」シートから発注者の行を調べる。{ approver, email, canSkip } を返す。
// canSkip は C列が「可」のときだけ true（承認なしで発注できる発注者）。
function ruleFor_(name) {
  const out = { approver: '', email: '', canSkip: false };
  if (!name || name === '未設定') return out;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rule = ss.getSheetByName(SHEET_RULE);
  if (rule) {
    const vals = rule.getRange(2, 1, rule.getLastRow() - 1, 5).getValues();
    for (const r of vals) {
      if (String(r[0]).trim() === name) {
        out.approver = String(r[1] || '').trim();
        if (r[4]) out.email = String(r[4]).trim();
        out.canSkip = String(r[2] || '').trim() === '可';
        break;
      }
    }
  }
  return out;
}

// 承認者（承認ルールで C列が「可」の人）のメールアドレス一覧を返す。
// 承認待ちのメール通知用。E列が優先。E列が空の人は CONFIG.APPROVER_EMAIL の名前→メール対応表を見る。
function approverEmails_() {
  const out = [];
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rule = ss.getSheetByName(SHEET_RULE);
  if (rule) {
    const vals = rule.getRange(2, 1, rule.getLastRow() - 1, 5).getValues();
    for (const r of vals) {
      if (String(r[2] || '').trim() !== '可') continue;
      const name = String(r[0] || '').trim();
      let email = String(r[4] || '').trim();
      if (!email && CONFIG.APPROVER_EMAIL[name]) email = CONFIG.APPROVER_EMAIL[name];
      if (email && out.indexOf(email) < 0) out.push(email);
    }
  }
  return out;
}

// ステータスが「入荷済み」になった行を「入荷済みリスト」へ移す。
// 値をコピーしてから注文台帳の行を消す。入荷済みリストの行は値だけ（数式は残さない）で、
// モノタロウ・ミスミのリンクだけ数式で立て直す。
function archiveRow_(sheet, row) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dest = ss.getSheetByName(SHEET_ARRIVED);
  if (!dest) return;
  const vals = sheet.getRange(row, 1, 1, 21).getValues()[0];
  vals[10] = '入荷済み';
  vals[13] = true;
  if (!vals[19]) vals[19] = new Date();
  const destRow = dest.getLastRow() + 1;
  vals[16] = '=IF(D' + destRow + '="","",HYPERLINK("https://www.monotaro.com/s/?q="&ENCODEURL(D' + destRow + '),"モノタロウ"))';
  vals[17] = '=IF(D' + destRow + '="","",HYPERLINK("https://www.misumi-ec.com/vona2/result/?Keyword="&ENCODEURL(D' + destRow + '),"ミスミ"))';
  dest.getRange(destRow, 1, 1, 21).setValues([vals]);
  sheet.deleteRow(row);
  invalidatePortalCache_();
}

// 注文台帳の空き行（型式が空の行）へ「下書き」として1件入れる。入れた行番号を返す。
// フォーム（onFormSubmit）とポータルの新規注文で共通で使う。メールは送らない
// （フォーム側は onFormSubmit が別に送る。ポータルからの追加はシートに直接書くのと同じで送らない）。
// 空き行がない・型式がないときは 0 を返す。
function insertDraft_(f) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_ORDER);
  if (!sheet) return 0;
  const model = String((f && f.model) || '').trim();
  if (!model) return 0;
  // 空き行を探す（型式が空の行）
  let row = 0;
  const models = sheet.getRange(3, COL_MODEL, 498, 1).getValues();
  for (let i = 0; i < models.length; i++) {
    if (!String(models[i][0] || '').trim()) { row = i + 3; break; }
  }
  if (!row) return 0;
  const qty = parseFloat(String((f && f.qty) || '').replace(/,/g, ''));
  sheet.getRange(row, COL_ORDER_DATE).setValue(new Date());
  sheet.getRange(row, COL_NAME).setValue(String((f && f.name) || '').trim());
  sheet.getRange(row, COL_MODEL).setValue(model);
  sheet.getRange(row, COL_MAKER).setValue(String((f && f.maker) || '').trim());
  sheet.getRange(row, 6).setValue(isNaN(qty) ? String((f && f.qty) || '') : qty); // F 数量
  sheet.getRange(row, COL_UNIT).setValue(String((f && f.unit) || '').trim());
  sheet.getRange(row, COL_ORDERER).setValue(String((f && f.orderer) || '').trim());
  sheet.getRange(row, COL_REMARK).setValue(String((f && f.remark) || '').trim());
  sheet.getRange(row, COL_STATUS).setValue('下書き');
  // 数式の列がまだない行（空き行）は、ひな形から立て直す
  if (!sheet.getRange(row, 1).getFormula()) copyFormulas_(sheet, row);
  // 名称・メーカー・単位が空なら、型式マスタの履歴から自動で入れる
  // （マスタにない型式は「該当なし」になる）
  fillFromMaster_(sheet, row, model);
  invalidatePortalCache_();
  return row;
}

// Googleフォーム「注文フォーム（承認付き）」の回答を、注文台帳へ入れる。
// フォーム送信時に自動で呼ばれる（linkForm_() でトリガーを作る）。
// 注文台帳の空き行（型式が空の行）へ「下書き」として入れる。
function onFormSubmit(e) {
  const a = (e && e.namedValues) || {};
  const one = function (key) {
    const v = a[key];
    return v && v[0] ? String(v[0]).trim() : '';
  };
  // 型式はプルダウン。「その他」のときは「一覧にない型式」の欄を使う
  let model = one('型式');
  if (model.indexOf('その他') === 0) model = one('一覧にない型式');
  if (!model) return;
  const row = insertDraft_({
    name: one('名称'), model: model, maker: one('メーカー'), qty: one('数量'),
    unit: one('単位'), orderer: one('発注者'), remark: one('備考（用途・製番）')
  });
  if (!row) return;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_ORDER);
  // 資材に新しい注文が入ったことを知らせる
  try {
    MailApp.sendEmail(CONFIG.SHIZAI_EMAIL,
      '【注文書】フォームから新しい注文が入りました（' + model + '）',
      ['フォームから新しい注文が入りました。',
       '',
       '注文No.：' + sheet.getRange(row, 1).getValue(),
       '型式：' + model,
       '名称：' + sheet.getRange(row, COL_NAME).getValue(),
       'メーカー：' + sheet.getRange(row, COL_MAKER).getValue(),
       '数量：' + sheet.getRange(row, 6).getValue() + sheet.getRange(row, COL_UNIT).getValue(),
       '発注者：' + one('発注者'),
       '備考：' + one('備考（用途・製番）'),
       '',
       'スプレッドシート：' + ss.getUrl()].join('\n'));
  } catch (err) {
    Logger.log('メール送信に失敗しました: ' + err);
  }
}

// フォームと注文台帳をつなぐ（1回だけ実行する）。
// フォームの回答先をこのブックにして、送信時に onFormSubmit が動くトリガーを作る。
// Apps Script の画面でこの関数を選んで「実行」を押し、許可を求められたら「許可」してください。
function linkForm_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  FormApp.openById(FORM_ID).setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'onFormSubmit') ScriptApp.deleteTrigger(triggers[i]);
  }
  ScriptApp.newTrigger('onFormSubmit').forSpreadsheet(ss).onFormSubmit().create();
  SpreadsheetApp.getActiveSpreadsheet().toast('フォームと注文台帳をつなぎました。', '注文書', 8);
}

// エディタの実行ドロップダウンには末尾 _ の関数が出ないため、linkForm_ を実行するための窓口。
// 1回だけ実行すればよい（実行後は残しておいて問題ない）。
function runLinkForm() {
  linkForm_();
}

// ステータス変更の通知メールを送る
function notify_(sheet, row, oldStatus, newStatus) {
  const vals = sheet.getRange(row, 1, 1, 18).getValues()[0];
  const no = vals[0], date = vals[1], name = vals[2], model = vals[3], maker = vals[4];
  const qty = vals[5], unit = vals[6], orderer = vals[7], approver = vals[9], note = vals[8];
  const subject = '【注文書】' + no + ' ' + model + ' が「' + newStatus + '」になりました';
  const body = [
    '注文書のステータスが変わりました。',
    '',
    '注文No.：' + no,
    '注文日：' + date,
    '名称：' + name,
    '型式：' + model,
    'メーカー：' + maker,
    '数量：' + qty + unit,
    '発注者：' + orderer,
    '承認者：' + approver,
    '備考：' + note,
    '整合性チェック：' + vals[14],
    '変更前：' + oldStatus + ' → 変更後：' + newStatus,
    '',
    'スプレッドシート：' + SpreadsheetApp.getActiveSpreadsheet().getUrl(),
  ].join('\n');
  const to = [CONFIG.SHIZAI_EMAIL];
  if (newStatus === '承認待ち') {
    // 承認依頼は承認者全員に届ける
    approverEmails_().forEach(function (m) { if (to.indexOf(m) < 0) to.push(m); });
  }
  try {
    MailApp.sendEmail(to.join(','), subject, body);
  } catch (err) {
    // メール送信の許可がまだのときは、スプレッドシートに残すだけにする
    Logger.log('メール送信に失敗しました: ' + err);
  }
}

// 数式の列（A・J・O・P・Q・R・S・U）をひな形（FORMULA_TEMPLATES）から直接書き込む。
// 上の行からコピーしないので、上の行の数式が消えていても、3行目でも復活する。
function copyFormulas_(sheet, row) {
  FORMULA_COLS.forEach(function (c) {
    var t = FORMULA_TEMPLATES[c];
    if (t) sheet.getRange(row, c).setFormula(t.replace(/\{r\}/g, row));
  });
}

function revert_(e, oldValue, message) {
  e.range.setValue(oldValue || '下書き');
  SpreadsheetApp.getActiveSpreadsheet().toast(message, '注文書', 8);
}

// ===== Webアプリ（注文ポータル）：アカウントなしで一覧表示・下書き修正 =====
// デプロイ方法（1回だけ）：Apps Script で [デプロイ] > [新しいデプロイ] >
// [種類：ウェブアプリ] > [次のユーザーとして実行：自分] >
// [アクセスできるユーザー：全員] > [デプロイ]。表示されるURLを配る。
// Code.gs を変えたら、デプロイの管理から新しいバージョンで再デプロイする。
// 注意：URLを知っている人はだれでも下書きを変えられます。URLは社内だけで共有する。
// ここでできるのは下書きの修正・新規追加・削除と「下書き→承認待ち」「承認待ち→下書き」、
// 入荷済みリストの行削除。承認済み・発注済み・入荷済みの操作はスプレッドシートで行う。
// GitHub Pages 版（github-pages/index.html）も同じ一覧・書き込みを JSON API 経由で使う。
// 画面は GitHub Pages に置き、API_URL にこのウェブアプリの URL を入れる。

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.action === 'list') {
    // GitHub Pages 版ポータル用：JSONP（callback 付き）か JSON で一覧を返す
    var data = getPortalData_();
    var cb = p.callback || '';
    if (cb && /^[A-Za-z_$][A-Za-z0-9_$]*$/.test(cb)) {
      return ContentService.createTextOutput(cb + '(' + JSON.stringify(data) + ');')
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(JSON.stringify(data))
      .setMimeType(ContentService.MimeType.JSON);
  }
  return HtmlService.createHtmlOutput(WEB_HTML).setTitle('注文書（承認付き）');
}

// GitHub Pages 版ポータルからの書き込み用（フォーム POST を受ける）。
// action: 'update' | 'submit' | 'withdraw' | 'addDraft' | 'deleteArrived' | 'deleteDraft'、
// row: 行番号（addDraft は不要）、
// payload: update / addDraft のときだけ JSON 文字列 {name,model,maker,qty,unit,orderer,remark}
function doPost(e) {
  var p = (e && e.parameter) || {};
  var res = { ok: false, error: '不正な要求です。' };
  try {
    if (p.action === 'addDraft') {
      var f = JSON.parse(p.payload || '{}');
      if (!f.model || !String(f.model).trim()) throw new Error('型式を入れてください。');
      var newRow = insertDraft_(f);
      if (!newRow) throw new Error('空き行がありません。');
      res = { ok: true, row: newRow };
    } else {
      var row = parseInt(p.row, 10);
      if (!row || row < 3) throw new Error('行番号が不正です。');
      if (p.action === 'update') {
        res = webUpdateDraft(row, JSON.parse(p.payload || '{}'));
      } else if (p.action === 'submit') {
        res = webSubmitDraft(row);
      } else if (p.action === 'withdraw') {
        res = webWithdraw(row);
      } else if (p.action === 'deleteArrived') {
        res = deleteArrivedRow_(row);
      } else if (p.action === 'deleteDraft') {
        res = deleteDraftRow_(row);
      } else {
        throw new Error('action が不正です。');
      }
    }
  } catch (err) {
    res = { ok: false, error: String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(res))
    .setMimeType(ContentService.MimeType.JSON);
}

// 下書き・注文済み・入荷済みの一覧と、型式・発注者の候補を返す
// （GitHub Pages 版ポータルも同じ一覧を使う。結果は 300 秒キャッシュする）
const PORTAL_CACHE_KEY = 'portal_lists_v2'; // v2: modelInfo を追加したため、旧キャッシュと区別する
const PORTAL_CACHE_TTL = 300; // 秒

// 一覧データを返す。キャッシュにあればそれを使い、なければ作って保存する。
function getPortalData_() {
  try {
    var hit = CacheService.getScriptCache().get(PORTAL_CACHE_KEY);
    if (hit) return JSON.parse(hit);
  } catch (err) { /* キャッシュが使えなければそのまま作り直す */ }
  var data = buildPortalData_();
  data.modelsCount = data.models.length;
  try {
    CacheService.getScriptCache().put(PORTAL_CACHE_KEY, JSON.stringify(data), PORTAL_CACHE_TTL);
  } catch (err) { /* 大きすぎて入らなければキャッシュなしで返す */ }
  return data;
}

// 一覧のキャッシュを消す。書き込みが成功したら必ず呼ぶ。
function invalidatePortalCache_() {
  try { CacheService.getScriptCache().remove(PORTAL_CACHE_KEY); } catch (err) {}
}

function webGetLists() {
  return getPortalData_();
}

function buildPortalData_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_ORDER);
  const drafts = [];
  const ordered = [];
  const last = sheet.getLastRow();
  if (last >= 3) {
    const vals = sheet.getRange(3, 1, last - 2, 21).getValues();
    for (let i = 0; i < vals.length; i++) {
      const status = String(vals[i][10] || '');
      if (status !== '下書き' && status !== '承認待ち' && status !== '承認済み' && status !== '発注済み') continue;
      const o = rowToObj_(vals[i], i + 3);
      if (status === '下書き') drafts.push(o); else ordered.push(o);
    }
  }
  const arr = ss.getSheetByName(SHEET_ARRIVED);
  const arrived = [];
  if (arr && arr.getLastRow() >= 3) {
    const avals = arr.getRange(3, 1, arr.getLastRow() - 2, 21).getValues();
    for (let i = 0; i < avals.length; i++) {
      if (!String(avals[i][3] || '').trim()) continue;
      arrived.push(rowToObj_(avals[i], i + 3));
    }
  }
  // 型式マスタ（候補用）と承認ルール（発注者用）をそのまま読む。
  // modelInfo はポータルで型式を入れたときにその場で名称・メーカー・単位を出すための表。
  const m = ss.getSheetByName(SHEET_MODEL);
  const models = [];
  const modelInfo = {};
  if (m && m.getLastRow() > 1) {
    const mvals = m.getRange(2, 1, m.getLastRow() - 1, 4).getValues();
    for (let i = 0; i < mvals.length; i++) {
      const key = String(mvals[i][1] || '').trim();
      if (!key) continue;
      models.push(key);
      if (!modelInfo[key]) {
        const mk = String(mvals[i][2] || '');
        modelInfo[key] = { name: String(mvals[i][0] || ''), maker: mk === '該当なし' ? '' : mk, unit: String(mvals[i][3] || '') };
      }
    }
  }
  const rule = ss.getSheetByName(SHEET_RULE);
  const orderers = [];
  if (rule && rule.getLastRow() > 1) {
    const rvals = rule.getRange(2, 1, rule.getLastRow() - 1, 1).getValues();
    for (let i = 0; i < rvals.length; i++) {
      if (String(rvals[i][0] || '').trim()) orderers.push(String(rvals[i][0]));
    }
  }
  return { drafts: drafts, ordered: ordered, arrived: arrived, models: models, modelInfo: modelInfo, orderers: orderers };
}

function rowToObj_(r, row) {
  const fmt = function (v) {
    if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Tokyo', 'yyyy/MM/dd');
    return v === '' || v === null || v === undefined ? '' : String(v);
  };
  return { row: row, no: fmt(r[0]), date: fmt(r[1]), name: fmt(r[2]), model: fmt(r[3]),
    maker: fmt(r[4]), qty: r[5] === '' || r[5] === null ? '' : r[5], unit: fmt(r[6]),
    orderer: fmt(r[7]), remark: fmt(r[8]), approver: fmt(r[9]), status: fmt(r[10]),
    approvedAt: fmt(r[11]), eta: fmt(r[12]), arrived: r[13] === true || r[13] === 'TRUE',
    check: fmt(r[14]), arrivedDate: fmt(r[19]) };
}

// 下書きの内容を変える（下書きの行だけ。承認後の行は変えられない）
function webUpdateDraft(row, f) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ORDER);
    if (String(sheet.getRange(row, COL_STATUS).getValue()) !== '下書き') {
      return { ok: false, error: '下書きの行だけ変更できます。' };
    }
    const model = String(f.model || '').trim();
    sheet.getRange(row, COL_NAME).setValue(String(f.name || '').trim());
    sheet.getRange(row, COL_MODEL).setValue(model);
    sheet.getRange(row, COL_MAKER).setValue(String(f.maker || '').trim());
    const q = parseFloat(String(f.qty || '').replace(/,/g, ''));
    sheet.getRange(row, 6).setValue(isNaN(q) ? String(f.qty || '') : q);
    sheet.getRange(row, COL_UNIT).setValue(String(f.unit || '').trim());
    sheet.getRange(row, COL_ORDERER).setValue(String(f.orderer || '').trim());
    sheet.getRange(row, COL_REMARK).setValue(String(f.remark || '').trim());
    if (!sheet.getRange(row, COL_ORDER_DATE).getValue() && model) {
      sheet.getRange(row, COL_ORDER_DATE).setValue(new Date());
    }
    if (!sheet.getRange(row, 1).getFormula()) copyFormulas_(sheet, row);
    fillFromMaster_(sheet, row, model);
    invalidatePortalCache_();
    return { ok: true };
  } catch (err) {
    return { ok: false, error: String(err) };
  }
}

// 下書きを承認待ちにする（承認の依頼）。承認済みにはここからは進めない。
function webSubmitDraft(row) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_ORDER);
    if (String(sheet.getRange(row, COL_STATUS).getValue()) !== '下書き') {
      return { ok: false, error: '下書きの行だけ承認待ちにできます。' };
    }
    sheet.getRange(row, COL_STATUS).setValue('承認待ち');
    notify_(sheet, row, '下書き', '承認待ち');
    invalidatePortalCache_();
    return { ok: true };
  } catch (err) {
    return { ok: false, error: String(err) };
  }
}

// 承認待ちを下書きに戻す
function webWithdraw(row) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_ORDER);
    if (String(sheet.getRange(row, COL_STATUS).getValue()) !== '承認待ち') {
      return { ok: false, error: '承認待ちの行だけ下書きに戻せます。' };
    }
    sheet.getRange(row, COL_STATUS).setValue('下書き');
    notify_(sheet, row, '承認待ち', '下書き');
    invalidatePortalCache_();
    return { ok: true };
  } catch (err) {
    return { ok: false, error: String(err) };
  }
}

// ポータルから新しい下書きを1件追加する（メールは送らない。シートに直接書くのと同じ）。
function webAddDraft(f) {
  try {
    if (!f || !String(f.model || '').trim()) return { ok: false, error: '型式を入れてください。' };
    const row = insertDraft_(f);
    if (!row) return { ok: false, error: '空き行がありません。' };
    return { ok: true, row: row };
  } catch (err) {
    return { ok: false, error: String(err) };
  }
}

// 入荷済みリストの指定行を削除する（ポータルから）。行がデータ範囲外なら失敗を返す。
function deleteArrivedRow_(row) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const arr = ss.getSheetByName(SHEET_ARRIVED);
    if (!arr) return { ok: false, error: '入荷済みリストがありません。' };
    if (!row || row < 3 || row > arr.getLastRow()) return { ok: false, error: '削除する行が見つかりません。' };
    arr.deleteRow(row);
    invalidatePortalCache_();
    return { ok: true };
  } catch (err) {
    return { ok: false, error: String(err) };
  }
}

// ポータルから入荷済みリストの行を削除する
function webDeleteArrived(row) {
  return deleteArrivedRow_(row);
}

// 注文台帳の指定行を削除する（ポータルから）。下書きの行だけ削除できる。
// 注文No.は行番号から作る数式なので、行を消すと下の行の注文No.は詰めて振り直される。
function deleteDraftRow_(row) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_ORDER);
    if (!sheet) return { ok: false, error: '注文台帳がありません。' };
    if (!row || row < 3 || row > sheet.getLastRow()) return { ok: false, error: '行が見つかりません。' };
    if (String(sheet.getRange(row, COL_STATUS).getValue()) !== '下書き') return { ok: false, error: '下書きの行だけ削除できます。' };
    sheet.deleteRow(row);
    invalidatePortalCache_();
    return { ok: true };
  } catch (err) {
    return { ok: false, error: String(err) };
  }
}

// ポータルから下書きの行を削除する
function webDeleteDraft(row) {
  return deleteDraftRow_(row);
}

const WEB_HTML = `<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>注文書（承認付き）</title>
<style>
body{font-family:sans-serif;margin:16px;color:#222}
h1{font-size:20px}h2{font-size:17px;margin-top:28px}
table{border-collapse:collapse;width:100%;font-size:14px}
th,td{border:1px solid #999;padding:6px;text-align:left;vertical-align:top}
th{background:#eee}
input,select{font-size:14px;padding:4px;width:100%;box-sizing:border-box}
textarea{font-size:14px;padding:4px;width:100%;box-sizing:border-box;resize:vertical}
button{font-size:14px;padding:6px 12px;margin:2px}
.note{color:#555;font-size:13px}
.err{color:#c00}.ok{color:#080}
.tab{padding:8px 18px;margin:0 2px 0 0;border:1px solid #999;border-bottom:none;background:#eee;cursor:pointer}
.tab.active{background:#fff;font-weight:bold}
.tabpage{display:none}
.tabpage.active{display:block}
</style>
</head>
<body>
<h1>注文書（承認付き）</h1>
<p class="note">注文の確認と下書きの修正ができます。型式は文字を入れると候補が出ます。承認・発注・入荷の操作はスプレッドシートで行います。URLを知っている人はだれでも下書きを変えられます。社内だけで共有してください。</p>
<p><button onclick="loadLists()">更新</button> <span id="msg"></span></p>
<p><button class="tab active" id="tabbtn-drafts" onclick="showTab('drafts')">下書き</button><button class="tab" id="tabbtn-ordered" onclick="showTab('ordered')">注文済み</button><button class="tab" id="tabbtn-arrived" onclick="showTab('arrived')">入荷済み</button></p>
<div class="tabpage active" id="tab-drafts"><h2>下書き（修正できます）</h2><p><button onclick="addDraftRow()">＋ 新規注文</button></p><div id="drafts"></div></div>
<div class="tabpage" id="tab-ordered"><h2>注文済み（承認待ち・承認済み・発注済み）</h2><div id="ordered"></div></div>
<div class="tabpage" id="tab-arrived"><h2>入荷済み</h2><div id="arrived"></div></div>
<datalist id="models"></datalist>
<script>
var UNITS = ['個','袋','m','本','巻','枚','台','式','組','箱','kg','L','セット','その他'];
var data = null;
function esc(s){ s = '' + (s===null||s===undefined?'':s); return s.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;'); }
function setMsg(t, cls){ var m = document.getElementById('msg'); m.textContent = t; m.className = cls; }
function showTab(name){
  var pages = document.querySelectorAll('.tabpage');
  pages.forEach(function(p){ p.classList.remove('active'); });
  var btns = document.querySelectorAll('.tab');
  btns.forEach(function(b){ b.classList.remove('active'); });
  document.getElementById('tab-' + name).classList.add('active');
  document.getElementById('tabbtn-' + name).classList.add('active');
}
function loadLists(){
  setMsg(data ? '更新中…' : '読み込み中…','');
  google.script.run.withSuccessHandler(function(d){ data = d; saveCached(d); renderAll(); setMsg('',''); })
    .withFailureHandler(function(e){ setMsg('読み込みに失敗しました：' + e.message, 'err'); })
    .webGetLists();
}
// 前回読んだ一覧をブラウザに残しておき、開いた直後にまずそれを表示する
// （サーバーからの読み込みは数秒かかるため）。そのあと loadLists() が新しい一覧で上書きする。
var LS_LISTS_KEY = 'portal_lists_v2';
function loadCached(){
  try {
    var raw = localStorage.getItem(LS_LISTS_KEY);
    if (!raw) return false;
    var d = JSON.parse(raw);
    if (!d || !d.models) return false;
    data = d;
    renderAll();
    setMsg('更新中…','');
    return true;
  } catch (err) { return false; }
}
function saveCached(d){
  try { localStorage.setItem(LS_LISTS_KEY, JSON.stringify(d)); } catch (err) {}
}
// 型式を入れると、その場で名称・メーカー・単位を型式マスタから自動で入れる。
// マスタにない型式は名称・メーカーに「該当なし」を入れる（単位は空欄のまま）。
// すでに入っている値は上書きしない（「該当なし」のときだけ入れ直す）。
function fillByModel(input){
  var model = (input.value || '').trim();
  if (!model || !data || !data.modelInfo) return;
  var tr = input.closest('tr');
  if (!tr) return;
  var nameEl = tr.querySelector('[data-f="name"], [data-new="name"]');
  var makerEl = tr.querySelector('[data-f="maker"], [data-new="maker"]');
  var unitEl = tr.querySelector('[data-f="unit"], [data-new="unit"]');
  var info = data.modelInfo[model];
  if (info) {
    if (nameEl && (!nameEl.value || nameEl.value === '該当なし')) nameEl.value = info.name || '';
    if (makerEl && (!makerEl.value || makerEl.value === '該当なし')) makerEl.value = info.maker || '';
    if (unitEl && (!unitEl.value || unitEl.value === '該当なし')) unitEl.value = info.unit || '';
  } else {
    if (nameEl && (!nameEl.value || nameEl.value === '該当なし')) nameEl.value = '該当なし';
    if (makerEl && (!makerEl.value || makerEl.value === '該当なし')) makerEl.value = '該当なし';
  }
}
document.getElementById('drafts').addEventListener('change', function(e){
  var t = e.target;
  if (t && (t.getAttribute('data-f') === 'model' || t.getAttribute('data-new') === 'model')) fillByModel(t);
});
// 書き込みを待たずに手元の表を先に直して表示する（体感を速くする）。
// そのあと一覧を再取得して、サーバー側の結果で確認する。
function applyLocalWrite(action, row, f){
  if (!data) return;
  var i, r;
  if (action === 'update' && f) {
    data.drafts.forEach(function(r){ if (r.row === row) { r.name = f.name; r.model = f.model; r.maker = f.maker; r.qty = f.qty; r.unit = f.unit; r.orderer = f.orderer; r.remark = f.remark; } });
  } else if (action === 'submit') {
    for (i = 0; i < data.drafts.length; i++) { if (data.drafts[i].row === row) { r = data.drafts.splice(i, 1)[0]; r.status = '承認待ち'; data.ordered.unshift(r); break; } }
  } else if (action === 'withdraw') {
    for (i = 0; i < data.ordered.length; i++) { if (data.ordered[i].row === row) { r = data.ordered.splice(i, 1)[0]; r.status = '下書き'; data.drafts.unshift(r); break; } }
  } else if (action === 'deleteArrived') {
    data.arrived = data.arrived.filter(function(r){ return r.row !== row; });
  } else if (action === 'deleteDraft') {
    data.drafts = data.drafts.filter(function(r){ return r.row !== row; });
  } else if (action === 'addDraft' && f) {
    data.drafts.unshift({ row: 0, no: '（新規）', date: '', name: f.name || '', model: f.model || '', maker: f.maker || '', qty: f.qty || '', unit: f.unit || '', orderer: f.orderer || '', remark: f.remark || '', approver: '', status: '下書き', approvedAt: '', eta: '', arrived: false, check: '', arrivedDate: '' });
  }
  renderAll();
}
function renderAll(){
  var dl = document.getElementById('models');
  dl.innerHTML = '';
  data.models.forEach(function(m){ var o = document.createElement('option'); o.value = m; dl.appendChild(o); });
  renderDrafts(); renderOrdered(); renderArrived();
}
function unitOptions(cur){
  var h = '<option value=""></option>';
  UNITS.forEach(function(u){ h += '<option value="' + esc(u) + '"' + (u===cur?' selected':'') + '>' + esc(u) + '</option>'; });
  return h;
}
function ordererOptions(cur){
  var h = '<option value=""></option>';
  data.orderers.forEach(function(o){ h += '<option value="' + esc(o) + '"' + (o===cur?' selected':'') + '>' + esc(o) + '</option>'; });
  return h;
}
var newDraftOpen = false;
function draftTableHead(){
  return '<table><colgroup><col style="width:90px"><col style="width:170px"><col style="width:130px"><col style="width:110px"><col style="width:70px"><col style="width:70px"><col style="width:95px"><col style="width:260px"><col style="width:90px"><col style="width:110px"></colgroup><tr><th>注文No.</th><th>型式</th><th>名称</th><th>メーカー</th><th>数量</th><th>単位</th><th>発注者</th><th>備考</th><th>整合性</th><th></th></tr>';
}
function renderDrafts(){
  newDraftOpen = false;
  var el = document.getElementById('drafts');
  if(!data.drafts.length){ el.innerHTML = '<p class="note">下書きはありません。</p>'; return; }
  var h = draftTableHead();
  data.drafts.forEach(function(r){
    h += '<tr><td>' + esc(r.no) + '</td>'
      + '<td><input list="models" data-row="' + r.row + '" data-f="model" value="' + esc(r.model) + '"></td>'
      + '<td><input data-row="' + r.row + '" data-f="name" value="' + esc(r.name) + '"></td>'
      + '<td><input data-row="' + r.row + '" data-f="maker" value="' + esc(r.maker) + '"></td>'
      + '<td><input data-row="' + r.row + '" data-f="qty" value="' + esc(r.qty) + '" style="width:70px"></td>'
      + '<td><select data-row="' + r.row + '" data-f="unit">' + unitOptions(r.unit) + '</select></td>'
      + '<td><select data-row="' + r.row + '" data-f="orderer">' + ordererOptions(r.orderer) + '</select></td>'
      + '<td><textarea rows="2" data-row="' + r.row + '" data-f="remark">' + esc(r.remark) + '</textarea></td>'
      + '<td>' + esc(r.check) + '</td>'
      + '<td><button onclick="saveDraft(' + r.row + ')">保存</button><br><button onclick="submitDraft(' + r.row + ')">承認待ちにする</button><br><button onclick="deleteDraft(' + r.row + ')">削除</button></td></tr>';
  });
  h += '</table>';
  el.innerHTML = h;
}
function readRow(row){
  var f = {};
  var els = document.querySelectorAll('[data-row="' + row + '"]');
  els.forEach(function(el){ f[el.getAttribute('data-f')] = el.value; });
  return f;
}
function saveDraft(row){
  var f = readRow(row);
  applyLocalWrite('update', row, f);
  setMsg('保存中…','');
  google.script.run.withSuccessHandler(function(r){
    if(r.ok){ setMsg('保存しました。','ok'); loadLists(); } else { setMsg(r.error,'err'); }
  }).withFailureHandler(function(e){ setMsg('保存に失敗しました：' + e.message,'err'); })
  .webUpdateDraft(row, f);
}
// 「＋ 新規注文」：下書き表の末尾に空の入力行を1行だけ出す。
// 下書きが0件のときもここから入力できる。開いている行があれば増やさず型式欄に移る。
function addDraftRow(){
  if (newDraftOpen) {
    var m = document.querySelector('[data-new="model"]');
    if (m) m.focus();
    return;
  }
  newDraftOpen = true;
  var el = document.getElementById('drafts');
  var table = el.querySelector('table');
  if (!table) {
    el.innerHTML = draftTableHead() + '</table>';
    table = el.querySelector('table');
  }
  var tr = document.createElement('tr');
  tr.innerHTML = '<td>（新規）</td>'
    + '<td><input list="models" data-new="model"></td>'
    + '<td><input data-new="name"></td>'
    + '<td><input data-new="maker"></td>'
    + '<td><input data-new="qty" style="width:70px"></td>'
    + '<td><select data-new="unit">' + unitOptions('') + '</select></td>'
    + '<td><select data-new="orderer">' + ordererOptions('') + '</select></td>'
    + '<td><textarea rows="2" data-new="remark"></textarea></td>'
    + '<td></td>'
    + '<td><button onclick="saveNewDraft()">保存</button></td>';
  table.appendChild(tr);
  var inp = tr.querySelector('[data-new="model"]');
  if (inp) inp.focus();
}
function saveNewDraft(){
  var f = {};
  document.querySelectorAll('[data-new]').forEach(function(el){ f[el.getAttribute('data-new')] = el.value; });
  if (!String(f.model || '').trim()) { setMsg('型式を入れてください。','err'); return; }
  applyLocalWrite('addDraft', 0, f);
  setMsg('保存中…','');
  google.script.run.withSuccessHandler(function(r){
    if(r.ok){ newDraftOpen = false; setMsg('追加しました。','ok'); loadLists(); } else { setMsg(r.error,'err'); }
  }).withFailureHandler(function(e){ setMsg('保存に失敗しました：' + e.message,'err'); })
  .webAddDraft(f);
}
function submitDraft(row){
  if(!confirm('承認待ちにします。よろしいですか？')) return;
  applyLocalWrite('submit', row);
  setMsg('送信中…','');
  google.script.run.withSuccessHandler(function(r){
    if(r.ok){ setMsg('承認待ちにしました。','ok'); loadLists(); } else { setMsg(r.error,'err'); }
  }).withFailureHandler(function(e){ setMsg('失敗しました：' + e.message,'err'); })
  .webSubmitDraft(row);
}
function withdraw(row){
  if(!confirm('下書きに戻します。よろしいですか？')) return;
  applyLocalWrite('withdraw', row);
  google.script.run.withSuccessHandler(function(r){
    if(r.ok){ setMsg('下書きに戻しました。','ok'); loadLists(); } else { setMsg(r.error,'err'); }
  }).withFailureHandler(function(e){ setMsg('失敗しました：' + e.message,'err'); })
  .webWithdraw(row);
}
function renderOrdered(){
  var el = document.getElementById('ordered');
  if(!data.ordered.length){ el.innerHTML = '<p class="note">注文済みはありません。</p>'; return; }
  var h = '<table><tr><th>注文No.</th><th>型式</th><th>名称</th><th>メーカー</th><th>数量</th><th>単位</th><th>発注者</th><th>ステータス</th><th>整合性</th><th>備考</th><th></th></tr>';
  data.ordered.forEach(function(r){
    h += '<tr><td>' + esc(r.no) + '</td><td>' + esc(r.model) + '</td><td>' + esc(r.name) + '</td><td>' + esc(r.maker) + '</td><td>' + esc(r.qty) + '</td><td>' + esc(r.unit) + '</td><td>' + esc(r.orderer) + '</td><td>' + esc(r.status) + '</td><td>' + esc(r.check) + '</td><td>' + esc(r.remark) + '</td><td>'
      + (r.status === '承認待ち' ? '<button onclick="withdraw(' + r.row + ')">下書きに戻す</button>' : '') + '</td></tr>';
  });
  h += '</table>';
  el.innerHTML = h;
}
function renderArrived(){
  var el = document.getElementById('arrived');
  if(!data.arrived.length){ el.innerHTML = '<p class="note">入荷済みはありません。</p>'; return; }
  var h = '<table><tr><th>注文No.</th><th>型式</th><th>名称</th><th>メーカー</th><th>数量</th><th>単位</th><th>発注者</th><th>入荷日</th><th>備考</th><th></th></tr>';
  data.arrived.forEach(function(r){
    h += '<tr><td>' + esc(r.no) + '</td><td>' + esc(r.model) + '</td><td>' + esc(r.name) + '</td><td>' + esc(r.maker) + '</td><td>' + esc(r.qty) + '</td><td>' + esc(r.unit) + '</td><td>' + esc(r.orderer) + '</td><td>' + esc(r.arrivedDate) + '</td><td>' + esc(r.remark) + '</td><td><button onclick="deleteArrived(' + r.row + ')">削除</button></td></tr>';
  });
  h += '</table>';
  el.innerHTML = h;
}
function deleteArrived(row){
  if(!confirm('この入荷済みの注文を削除しますか？')) return;
  applyLocalWrite('deleteArrived', row);
  setMsg('削除中…','');
  google.script.run.withSuccessHandler(function(r){
    if(r.ok){ setMsg('削除しました。','ok'); loadLists(); } else { setMsg(r.error,'err'); }
  }).withFailureHandler(function(e){ setMsg('削除に失敗しました：' + e.message,'err'); })
  .webDeleteArrived(row);
}
function deleteDraft(row){
  if(!confirm('この下書きを削除しますか？')) return;
  applyLocalWrite('deleteDraft', row);
  setMsg('削除中…','');
  google.script.run.withSuccessHandler(function(r){
    if(r.ok){ setMsg('削除しました。','ok'); loadLists(); } else { setMsg(r.error,'err'); }
  }).withFailureHandler(function(e){ setMsg('削除に失敗しました：' + e.message,'err'); })
  .webDeleteDraft(row);
}
loadCached();
loadLists();
</script>
</body>
</html>`;

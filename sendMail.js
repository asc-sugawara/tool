const { spawn } = require("child_process");

// ★★★ ここをご自身の情報に書き換えてください ★★★
const TO_EMAIL = "telework@asc-net.co.jp"; // 送り先のメールアドレス
const LAST_NAME  = "菅原";             // あなたの名前
const FIRST_NAME  = "健人";             // あなたの名前
const COMPANY_NAME = "株式会社　エイ・エス・シー";     // 会社名
const DEPARTMENT = "システム開発部";      // 部署名
const ADDRESS    = "東京都豊島区北大塚2-16-4 TRUST VALUE北大塚2F"; // 住所
const TEL    = "03-3915-6671";          // あなたの電話番号
const FAX    = "03-3915-6674";           // FAX番号（なければ空欄 "" でもOK）
const MAIL   = "k_sugawara@asc-net.co.jp"; // あなたのメールアドレス
const URL    = "http://www.asc-net.co.jp/";    // 会社のURLなど

// 引数の取得（in = 出勤 / out = 退勤）
const type = process.argv[2];

let subject = "";
let actionText = "";

const now = new Date();
const dateString = `${now.getMonth() + 1}/${now.getDate()}`;

if (type === "in") {
  subject = `${dateString} 作業開始報告 ${LAST_NAME}`;
  actionText = "本日の業務を開始致します。";
} else if (type === "out") {
  subject = `${dateString} 作業終了報告 ${LAST_NAME}`;
  actionText = "本日の業務を終了致します。"; // 退勤時の文章
} else {
  console.log("エラー: 引数に 'in' または 'out' を指定してください。");
  process.exit(1);
}

// いただいた定型文をベースに本文を組み立て（改行は \n ）
const body = `各位
 
お疲れ様です、${LAST_NAME}です。
${actionText}
 
よろしくお願いします。
 
======================================
${COMPANY_NAME}
${DEPARTMENT}
${LAST_NAME}　${FIRST_NAME}
${ADDRESS}
TEL : ${TEL}  FAX :${FAX}
Mail : ${MAIL}
URL : ${URL}
======================================`;

// Windowsのメールアプリ用にURLエンコード（改行コードの調整含む）
const encodedSubject = encodeURIComponent(subject);
const encodedBody    = encodeURIComponent(body).replace(/%0A/g, "%0D%0A");

// Outlook Classic 用のパラメータを生成 (mailto: を含めずに宛先から始める)
const outlookArgs = `${TO_EMAIL}?subject=${encodedSubject}&body=${encodedBody}`;

// 実行 (Outlook Classic のフルパスを直接指定して呼び出す)
const OUTLOOK_PATH = "C:\\Program Files\\Microsoft Office\\root\\Office16\\OUTLOOK.EXE";
try {
  const child = spawn(OUTLOOK_PATH, ["/c", "ipm.note", "/m", outlookArgs], {
    detached: true,
    stdio: 'ignore'
  });
  child.unref();
  console.log(`[${type === "in" ? "出勤" : "退勤"}] メール画面を起動しました！`);
} catch (err) {
  console.error("メールアプリの起動に失敗しました:", err);
}
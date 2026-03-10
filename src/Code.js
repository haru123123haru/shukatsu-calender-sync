function onFormSubmit(e) {
  // 就活用アカウントのメインカレンダーを取得
  const calendar = CalendarApp.getDefaultCalendar();

  // フォームから送信されたデータを受け取る
  // ※ []の中の文字は、フォームで作った質問のタイトルと一言一句同じである必要があります！
  // もし質問名を変えている場合は、ここも書き換えてください。
  const title = e.namedValues["イベント名"]
    ? e.namedValues["イベント名"][0]
    : "";
  const deadlineStr = e.namedValues["申込締切日時"]
    ? e.namedValues["申込締切日時"][0]
    : "";
  const startStr = e.namedValues["イベント開始"]
    ? e.namedValues["イベント開始"][0]
    : "";
  const endStr = e.namedValues["イベント終了"]
    ? e.namedValues["イベント終了"][0]
    : "";
  const description = e.namedValues["説明欄"] ? e.namedValues["説明欄"][0] : "";

  // イベント名が空の場合は処理しない
  if (!title) return;

  try {
    // 1. 申込締切の登録（入力されている場合のみ時間指定予定として登録）
    if (deadlineStr) {
      const deadline = new Date(deadlineStr);
      calendar.createEvent("【締切】" + title, deadline, deadline, {
        description: description,
      });
    }

    // 2. イベント本番の登録（開始・終了が両方入力されている場合のみ）
    if (startStr && endStr) {
      const start = new Date(startStr);
      const end = new Date(endStr);
      calendar.createEvent("【本番】" + title, start, end, {
        description: description,
      });
    }
  } catch (err) {
    console.error("エラーが発生しました: ", err);
  }
}
// ↓↓↓ ここから下を追記 ↓↓↓

/**
 * スプレッドシートを開いた時に、上部に専用メニューを作る機能
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu("💼 就活ツール") // 好きな名前に変更OKです
    .addItem("PCのデータを一括登録", "syncBulkToCalendar")
    .addToUi();
}

/**
 * 「PC一括入力」シートのデータを一気にカレンダーに送る機能
 */
function syncBulkToCalendar() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("PC一括入力"); // さっき作ったシート名

  if (!sheet) {
    SpreadsheetApp.getUi().alert(
      "「PC一括入力」シートが見つかりません！名前を確認してください。",
    );
    return;
  }

  const calendar = CalendarApp.getDefaultCalendar();
  const data = sheet.getDataRange().getValues();
  let count = 0; // 登録できた件数を数える用

  for (let i = 1; i < data.length; i++) {
    let [status, title, deadline, start, end, description] = data[i];

    // 「済」になっているか、イベント名が空ならスキップ
    if (status === "済" || !title) continue;

    try {
      if (deadline instanceof Date) {
        calendar.createEvent("【締切】" + title, deadline, deadline, {
          description: description,
        });
      }
      if (start instanceof Date && end instanceof Date) {
        calendar.createEvent("【本番】" + title, start, end, {
          description: description,
        });
      }
      // 成功したらA列に「済」と書く
      sheet.getRange(i + 1, 1).setValue("済");
      count++;
    } catch (e) {
      console.error("エラー（" + (i + 1) + "行目）: ", e);
    }
  }

  SpreadsheetApp.getUi().alert(
    count + "件のインターン情報をカレンダーに登録しました！",
  );
}

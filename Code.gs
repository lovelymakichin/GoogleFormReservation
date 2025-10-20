const sp = PropertiesService.getScriptProperties().getProperties();

/*スクリプトプロパティのWebhookURLとカレンダー名を定義*/
const System_WH = sp["SheetID"];
const form = FormApp.getActiveForm();
const spreadSheet = SpreadsheetApp.openById(SheetID);
//const reserveSheet = spreadSheet.getSheetByName("予約");
const listSheet = spreadSheet.getSheetByName("日程");

// *--------------------*
//   フォーム送信時の処理
// *--------------------*
function receivedApplication(e) {

  // フォームの送信内容
  const email = e.response.getRespondentEmail();
  const items = e.response.getItemResponses();
  const preferredDate = ( items[0].getItem().getTitle() === "接種希望日" ? items[0].getResponse() : "" );
  let result = "";

  if ( preferredDate ){
    // 日程シートチェック＆更新
    result = checkAvailability(preferredDate);
    // 予約シートに申込内容を書き込み
//    if ( result = "OK" ){
       //reserveSheet.appendRow([email, preferredDate]); 
//    }
    // フォームを更新
    editForm();
  } else {
    result = "NG";
  }

  // メール送信
//  sendEmail(email, preferredDate, result);

}

// *---------------------*
//   予約状況をチェックする
// *---------------------*
function checkAvailability(preferredDate){

  // listシートを配列に格納
  const list = listSheet.getDataRange().getValues();
  list.shift();

  // リストから予約日を探し、定員を確認する
  for ( let i = 0; i < list.length; i++ ){
      console.log("list[i][0]",list[i][0]);
      console.log("preferredDate",preferredDate);
    if ( list[i][0] == preferredDate ){
      // 予約済 < 定員であればOK
      console.log("list2",list[i][2]);
      console.log("list1",list[i][1]);

      if ( list[i][2] < list[i][1] ){
        listSheet.getRange(i + 2, 3).setValue( list[i][2] + 1);
        return "OK";
      } else {
        return "NG";
      }
    }
  }

  // 希望日がリストに存在しなかった場合はNG
  return "NG"; 

}

// *----------------------*
//   予約結果をメール送信する
// *----------------------*
function sendEmail(email, preferredDate, result){

  const mailTitle = "予約結果について";
  let mailBody;

  if ( result == "OK" ){
    mailBody = "予約が完了しました。\n"
             + `接種日：${preferredDate}`
  } else {
    mailBody = "定員超過のため予約できませんでした。\n"
             + "下記のフォームから再度申請してください\n"
             + form.getPublishedUrl();
  }

  // 結果メール送信
  GmailApp.sendEmail(email, mailTitle, mailBody);

}

// *-----------------*
//   フォームを更新する
// *-----------------*
function editForm(){

  let infoText = "";      // 「空き状況」部分のテキスト
  let choiceValues = [];  // 「参加希望日」部分の選択肢

  // 日程シートを配列に格納
  const list = listSheet.getDataRange().getValues();
  console.log('list',list);
  list.shift();

  // 日程シートのデータからフォームの内容を作成する
  for ( const record of list ){
    if ( record[2] < record[1] ){
      // 空きがある日程は「空き状況」に記載＋選択肢として設定
      infoText += record[0] + `： 残り ${record[1] - record[2]} 名\n`;
      choiceValues.push(record[0]);
    } else {
      // 空きがない日程は「空き状況」に満員を記載＋選択肢にはしない
      infoText += record[0] + ' ： 満員（申込不可）\n';
    }
  }

  // 選択肢が１つもない場合、選択肢は「全日程申込不可」としフォームをクローズ
  if ( !choiceValues.length ) {
    choiceValues.push("全日程申込不可");
    form.setAcceptingResponses(false);
  }

  // フォームに変更を反映
  const items = form.getItems();
  items[0].setHelpText(infoText);
  items[1].asMultipleChoiceItem().setChoiceValues(choiceValues);
}



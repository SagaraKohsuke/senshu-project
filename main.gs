function doGet(e) {
  const template = HtmlService.createTemplateFromFile("index");
  
  // URL parameters を template に渡す
  const hasParam = e && e.parameter && Object.keys(e.parameter).length > 0;
  const params = e && e.parameter ? e.parameter : {};
  
  template.hasPathParam = hasParam;
  template.pathParams = JSON.stringify(params);
  
  // GASのWebアプリはiframe内に表示されるため、index.html の viewport は効かない。
  // 外側のページに viewport を指定しないと、iPhoneではPC幅で縮小表示されて文字やボタンが小さくなる。
  return template
    .evaluate()
    .setTitle("泉州会館 食事予約")
    .addMetaTag("viewport", "width=device-width, initial-scale=1, viewport-fit=cover");
}

const spreadsheetId = "17XAfgiRV7GqcVqrT_geEeKFQ8oKbdFMaOfWN0YM_9uk";
const ss = SpreadsheetApp.openById(spreadsheetId);

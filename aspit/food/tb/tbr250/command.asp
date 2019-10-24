<!-- command.asp -->
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  機能概要　　　: ｺﾏﾝﾄﾞ画面を表示
'*  備考　　　　　:
'*  更新履歴　    : Rev12.9.10 新規作成 by 佐藤
'*          　    : Rev14.11.13 勤怠シフト改善（４次）対応 by 安田
'************************************************************************

%>
<div class="divImageBox">
<%'【左側】%>
	<img src="<%=G_CON_IMG_CMD_SEARCHEXECUTE%>" id="imgSearch" name="imgSearch" class="img_left img_button" alt="検索実行" onclick="asjPrepareExecute(0);">
	<img src="<% = G_CON_IMG_CMD_PREVIEW %>"  id="imgPreview" name="imgPreview"  class="img_left img_button"  alt="プレビュー" onclick="asjPrepareExecute(6);">
	<img src="<%=G_CON_IMG_BTN_WARN_RECALCULATION%>" id="imgCalc" name="imgCalc" class="img_left img_button" alt="警告再計算" onclick="asjPrepareExecute(1);">


<%'【右側】%>
  <%'ﾒﾆｭｰに戻る・閉じる・ﾍﾙﾌﾟﾎﾞﾀﾝ表示
	Call csCommonCommandButton(P_CON_TITLE,Request("hidStartMode"),SYS_PORTAL_ID_KINTAI)
  %>

	<a href="#"><img src="<% = G_CON_IMG_CMD_BACK_TO_PREURL %>" id="imgBackToPreUrl" alt="戻る" class="img_right img_button img_nodisp" /></a>
	<img src="<%=G_CON_IMG_CMD_DOWNLOAD%>" id="imgCmdDownload" name="imgCmdDownload" class="img_right img_button img_nodisp" alt="ダウンロード" onclick="asjDownload();">
</div>

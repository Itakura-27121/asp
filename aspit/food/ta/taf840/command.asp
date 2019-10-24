<!-- Rev 11.7.13 command.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*	ファイル名		: command.asp
'*	機能概要		: コマンド画面表示
'*  備考			:
'*  更新履歴　　	: Rev 11.7.13 新規作成　by takaki
'************************************************************************
Dim xDispCount
Dim xCookieCount

	'--- カウント取得関数実行（画面遷移処理）
	Call cfMoveCount(xCookieCount,xDispCount)

%>
<div class="divImageBox">
	<%'【左側】%>
	<a href="#"><img src="<%= G_CON_IMG_CMD_SEARCHEXECUTE%>" id="imgKensaku" name="imgKensaku" alt="検索実行" border="0" class="img_button img_left" 
	 onclick="if(afTaisyobiChk()){afSearch();}"></a>
	
	<%'【右側】%>
<%	Call csCommonCommandButton(P_CON_TITLE, apStrStartMode,SYS_PORTAL_ID_URIAGE)	'--- 共通ﾎﾞﾀﾝ
%>
	<a href="#"><img src="<% = G_CON_IMG_CMD_UPDATE %>" id="imgUpdate" name="imgUpdate" alt="更新" class="img_right img_nodisp img_button"
	 onclick="asUpdateClick();"></a>
<%	Call csBackCommandButton("frmKensaku",xDispCount)	'--- 戻るﾎﾞﾀﾝ %>


</div>

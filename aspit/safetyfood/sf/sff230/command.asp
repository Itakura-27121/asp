<!-- Rev12.11.6 command.asp -->
<%
Response.Charset = "Shift_JIS"
%>
<div class="divImageBox">
	<%'【左側】%>
	<img border="0" class="img_left img_button CommandButton" name="imgCmdSearch" alt="検索実行" src="<%= G_CON_IMG_CMD_SEARCHEXECUTE%>">
	<img border="0" class="img_left img_button CommandButton" name="imgCmdShowMitumori" alt="見積一覧" src="<%= P_CON_IMG_CMD_SHOW_MITUMORI%>">
	<img border="0" class="img_left img_button CommandButton" name="imgCmdShowShohin" alt="商品一覧" src="<%= P_CON_IMG_CMD_SHOW_SHOHIN%>">
	<img border="0" class="img_left img_button CommandButton" name="imgCmdPublish" alt="見積書発行" src="<%= G_CON_IMG_CMD_PRINT_ESTIMATE%>">
	<img border="0" class="img_left img_button CommandButton" name="imgCmdOutputAddress" alt="連絡票出力" src="<%= G_CON_IMG_CMD_PRINT_RENRAKU_HYO%>">
	<img border="0" class="img_left img_button CommandButton" name="imgCmdDownload" alt="ダウンロード" src="<%= G_CON_IMG_CMD_DOWNLOAD%>">
	<img border="0" class="img_left img_button CommandButton" name="imgCmdReSearch" alt="再検索" src="<%= P_CON_IMG_CMD_RESEARCH%>">
	<img border="0" class="img_left img_button CommandButton" name="imgCmdMoreSearch" alt="さらに絞込み" src="<%= P_CON_IMG_CMD_MORESEARCH%>">
	<img border="0" class="img_left img_button CommandButton" name="imgCmdMakeMitumori" alt="見積入力" src="<%= G_CON_IMG_CMD_ESTIMATE_INPUT%>">
	<img border="0" class="img_left img_button CommandButton" name="imgCmdUpload" alt="アップロード" src="<%= G_CON_IMG_CMD_UPLOAD%>">
	<%'【右側】%>
	<%	
	Call csCommonCommandButton("見積検索", Trim(Cstr(Request("hidStartMode"))), SYS_PORTAL_ID_ANSHIN)
	%>
	<img border="0" class="img_right img_button CommandButton" name="imgCmdExcelDownLoad" alt="CSV編集エクセルDL" src="<%=P_CON_IMG_CMD_CSV_EXCEL_DL%>">
</div>
<%'****** 画面再読込み用フォーム ******%>
<form name="frmReload" action="../sff230/default.asp" method="POST" target="_self" onsubmit="return false;">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" id="hidShoriMode" name="hidShoriMode" value>
	<input type="hidden" id="hidWorkDateTime" name="hidWorkDateTime" value="<%= agstrDefault_WorkDateTime%>">
	<input type="hidden" id="hidMoreSearchFlag" name="hidMoreSearchFlag" value>
	<input type="hidden" id="hidCurrentPage" name="hidCurrentPage" value="1">
	<%'検索条件(上部)%>
	<input type="hidden" id="hidMeisaiKubun" name="hidMeisaiKubun" value="<%= Trim(CStr(Request("hidMeisaiKubun")))%>">
	<input type="hidden" id="hidDispCnt" name="hidDispCnt" value="<%= Trim(CStr(Request("hidDispCnt")))%>">
	<input type="hidden" id="hidSearchTarget" name="hidSearchTarget" value="<%= Trim(CStr(Request("hidSearchTarget")))%>">
	<input type="hidden" id="hidOutputTanni" name="hidOutputTanni" value="<%= Trim(CStr(Request("hidOutputTanni")))%>">
	<input type="hidden" id="hidOutputOrder" name="hidOutputOrder" value="<%= Trim(CStr(Request("hidOutputOrder")))%>">
	<input type="hidden" id="hidOrderKubun" name="hidOrderKubun" value="<%= Trim(CStr(Request("hidOrderKubun")))%>">
	<%'その他%>
	<input type="hidden" id="hidWorkInitFlag" name="hidWorkInitFlag" value="1">
	<input type="hidden" id="hidMeisaiCount" name="hidMeisaiCount" value="<%= Trim(CStr(Request("hidMeisaiCount")))%>">
	<input type="hidden" id="hidDowanloadKubun" name="hidDowanloadKubun" value="0">
	<input type="hidden" id="hidJyokenReturnFlag" name="hidJyokenReturnFlag" value="0">
	<input type="hidden" id="hidWorkJokenId_sff230">
	<input type="hidden" id="hidWorkDeleteFlag_sff230">
	<%
	'jyoken/include.aspの検索条件の入力値セット用hidden生成関数を呼び出し
	Call asCreateHtml_Hidden_AllJyoken()
	%>
</form>

<%'****** 商品情報用フォーム ******%>
<form name="frmShohinInfo" action="../sff010/default.asp" method="POST" target="_blank">
	<input type="hidden" id="hidStartMode_sff010" name="hidStartMode" value="2">
	<input type="hidden" id="hidSessionID_sff010" name="hidSessionID" value="<%= Session.SessionID%>">
	<input type="hidden" id="hidWorkDateTime_sff010" name="hidWorkDateTime" value="<%= agstrDefault_WorkDateTime%>">
	<input type="hidden" id="hidJICode_sff010" name="hidJICode" value>
	<input type="hidden" id="hidKaikeiUnit_sff010" name="hidKaikeiUnit" value="<%= Trim(CStr(Request("hidKaikeiTanni")))%>">
	<input type="hidden" id="hidBaseDate_sff010" name="hidBaseDate" value="<%= Trim(CStr(Request("hidKijyunDate")))%>">
</form>

<%'****** 見積情報用フォーム ******%>
<form name="frmMitumoriInfo" action="../sff220/default.asp" method="POST" target="_blank">
	<input type="hidden" id="hidTransitFlag_sff220" name="hidTransitFlag" value="3">
	<input type="hidden" id="hidStartMode_sff220" name="hidStartMode" value="2">
	<input type="hidden" id="hidEstimateNo_sff220" name="hidEstimateNo" value>
</form>
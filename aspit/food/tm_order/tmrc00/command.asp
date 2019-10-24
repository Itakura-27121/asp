<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
'************************************************************************
'タイトルの矩形の色を判定
Dim xImageBoxColor

If apstrWkComType <> CON_SIIRE Then
    xImageBoxColor ="divImageBox_TH"
Else
    xImageBoxColor =""
End If
%>
<div class="divImageBox <%=xImageBoxColor %>">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"	alt="検索実行"		src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>">
	<img class="img_left img_button CommandButton" name="imgPreview" alt="プレビュー" src="<%= G_CON_IMG_CMD_PREVIEW%>">
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" id="imgBackUrl" name="imgBackUrl" alt="戻る" src="<%= G_CON_IMG_CMD_BACK_TO_PREURL%>">
	<img class="img_right img_button CommandButton" id="imgPdfBase" name="imgPdfBase" alt="帳票設定" src="<%= G_CON_IMG_CMD_PDF%>">
</div>

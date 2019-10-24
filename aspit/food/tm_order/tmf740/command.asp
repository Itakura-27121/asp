<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'*              : Rev 19.9.2   【保守対応】仕入先ログイン時のアップロードを一時的に不可能とする対応(help-4433) by 末永
'*              : Rev 19.10.31 No.19_039 仕入先側のオーダーブックのアップロードについて(s-1004) by 廣瀬
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"	alt="検索実行"		src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>">
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgCmdObMaster"       alt="オーダーブックマスタ"  src="<%= G_CON_IMG_CMD_OBMASTER%>">
	<img class="img_right img_button CommandButton" name="imgCmdUpdateHistory"  alt="アップロード履歴"      src="<%= G_CON_IMG_CMD_UPLOAD_HISTORY %>">
	<img class="img_right img_button CommandButton" name="imgCmdUpload"	        alt="アップロード"	        src="<%= G_CON_IMG_CMD_UPLOAD %>">	
	<img class="img_right img_button CommandButton" name="imgCmdRegist"         alt="登録状況ダウンロード"  src="<%= G_CON_IMG_CMD_TOUROKUSTATUSDL %>">
	<img class="img_right img_button CommandButton" name="imgCmdDownload"	    alt="ダウンロード"	        src="<%= G_CON_IMG_CMD_DOWNLOAD %>">	
</div>

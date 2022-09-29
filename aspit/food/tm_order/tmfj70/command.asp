<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    :  Rev 15.1.6 新規作成  by 藤本
'*              :  Rev 22.8.16 V2A9-352 食材管理設定マスタへのDL/UL機能の追加 by 大隈
'************************************************************************
%>
<div class="divImageBox divImageBox_th">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"		alt="検索実行"			title="検索実行"		src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>">
	<img class="img_left img_button CommandButton" name="imgCmdSupport"		alt="マスタ作成支援"	title="マスタ作成支援"	src="<% = G_CON_IMG_CMD_MSTSUPPORT %>">
	<img class="img_left img_button CommandButton" name="imgCmdPatternName"	alt="パターン名称設定"	title="パターン名称設定"	src="<% = G_CON_IMG_CMD_PATTERN_CONFIG %>">

	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgCmdUpdate"		alt="更新"  title="更新"	src="<%= G_CON_IMG_CMD_UPDATE %>">
	<img class="img_right img_button CommandButton" name="imgCmdUpdate_Jisseki"		alt="更新"  title="更新"	src="<%= G_CON_IMG_CMD_UPDATE %>">
	<img class="img_right img_button CommandButton" name="imgCmdSupportCancel"	alt="マスタ作成支援中止"  title="マスタ作成支援中止"    src="<% = G_CON_IMG_CMD_MSTSUPPORTCANCEL %>">
	<% If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then %>
		<img class="img_right img_button CommandButton" name="imgCmdUploadHistory"  alt="UL履歴"     src="<%= G_CON_IMG_CMD_UPLOAD_HISTORY%>">
		<img class="img_right img_button CommandButton" name="imgCmdUpload"        alt="アップロード" src="<%= G_CON_IMG_CMD_UPLOAD%>">
	    <img class="img_right img_button CommandButton" name="imgDownload" alt="ダウンロード" src="<%= G_CON_IMG_CMD_DOWNLOAD %>">
    <% End If %>
	<img class="img_right img_button CommandButton" name="imgCmdBack"     alt="戻る" src="<%= G_CON_IMG_CMD_BACK_TO_PREURL %>">

</div>

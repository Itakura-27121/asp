<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 14.12.3   新規作成 by 末永
'*              : Rev 16.6.15   No.16_007 ホンダ開発(#208) ダウンロード実行履歴追加 by 吉村
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdJoken"		alt="条件設定"			title="条件設定"		src="<% = G_CON_IMG_CMD_INPUT_JYOKEN %>">
	<img class="img_left img_button CommandButton" name="imgCmdPattern"		alt="パターン設定"		title="パターン設定"	src="<% = G_CON_IMG_CMD_PATTERN_CONFIG %>">
	<img class="img_left img_button CommandButton" name="imgCmdConvert"		alt="変換表設定"		title="変換表設定"	    src="<% = G_CON_IMG_CMD_CONVERT_CONFIG %>">	
	<%'【右側】%>	
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<%If Trim(Session("wk_ComType")) <> CON_TENPO Then%>
	<img class="img_right img_button CommandButton" name="imgCmdUpdateHistory"	alt="定期出力実行履歴"	title="定期出力実行履歴"	src="<%= G_CON_IMG_CMD_INTERVAL_DOWNLOAD_HISTORY %>">
	<%End If%>
    <img class="img_right img_button CommandButton" name="imgCmdDownloadExecuteHistory" alt="ダウンロード実行履歴" title="ダウンロード実行履歴" src="<% cwStr(G_CON_IMG_CMD_DOWNLOAD_EXECUTE_HISTORY) %>">
	<img class="img_right img_button CommandButton" name="imgCmdDownload"		alt="ダウンロード"		title="ダウンロード"		src="<%= G_CON_IMG_CMD_DOWNLOAD %>">

	<img class="img_right img_button CommandButton" src="<% = G_CON_IMG_CMD_DELETE %>" id="imgCmdDelete" alt="削除" title="削除" />
    <%If apblnShowUpdateBtn Then %>
	<img class="img_right img_button CommandButton" src="<% = G_CON_IMG_CMD_UPDATE %>" id="imgCmdUpdate" name="imgCmdUpdate" alt="更新" title="更新"  />
    <%End If %>
	<%If apintPatternMode = 1 Then %>
	<img class="img_right img_button CommandButton" src="<% = G_CON_IMG_CMD_UPDATE_DL_CONFIG_ALL %>" id="imgCmdUseDLUpdate" name="imgCmdUseDLUpdate" alt="DL使用一括更新" title="DL使用一括更新" />
	<%End If %>
</div>

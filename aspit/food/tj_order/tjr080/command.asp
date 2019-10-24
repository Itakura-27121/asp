<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 14.2.17 新規作成 by森川
'*              : Rev 17.4.3  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"	alt="検索実行"	src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>">
	<img class="img_left img_button CommandButton" name="imgCmdPublish"	alt="発行"	    src="<% = G_CON_IMG_CMD_PUBLISH %>">
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img src="<%=G_CON_IMG_CMD_PDF%>" id="imgPdfBase" name="imgPdfBase" alt="帳票設定" class="img_right img_button">
    <%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
        <img class="img_right img_button CommandButton" name="imgCmdTorihikiSettingMaster" alt="取引設定マスタ" title="取引設定マスタ"
            src="<% cwStr(G_CON_IMG_CMD_GOTO_TORIHIKI_SETTING_MASTER) %>">
    <%End If %>
	<img class="img_right img_button CommandButton" name="imgCmdBack"   alt="戻る"	src="<%= G_CON_IMG_CMD_BACK_TO_PREURL%>">
</div>

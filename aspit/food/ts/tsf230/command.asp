<!-- command -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド画面表示
'*  備考        :
'*  更新履歴    : Rev 11.11.4  新規作成 by 吉村
'*              : Rev 15.6.18  定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*              : Rev 22.5.26  V2A9-300 ファームバンキング対応（s-1133） by 川上
'*              : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<img src="<% = G_CON_IMG_CMD_INPUT_JYOKEN %>" id="imgConfig" alt="条件設定" class="img_left img_button" onclick="frmReload.hidDispMode.value=0;frmReload.submit();" />
	<img src="<% = G_CON_IMG_CMD_PATTERN_CONFIG %>" id="imgPatternConfig" alt="パターン設定" class="img_left img_button" onclick="frmReload.hidDispMode.value=1;frmReload.submit();" />
	<img src="<% = G_CON_IMG_CMD_CONVERT_CONFIG %>" id="imgConvertConfig" alt="変換表設定" class="img_left img_button" onclick="frmReload.hidDispMode.value=2;frmReload.submit();" />
    <%If Right(Session("PROCID"), 1) <> "1" Then%>
        <img src="<% = G_CON_IMG_CMD_SENPOU_HUTAN_TESURYO_SETTEI %>" id="SenpouHutanTesuryoSettei" alt="先方負担手数料設定" class="img_left img_button" onclick="frmReload.hidDispMode.value=3;frmReload.submit();" />
        <img src="<% = G_CON_IMG_CMD_URI_KOG_GEN_SHIWAKE_CONFIG %>" id="imgShiwakeConfig" alt="売上・小口現金仕訳設定" class="img_left img_button" onclick="frmReload.hidDispMode.value=4;frmReload.submit();" />
    <%End If%>
    <%'【右側】%>
	<% Call csCommonCommandButton("会計連携ダウンロード", Trim(Cstr(Request("hidStartMode"))), SYS_PORTAL_ID_SHIIRE) %>
	<%If Trim(Session("wk_ComType")) <> CON_TENPO Then%>
	<img class="img_right img_button CommandButton" id="imgCmdUpdateHistory"	alt="定期出力実行履歴"	title="定期出力実行履歴"	src="<%= G_CON_IMG_CMD_INTERVAL_DOWNLOAD_HISTORY %>" onclick="asOpenPopupUploadHistoryLayer();" />
	<%End If%>
<%
	If apblnShowDownloadBtn Then
%>
	<img src="<% = G_CON_IMG_CMD_DOWNLOAD %>" id="imgDownload" alt="ダウンロード" class="img_right img_button" onclick="if(afOnClickDownload() == true){document.frmJyoken.submit();}" />
<%
	End If
%>
<%
	If apblnShowDeleteBtn Then
%>
	<img src="<% = G_CON_IMG_CMD_DELETE %>" id="imgDelete" alt="削除" class="img_right img_button" />
<%
	End If
%>
<%
	If apblnShowUpdateBtn Then
%>
	<img src="<% = G_CON_IMG_CMD_UPDATE %>" id="imgUpdate" alt="更新" class="img_right img_button" />
<%
	End If
%>
</div>
<!-- 再読込み -->
<form name="frmReload" action="default.asp" method="POST" target="_self" onsubmit="return false">
	<input type="hidden" name="hidDispMode">
	<input type="hidden" name="hidShoriMode"  value="0">
	<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
	%>
</form>


<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
<div class="divImageBox divImageBoxRed"><%'複数機能にまたがるので特別に赤%>
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdRegistGyoshaShokuzai" alt="業者食材登録"		src="<% = P_CON_IMG_CMD_REGIST_SHOKUZAI %>">
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgCmdShowShohinInfo"		alt="商品情報表示"		src="<% = P_CON_IMG_CMD_SHOW_SHOHIN_INFO %>">
	<img class="img_right img_button CommandButton" name="imgCmdRegistShohinInfo"	alt="商品情報登録"		src="<% = P_CON_IMG_CMD_REGIST_SHOHIN_INFO %>">
	<img class="img_right img_button CommandButton" name="imgCmdSettingShiiresaki"	alt="仕入先設定"		src="<% = P_CON_IMG_CMD_SETTING_SHIIRESAKI %>">
	<img class="img_right img_button CommandButton" name="imgCmdDelete"				alt="削除"				src="<% = G_CON_IMG_CMD_DELETE %>">
	<img class="img_right img_button CommandButton" name="imgCmdUpdate"				alt="更新"				src="<% = G_CON_IMG_CMD_UPDATE %>">
	<img class="img_right img_button CommandButton" name="imgCmdReject"				alt="却下"				src="<% = P_CON_IMG_CMD_REJECT %>">
	<img class="img_right img_button CommandButton" name="imgCmdApprove"			alt="承認"				src="<% = P_CON_IMG_CMD_APPROVE %>">
	<img class="img_right img_button CommandButton" name="imgCmdBackToPreUrl"		alt="戻る"				src="<% = G_CON_IMG_CMD_BACK_TO_PREURL %>">
    <img class="img_right img_button CommandButton" name="imgCmdConfirm" alt="設定状況確認" title="設定状況確認"
     src="<% cwStr(G_CON_IMG_CMD_SETTEI_JYOKYO) %>">
</div>

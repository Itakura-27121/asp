<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 13.12.24 新規作成 by森川
'*              : Rev 16.2.22  No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdCopy" alt="複写登録" src="<% = G_CON_IMG_CMD_COPY %>">
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgCmdDelete"  alt="削除"   src="<%= G_CON_IMG_CMD_DELETE%>">
	<img class="img_right img_button CommandButton" name="imgCmdApply"   alt="申請"   src="<%= G_CON_IMG_CMD_APPLY%>">
	<img class="img_right img_button CommandButton" name="imgCmdBack"    alt="戻る"   src="<%= G_CON_IMG_CMD_BACK_TO_PREURL%>">
    <img class="img_right img_button CommandButton" name="imgCmdConfirm" alt="設定状況確認" title="設定状況確認"
     src="<% cwStr(G_CON_IMG_CMD_SETTEI_JYOKYO) %>">
</div>

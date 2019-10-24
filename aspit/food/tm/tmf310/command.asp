<!-- command.asp -->
<%
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'************************************************************************
Response.Charset = "Shift_JIS"
%>
<div class="divImageBox">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdMenuRecipe" alt="メニューレシピ" src="<%= P_CON_IMG_CMD_MENURECIPE%>">
	<img class="img_left img_button CommandButton" name="imgCmdHanseihinRecipe" alt="半製品レシピ" src="<%= P_CON_IMG_CMD_HANSEIHINRECIPE%>">
	<img class="img_left img_button CommandButton" name="imgCmdSearch" id="idCmdSearch"   alt="検索実行"     src="<%= G_CON_IMG_CMD_SEARCHEXECUTE%>">
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgCmdSyokuzaiChange" alt="食材指定変更" src="<%= P_CON_IMG_CMD_SYOKUZAIHENKO%>">
	<img class="img_right img_button CommandButton" name="imgCmdGenkaKoushin"  alt="原価更新"     src="<%= P_CON_IMG_CMD_GENKAKOUSHIN%>">
	<img class="img_right img_button CommandButton" name="imgCmdUploadHistory"  alt="UL履歴"     src="<%= G_CON_IMG_CMD_UPLOAD_HISTORY%>">
	<img class="img_right img_button CommandButton" name="imgCmdUpload"        alt="アップロード" src="<%= G_CON_IMG_CMD_UPLOAD%>">
	<img class="img_right img_button CommandButton" name="imgDownload" alt="ダウンロード" src="<%= G_CON_IMG_CMD_DOWNLOAD %>">
<form name="frmMenuRecipeTransition" action="default.asp" target="_self" method="post">
	<input type="hidden" name="hidMenuPhase" value="0">
</form>
<form name="frmHanseihinRecipeTransition" action="default.asp" target="_self" method="post">
	<input type="hidden" name="hidMenuPhase" value="1">
</form>
</div>
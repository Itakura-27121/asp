<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
<div class="divImageBox">
    <%'【左側】%>
    <img class="img_left img_button CommandButton" name="imgCmdSearch"      alt="検索実行"      title="検索実行"     src="<% cwStr(G_CON_IMG_CMD_SEARCHEXECUTE) %>" style="margin-right:25px;">
    <img class="img_left img_button CommandButton" name="imgCmdNyuShukko"   alt="入出庫一覧"    title="入出庫一覧"   src="<% cwStr(P_CON_IMG_CMD_NYUSHUKKO) %>">
    <img class="img_left img_button CommandButton" name="imgCmdZaikoKaiten" alt="在庫回転期間"  title="在庫回転期間" src="<% cwStr(P_CON_IMG_CMD_ZAIKO_KAITEN) %>">
    <img class="img_left img_button CommandButton" name="imgCmdLossRate"    alt="ロス率"        title="ロス率"       src="<% cwStr(P_CON_IMG_CMD_LOSS_RATE) %>">


    <%'【右側】%>
    <%  
    Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
    %>
    <img class="img_right img_button CommandButton" name="imgPdfBase"      id="imgPdfBase" alt="帳票設定"     title="帳票設定"     src="<% cwStr(G_CON_IMG_CMD_PDF) %>">
    <img class="img_right img_button CommandButton" name="imgCmdDownload"                  alt="ダウンロード" title="ダウンロード" src="<% cwStr(G_CON_IMG_CMD_DOWNLOAD) %>">
    <img class="img_right img_button CommandButton" name="imgCmdPreview"                   alt="プレビュー"   title="プレビュー"   src="<% cwStr(G_CON_IMG_CMD_PREVIEW) %>">
    <img class="img_right img_button CommandButton" name="imgBackToPreUrl"                 alt="戻る"         title="戻る"         src="<% cwStr(G_CON_IMG_CMD_BACK_TO_PREURL) %>">
</div>	

<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'*              : Rev 14.8.25  店舗別食材取扱終了設定の追加 by 吉村
'*              : Rev 16.2.22 No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"   alt="検索実行"                   src="<%= G_CON_IMG_CMD_SEARCHEXECUTE%>">
	<img class="img_left img_button CommandButton" name="imgCmdCopy"     alt="複写登録"                   src="<%= G_CON_IMG_CMD_COPY%>">
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgCmdUpdate"   alt="更新"                       src="<%= G_CON_IMG_CMD_UPDATE%>">
	<img class="img_right img_button CommandButton" name="imgCmdCheck"    alt="確認"                       src="<%= G_CON_IMG_CMD_CHECK%>">
	<img class="img_right img_button CommandButton" name="imgCmdBack"     alt="戻る"                       src="<%= G_CON_IMG_CMD_BACK_TO_PREURL%>">
	<img class="img_right img_button CommandButton" name="imgCmdStop"     alt="複写中止"                   src="<%= G_CON_IMG_CMD_COPYCANCEL%>">
	<% If apCmdFlg = True Then %>	
	<img class="img_right img_button CommandButton" name="imgCmdObInsatu" alt="オーダーブック印刷"         src="<%= G_CON_IMG_CMD_OBPRINT%>">
	<img class="img_right img_button CommandButton" name="imgCmdObDl"     alt="オーダーブックダウンロード" src="<%= G_CON_IMG_CMD_OBDOWNLOAD%>">
	<% End If %>
	<img class="img_right img_button CommandButton" name="imgCmdShokuzai" alt="オーダーブック食材指定"     src="<%= G_CON_IMG_CMD_OBFOOD_SELECT%>">
	<% If apstrComType <> CON_SIIRE Then %>
	<img class="img_right img_button CommandButton" name="imgCmdHacchu"   alt="発注分類マスタ"             src="<%= G_CON_IMG_CMD_HACCHUBUNRUI%>">	
	<% End If %>
    <img class="img_right img_button CommandButton" name="imgCmdEndDateMaster" alt="取扱終了設定" title="取扱終了設定"
     src="<% cwStr(G_CON_IMG_CMD_TENPO_ENDDAYSETTEI) %>">
    <img class="img_right img_button CommandButton" name="imgCmdConfirm" alt="設定状況確認" title="設定状況確認"
     src="<% cwStr(G_CON_IMG_CMD_SETTEI_JYOKYO) %>"   />
</div>

<!-- command.asp -->
<%
'************************************************************************
'*	ファイル名　: command.asp
'*  機能概要　　: コマンド画面を表示
'*  備考　　　　:
'*  更新履歴　　: Rev 12.7.12 新規作成 by 神田
'************************************************************************
%>
<div class="divImageBox">
<%'【左側】%>
	<img src="<% = G_CON_IMG_CMD_INSERT %>"       id="imgNew"         alt="新規登録" class="img_left img_button" />
	<img src="<% = G_CON_IMG_CMD_SEARCH_AGAIN %>" id="imgSearchAgain" alt="再検索"   class="img_left img_button" />
	<img src="<% = G_CON_IMG_CMD_COPY %>"         id="imgCopy"        alt="複写登録" class="img_left img_button img_nodisp" />
<%'【右側】%>
<%	'ﾒﾆｭｰに戻る・閉じる・ﾍﾙﾌﾟﾎﾞﾀﾝ表示
	Call csCommonCommandButton(P_CON_TITLE, Request("hidStartMode"), SYS_PORTAL_ID_KINTAI) %>
	<img src="<% = G_CON_IMG_CMD_DELETE %>" id="imgDelete" alt="削除" class="img_right img_nodisp img_button" />
	<img src="<% = G_CON_IMG_CMD_UPDATE %>" id="imgUpdate" alt="更新" class="img_right img_nodisp img_button" />
</div>

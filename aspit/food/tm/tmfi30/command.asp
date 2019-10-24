<!-- command.asp -->
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  機能概要　　　: ｺﾏﾝﾄﾞ画面を表示
'*  備考　　　　　:
'*  更新履歴　    : Rev12.5.25 新規作成 by 佐藤
'************************************************************************

%>
<div class="divImageBox divImageBoxRed">
<%'【左側】%>
	<img src="<%=G_CON_IMG_CMD_SEARCHEXECUTE%>" id="imgSearch" class="img_left img_button" alt="検索実行" onclick="asjPrepareExecute(1);">
	<img src="<%=G_CON_IMG_CMD_INSERT%>" id="imgInsert" class="img_left img_button" alt="新規登録">
	<img src="<%=G_CON_IMG_CMD_COPY%>" id="imgCopy" class="img_left img_button" alt="複写登録">


<%'【右側】%>

  <%'ﾒﾆｭｰに戻る・閉じる・ﾍﾙﾌﾟﾎﾞﾀﾝ表示
	Call csCommonCommandButton(P_CON_TITLE,Request("hidStartMode"),SYS_PORTAL_ID_URIAGE)
	'設定ﾎﾞﾀﾝ表示　%>
	<img src="<%=G_CON_IMG_CMD_DELETE %>" id="imgDelete" alt="削除" class="img_right img_button" />
	<img src="<%=G_CON_IMG_CMD_UPDATE %>" id="imgUpdate" alt="更新" class="img_right img_button" />

</div>

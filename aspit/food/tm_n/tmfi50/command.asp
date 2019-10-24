<!-- command.asp -->
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  機能概要　　　: ｺﾏﾝﾄﾞ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.11.7 新規作成 by 井上
'************************************************************************
%>
<div class="divImageBox divImageBox_th">
<%	'【左側】
%>	<img src="<%=G_CON_IMG_CMD_SEARCHEXECUTE%>" id="imgSearch" name="imgSearch" class="img_left img_button" 
	 alt="検索実行" onclick="asjPrepareExecute(1);">
	<img src="<%=G_CON_IMG_CMD_COPY%>" id="imgCopy" name="imgCopy" class="img_left img_button" 
	 alt="複写登録" onclick="asjPrepareExecute(2);">
<%
	'【右側】
	'ﾒﾆｭｰに戻る・閉じる・ﾍﾙﾌﾟﾎﾞﾀﾝ表示
	Call csCommonCommandButton(P_CON_TITLE,Request("hidStartMode"),SYS_PORTAL_ID_ORDER)
%>	<img src="<%=G_CON_IMG_CMD_UPDATE %>" id="imgUpdate" name="imgUpdate" class="img_right img_button"
	 alt="更新">
</div>

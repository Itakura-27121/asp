<!-- command.asp -->
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  機能概要　　　: ｺﾏﾝﾄﾞ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.5.14 新規作成 by 小川
'************************************************************************

%>
<div class="divImageBox">
<%'【左側】%>
	<img src="<%=G_CON_IMG_CMD_SEARCHEXECUTE%>" id="imgSearch" name="imgSearch" class="img_left img_button" alt="検索実行" onclick="asjPrepareExecute();">

<%'【右側】%>
  <%'ﾒﾆｭｰに戻る・閉じる・ﾍﾙﾌﾟﾎﾞﾀﾝ表示
	Call csCommonCommandButton(P_CON_TITLE,Request("hidStartMode"),SYS_PORTAL_ID_SHIFT)
  %>
</div>

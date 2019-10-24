<!-- command.asp -->
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  機能概要　　　: ｺﾏﾝﾄﾞ画面を表示
'*  備考　　　　　:
'*  更新履歴　　  : Rev 12.6.27 新勤怠管理4次フェーズ対応 by 江崎
'************************************************************************
%>
<div class="divImageBox">
<%'【左側】%>
	<img src="<%=G_CON_IMG_CMD_SEARCHEXECUTE%>" id="imgSearch" name="imgSearch" class="img_left img_button" alt="検索実行" 
		 onclick="asjBtnCommandOnClick('<%=P_CON_SEARCH%>');">

<%'【右側】%>
  <%'ﾒﾆｭｰに戻る・閉じる・ﾍﾙﾌﾟﾎﾞﾀﾝ表示
	Call csCommonCommandButton(P_CON_TITLE,Request("hidStartMode"),SYS_PORTAL_ID_SHIFT)
	'更新ﾎﾞﾀﾝ　%>
	<img src="<%=G_CON_IMG_CMD_UPDATE%>" id="imgUpdate" alt="更新" class="img_right img_nodisp img_button" 
		 onclick="asjUpdateExec();">
<%	'実績から反映ﾎﾞﾀﾝ　%>
	<img src="<%=G_CON_IMG_CMD_HANNEI_FROM_JISSEKI%>" id="imgRecalc" alt="実績から反映" class="img_right img_nodisp img_button" 
		 onclick="asjBtnCommandOnClick('<%=P_CON_RECALC%>');">
</div>

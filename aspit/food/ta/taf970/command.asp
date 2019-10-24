<!-- command.asp -->
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  機能概要　　　: ｺﾏﾝﾄﾞ画面を表示
'*  備考　　　　　:
'*  更新履歴　　  : Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'************************************************************************
%>

<div class="divImageBox">
<%'【左側】%>
	<img src="<%=G_CON_IMG_CMD_SEARCHEXECUTE%>" id="imgSearch" name="imgSearch" class="img_left img_button" 
		 alt="検索実行" onclick="asjBtnSearchOnClick();">
<%'【右側】%>
  <%'ﾒﾆｭｰに戻るor閉じる・ﾍﾙﾌﾟﾎﾞﾀﾝ表示
	Call csCommonCommandButton(P_CON_TITLE,Request("hidStartMode"),SYS_PORTAL_ID_URIAGE)
	'更新ﾎﾞﾀﾝ　%>
	<img src="<%=G_CON_IMG_CMD_UPDATE%>" id="imgUpdate" alt="更新" class="img_right img_nodisp img_button" 
		 onclick="asjBtnUpdateOnClick();">
</div>

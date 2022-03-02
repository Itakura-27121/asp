<!-- command.asp -->
<%
'************************************************************************
'*	ファイル名　: command.asp
'*  機能概要　　: コマンド画面を表示
'*  備考　　　　:
'*  更新履歴　　: Rev 11.12.13 新規作成 by 神田
'*  　　　　　　: Rev 12.6.13  FL管理表からの遷移を追加 by 神田
'*  　　　　　　: Rev 12.9.14  新勤怠4次フェーズ対応 by 神田
'*  　　　　　　: Rev 14.07.25 勤怠シフト改修一次 by 樋野
'*  　　　　　  : Rev 15.1.16 勤怠シフト改修５次 by 内田
'*  　　　　　  : Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*  　　　　　  : Rev 21.10.14 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'************************************************************************
%>

<%
Sub asMakeHtml_Command()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_Command()
'*  機能概要　: コマンド部メイン処理
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　　: Rev 14.07.29 勤怠シフト改修一次 by 樋野
'*  　　　　　: Rev 15.1.16 勤怠シフト改修５次 by 内田
'************************************************************************
%>
<div class="divImageBox">
<%'【左側】%>
	<img src="<%= G_CON_IMG_CMD_SEARCHEXECUTE %>" id="imgSearch" name="imgSearch" alt="検索実行" border="0" class="img_button img_left" onclick="afKensakuExecute();">
<%'【右側】%>
  <%'ﾒﾆｭｰに戻る・閉じる・ﾍﾙﾌﾟﾎﾞﾀﾝ表示
	Call csCommonCommandButton(P_CON_TITLE,Request("hidStartMode"),SYS_PORTAL_ID_SHIFT)
	'設定ﾎﾞﾀﾝ表示 %>
	<img src="<%= G_CON_IMG_CMD_UPDATE %>" id="imgUpdate" name="imgUpdate" alt="更新" border="0" class="img_button img_right img_nodisp" onclick="afKoushinClick();">
    <% If apblnUseAppApply Then %>
    <img src="<%= G_CON_IMG_CMD_NOTICE_SEND %>" id="imgMailSend" name="imgSearch" alt="通知送信" border="0" class="img_button img_right img_nodisp" onclick="afMailClick();">
    <% Else %>
	<img src="<%= G_CON_IMG_CMD_MAIL_SEND %>" id="imgMailSend" name="imgSearch" alt="メール送信" border="0" class="img_button img_right img_nodisp" onclick="afMailClick();">
    <% End If %>
<%	If apblnBackFlag_tar94 = True Then
	'戻るﾎﾞﾀﾝ表示 %>
	<img src="<%= G_CON_IMG_CMD_BACK_TO_PREURL %>" id="imgBackToPreURL" name="imgBackToPreURL" alt="戻る" border="0" class="img_button img_right" onclick="document.frmPageMove_1.submit();">
<%	End If%>
<%	If apintPageMove = 1 Then
	'戻るﾎﾞﾀﾝ表示 %>
	<img src="<%= G_CON_IMG_CMD_BACK_TO_PREURL %>" id="imgBackToPreURL" name="imgBackToPreURL" alt="戻る" border="0" class="img_button img_right" onclick="document.frmPageMove_2.submit();">
<%	End If%>
</div>

<%'◆FL管理表(tar94*)に戻るための引数◆%>
<form action="<%=LCase("../../ta/tar94" & Clng(Right(Trim(CStr(SESSION("PROCID"))), 1)) & "/default.asp")%>" method="post" id="idFrmPageMove_1" name="frmPageMove_1">
	<input type="hidden" value="<%=CStr(Request("sessID"))%>"       name="sessID"/>
	<input type="hidden" value="<%=CStr(Request("wkCreateDate"))%>" name="wkCreateDate"/>
	<input type="hidden" value="<%=CStr(Request("selKigyo"))%>"     name="selKigyo"/>
	<input type="hidden" value="<%=CStr(Request("selTenpo"))%>"     name="selTenpo"/>
	<input type="hidden" value="<%=CStr(Request("selUriage"))%>"    name="selUriage"/>
	<input type="hidden" value="1" name="backFlgtef06"/>
	<input type="hidden" value="<%=CStr(Request("hidStartMode"))%>" name="hidStartMode"/>
</form>

<%'◆FL管理表以外の遷移元へ戻るための引数◆%>
<form action="<%=Request("hidBackUrl")%>" method="post" id="idFrmPageMove_2" name="frmPageMove_2">
	<input type="hidden" name="hidPageMove" value="2">
	<input type="hidden" name="hidBackInfo" value="<% cwStr(Request("hidBackInfo")) %>">
<%	Call csSessionCheck_hiddenHtml()%>
</form>

<%
End Sub
%>

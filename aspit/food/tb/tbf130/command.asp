<!-- command.asp -->
<%
'************************************************************************
'*	ファイル名　: command.asp
'*  機能概要　　: コマンド画面を表示
'*  備考　　　　:
'*  更新履歴　　: Rev 12.7.2 新規作成 by 神田
'************************************************************************
%>

<%
Sub asMakeHtml_Command()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_Command()
'*  機能概要　: コマンド部メイン処理
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.7.2 新規作成 by 神田
'************************************************************************
%>
<div class="divImageBox">
<%'【左側】%>
	<img src="<% = G_CON_IMG_CMD_FILEDOWNLOAD %>" id="imgFileDL" alt="ファイルレイアウトDL" class="img_left img_button">
<%'【右側】%>
  <%'ﾒﾆｭｰに戻る・閉じる・ﾍﾙﾌﾟﾎﾞﾀﾝ表示
	Call csCommonCommandButton(P_CON_TITLE,Request("hidStartMode"),SYS_PORTAL_ID_KINTAI)%>
</div>

<form name="frmFileDL" action="default.asp" method="post" onsubmit="return false;">
	<input type="hidden" name="hidPhase" value="<%= P_CON_PHASE_DOWNUOLAD %>">
</form>
<%
End Sub
%>

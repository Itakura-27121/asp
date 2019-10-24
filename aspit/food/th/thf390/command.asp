<!-- command.asp -->
<%
'************************************************************************
'*  ファイル名	: command.asp
'*  機能概要	: ｺﾏﾝﾄﾞ画面を表示
'*  備考		:
'*  更新履歴　　: Rev 12.10.22  新規作成 by tamura
'************************************************************************
%>
<div class="divImageBox">
<%'【左側】%>
	<img src="<%=P_CON_IMG_ICON_HACCHUYOSOKUJIKKOU%>" id="imgMathYosoku" name="imgMathYosoku" class="img_left img_button" style="display:none;" alt="発注予測実行">
	<img src="<%=P_CON_IMG_ICON_YOSOKUKEKKAHYOUJI%>" id="imgMathResult" name="imgMathResult" class="img_left img_button" style="display:none;" alt="予測結果表示">

<%'【右側】
	Dim xMsg
	
	xMsg = Replace(MSG_COMF001, "{0}", P_CON_TITLE)
	
	Select Case CStr(Request("hidStartMode"))
		Case "0", ""
%>
<img src="<% = G_CON_IMG_CMD_BACK_TO_MENU %>" id="imgBackToMenu" alt="メニューに戻る" class="img_right img_button" />
<form name="frmMenu" action="../../../food/menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" target="_parent" onsubmit="return false">
</form>
<%
		Case "2"
%>
<img src="<% = G_CON_IMG_CMD_CLOSE_WIN %>" id="imgClose" alt="閉じる" class="img_right img_button" onclick="if(confirm('<% = xMsg %>')) {window.close();}" />
<%
	End Select
	If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
	  If cfVisibleHelp(SYS_PORTAL_ID_ORDER) Then
	  
%>
<img src="<% = G_CON_IMG_CMD_HELP %>" id="imgHelp" alt="ヘルプ" class="img_right img_button" />
<%
		If cfEqDeviceType(G_CON_DEVICE_ANDROID) Then
			%><div style="display:none"><a id="idHelpUrl" href="<% = cfGetHelpURL() %>">help</a></div><%
		End If
	  End If
	End If
%>
<%' 更新ﾎﾞﾀﾝ表示%>
	<img src="<%=G_CON_IMG_CMD_UPDATE%>" id="imgUpdate" name="imgUpdate" class="img_right img_button" style="display:none;" alt="更新">
</div>

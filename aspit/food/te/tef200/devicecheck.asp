<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="const.asp"-->
<!--#INCLUDE FILE="error.asp"-->

<!--#INCLUDE FILE="../common/password/setPassword.asp"-->

<%
'************************************************************************
'*  ファイル名　　: default.asp
'*  機能概要　　　: URL起動初期画面を表示
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 12.9.5 新規作成 by 神田
'************************************************************************
%>

<%

	Call asMain()


Sub asMain()
'************************************************************************
'*  関数名　　　: Sub asMain()
'*  機能概要　　: 初期処理
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'************************************************************************
Dim objBASP

	'①URLより引き継ぎデータを取得
	Set objBASP = Server.CreateObject("BASP21")
	aplngKigyoCd  = objBASP.base64(Request("key1"), 1)
	aplngShainCd  = objBASP.base64(Request("key2"), 1)
	apstrDateFrom = objBASP.base64(Request("key3"), 1)
	apstrDateTo   = objBASP.base64(Request("key4"), 1)
	Set objBASP = Nothing


	If Not cfSetPassWord_CheckMaster(aplngKigyoCd, aplngShainCd, apstrDateFrom, True) Then
	'パスワード要求無し
		Call asMainHtml()
	Else
	'パスワード要求有り
		Call csSetPassWord_Main(aplngKigyoCd, aplngShainCd, "TEF200")
	End If

End Sub
%>

<%
Sub asMainHtml()
'************************************************************************
'*  関数名　　　: Sub asMainHtml()
'*  機能概要　　: 初期処理
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'************************************************************************
Dim xAspFileURL
Dim xButtonFlag

	'携帯端末かを判断⇒携帯だったらmobileのaspに遷移
	xButtonFlag = False
	If (cfSetPassWord_IsMobile) Then
		xAspFileURL = "../../mobile/tef200/default.asp"
		xButtonFlag = True
	Else
		xAspFileURL = "../tef200/default.asp"
	End If
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
</head>
<%	If xButtonFlag Then%>
<body>
<%	Else%>
<body onload="document.frmDeviceCheck.submit();">
<%	End If%>
	<form name="frmDeviceCheck" action="<%= xAspFileURL%>" target="_self" method="POST">
<%	If xButtonFlag Then%>
		<table width="100%">
			<tr><td align="center">
			<br>
			<input type="submit" name="btnSubmit" value="シフト申請入力">
			</td></tr>
		</table>
<%	End If%>
		<input type="hidden" name="KigyoCode" value="<%= aplngKigyoCd%>">
		<input type="hidden" name="ShainCode" value="<%= aplngShainCd%>">
		<input type="hidden" name="DateFrom"  value="<%= apstrDateFrom%>">
		<input type="hidden" name="DateTo"    value="<%= apstrDateTo%>">
		<%'フェーズ設定%>
		<input type="hidden" name="hidPhase" value="<%= P_CON_PHASE_START %>">
		<%'携帯用%>
		<input type="hidden" name="selYearFrom"  value="<%= Left(apstrDateFrom,4) %>">
		<input type="hidden" name="selMonthFrom" value="<%= Mid(apstrDateFrom,6,2) %>">
		<input type="hidden" name="selDateFrom"  value="<%= Right(apstrDateFrom,2) %>">
		<input type="hidden" name="selYearTo"  value="<%= Left(apstrDateTo,4) %>">
		<input type="hidden" name="selMonthTo" value="<%= Mid(apstrDateTo,6,2) %>">
		<input type="hidden" name="selDateTo"  value="<%= Right(apstrDateTo,2) %>">
	</form>
	</div>
</body>
</html>
<%
End Sub
%>

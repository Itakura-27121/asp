<%@ Language=VBScript %>
<% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　　: syain_search.asp
'*  機能概要　　　: 従業員追加処理
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 11.10.4 新規作成 by 神田
'************************************************************************
%>
<%
	'メイン
	Call asMain

Sub asMain()

Dim xHikisuu

	'セッションチェック
	If Not cfSessionChk() Then Exit Sub

	xHikisuu = ""
	xHikisuu = xHikisuu & "?hidKigyoCd=" & Request("hidKigyoCd")
	xHikisuu = xHikisuu & "&hidTenpoCd=" & Request("hidTenpoCd")
	xHikisuu = xHikisuu & "&hidBushoCd=" & Request("hidBushoCd")
	xHikisuu = xHikisuu & "&hidDate=" & Request("hidDate")
	xHikisuu = xHikisuu & "&hidBaseDate=" & Request("hidBaseDate")
	xHikisuu = xHikisuu & "&hidSessionId='" & Request("hidSessionId") & "'"
	xHikisuu = xHikisuu & "&hidCreateDate='" & Request("hidCreateDate") & "'"
	xHikisuu = xHikisuu & "&hidKaisiTime=" & Request("hidKaisiTime")

'HTML文作成
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>従業員検索</title>
</head>
<frameset frameborder="YES" border="0" rows="270,*,65"> 
	<frame name="fraHed" scrolling="auto" src="hed.asp<%=xHikisuu%>">
	<frame name="fraBody" scrolling="auto" src="body.asp">
	<frame name="fraBottom" scrolling="auto" src="bottom.asp">
</frameset>
</html>
<%
End Sub
%>
<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="common.asp"-->
<!--#INCLUDE FILE="../common_t/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: error.asp
'*  機能概要	: エラー画面を表示
'*  備考		:
'*  更新履歴	: Rev 11.4.25 新規作成 by 鈴木
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	Dim xTopText
	Dim xTopOnClick
	Dim xTopUrl
	
	'初期化
	xTopText    = ""
	xTopOnClick = ""
	xTopUrl     = ""
	
	'TOPボタンの情報を取得
	xSql = ""
	xSql = xSql & "SELECT TOPﾎﾞﾀﾝ設定"
	xSql = xSql & "     , TOPURL"
	xSql = xSql & "  FROM M_ｼｽﾃﾑ企業別設定"
	xSql = xSql & " WHERE 利用区分 = " & afGetUserKbn()
	xSql = xSql & "   AND 企業CD   = " & Session("Wk_ComCd")
	xSql = xSql & "   AND ｼｽﾃﾑID   = " & Request("hidSystemId")
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_SUCCESS
			If xTempTbl(0, 0) = "0" Then
				xTopText = "閉じる"
				xTopOnClick  = "top.window.close();"
			Else
				xTopText = "TOPへ戻る"
				xTopOnClick = "afLocationTop();"
				If xTempTbl(1, 0) <> "" Then
					xTopUrl = xTempTbl(1, 0)
				Else
					xTopUrl = Application("portal")
				End If
			End If
			
		Case Else
			xTopText = "TOPへ戻る"
			xTopOnClick = "afLocationTop();"
			xTopUrl = Application("portal")
	End Select
	
	'HTML出力
	If CStr(Request("hidFlagFrame")) = "1" Then
		Call asErrorHtmlFrame
	Else
		Call asErrorHtmlFrame
	End If
	
%>

<%
Sub asErrorHtmlFrame()
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%= G_CONL_CSS_FRAME%>">
<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();

// TOPページへ遷移
function afLocationTop() {
	document.location.href="<%= xTopUrl%>"
}

//-->
</script>
</head>
<body class="ErrorMessageWrapper">
<table width="100%" height="100%">
<tr align="center">
	<td>
		<%
		Select Case Trim(CStr(Request("hidErrorCd")))
			Case "10"
				Response.Write(MSG_INF005_2)
			Case Else
				Response.Write(MSG_ERR001)
		End Select
		%>
		<br><br>
		<input type="button" value="<%= xTopText%>" onclick="<%= xTopOnClick%>">
	</td>
</tr>
</table>
</body>
</html>
<%
End Sub
%>
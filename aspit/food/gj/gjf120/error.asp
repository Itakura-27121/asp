<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　　: error.asp
'*  版数　　　　　: 002
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/13 Ver 001 版数を001とする  by 山本
'*  　　　　　　　: 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'************************************************************************
%>

<%
Dim xMessage

	'デフォルト(一応...)
	xMessage = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"

	'メッセージの設定
	Select Case Request("hidErrorCd")
		Case "1"
			xMessage = "検索データはありませんでした"
		Case "99"
		'データベースエラー処理
			xMessage = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	End Select
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<script language="javascript">
<!--
	history.forward(); 
-->
</script>
</head>

<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
		<center>
			<font color="red"><strong><%= xMessage %></strong></font>
		<p>
		<!--ﾒﾆｭｰ画面に戻る-->
<%	If CStr(Trim(Request("hidMenuDisplay"))) = "1" Then%>
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
			<input type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1>
		</form>
<%	End If%>
		</center>
		</td>
	</tr>
	</table>
</body>

</html>
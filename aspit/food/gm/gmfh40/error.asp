<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  版数　　　　　: 001
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/11/24 Ver 001 版数を001とする  by 神田
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=Master_StyleSheet%>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
</head>

<%
Dim xErrMsg

	Select Case Request("errorCd")
			
		Case "3"
			xErrMsg = "仕入先マスタ関連に必要なデータが存在しませんでした"
			
		Case "5"'
			xErrMsg = "ロケーションマスタ関連に必要なデータが存在しませんでした"
			
		Case "7"'
			xErrMsg = "営業所マスタ関連に必要なデータが存在しませんでした"
			
		Case "99"
		'データベースエラー処理
			xErrMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select
%>
<body>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
	<td nowrap align="center">
		<center>
			<font color="red"><strong><%=xErrMsg%><br></strong></font>
			<p>
			<!--ﾒﾆｭｰ画面に戻る-->
			<form action="../../menu/default.asp?hidMenuType=<%=Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
			<input type="submit" value="ﾒﾆｭｰに戻る" style="height: 25px; width: 100px" id=submit1 name=submit1>
			</form>
		</center>
	</td>
	</tr>
	</table>
</body>
</html>
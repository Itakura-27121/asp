<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  版数　　　　　: 001
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/08/26 Ver 001 版数を001とする  by 神田
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="const.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=MASTER_STYLESHEET%>">
</head>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<%'■■ｴﾗｰﾒｯｾｰｼﾞ■■%>
				<%Select Case Cint(Request("ErrorCd"))%>

				<%'ﾃﾞｰﾀ無し%>
				<%Case SQL_DATA_NONE%>
					<font color="red"><strong>企業仕入先マスタにデータがありませんでした。</strong></font>

				<%'ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ処理%>
				<%Case SQL_NG%>
					<font color="red"><strong>処理がタイムアウトになりました。<br>時間をおいて再度実行してください。</strong></font>
				<%End Select%>
				<p>
				<!--閉じる-->
				<form action="Javascript:window.close();" method="POST" name="frmTojiru" target="_self" onsubmit="return false">
					<input type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1 onclick="frmTojiru.submit();">
				</form>
				</center>
			</td>
		</tr>
	</table>
</body>
</html>
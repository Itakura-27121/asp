<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ｴﾗｰ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2005/03/21 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
</head>
<SCRIPT Language="JavaScript">
<!--
	history.forward();	//ブラウザの戻るボタンを無効化
//-->
</SCRIPT>

<%
Dim agintErrCd

	agintErrCd = Request("errorCd")
	'ﾒｲﾝ処理
	call asMain

Sub asMain()

Dim xErrMsg		'ｴﾗｰﾒｯｾｰｼﾞ
 
	select case agintErrCd
	case "1"
		xErrMsg = "仕入先関連マスタに必要なデータが存在しませんでした"
	case "10"
		xErrMsg = "入力した発注日を過ぎました<br>発注条件指定からやり直してください"
	case "11"
		xErrMsg = "締時間をまたいでの発注入力はできません"
	case "99"
	'DBｴﾗｰ処理
		xErrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select

%>
<body>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
		<center><font color="red" ><strong><%=xErrMsg%><br></strong></font>
<%
	if agintErrCd = "9" or agintErrCd = "10" then
%>
		<!--発注条件指定に戻る-->
		<form action="../ghf010/default.asp" method="POST" name="frmHacchujokyo" target="_top">
			<INPUT type="submit" value="発注条件指定に戻る" style="HEIGHT: 25px; WIDTH: 130px"></form>
<%
	else
%>
		<p>
		<input type="button" value="閉じる" onclick="parent.window.close();" id=button2 name=button2>
		<!--ﾒﾆｭｰ画面に戻る-->
		<!--
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
			<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1></form>
		-->
<%
	end if
%>		
		</center></td></tr>
	</table>

</body>
</html>

<%
End sub
%>
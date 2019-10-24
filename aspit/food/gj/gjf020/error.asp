<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名	: error.asp
'*  機能概要　　: エラー画面を表示
'*  備考　　　　:
'*  更新履歴　　: Rev.11.6.22 CK在庫管理対応 by 田坂
'************************************************************************
Dim xMsg
select case Cint(Request("errorCd"))
case P_CON_ERR_DATABASE_ERROR
	xMsg="処理がタイムアウトになりました</br>時間をおいて再度実行してください"
end select
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<title><%=P_CON_TITLE%></title>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

	function asCloseWin()
	{
	    top.window.close();
	}
//-->
</script>
</head>

<body>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
		<font color="red"><strong><%=xMsg%><br></strong></font>
		<%
		Select Case SESSION("PROCID")
		'仕入先ログイン時
		Case P_CON_PROGRAM_ID_SHIIRE
		%>
			<form target="RptFrame" id=form1 name=form1>
				<input type="button" value="閉じる" style="height:25px; width:80px;" onclick="asCloseWin();" id=button1 name=button1>
			</form>
		<%
		Case P_CON_PROGRAM_ID_KIGYOU
		%>
			<p>
			<!--ﾒﾆｭｰ画面に戻る-->
			<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
				<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1></form>
		<%
		End Select
		%>
	</center>
	</td></tr></table>
	
</body>
</html>
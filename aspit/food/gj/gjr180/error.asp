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
'*  ファイル名　  : error.asp
'*  版数　　　　　: 001
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2009/02/18 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xMsg
	Select Case Request("errorCd")
		Case "1"
			xMsg="店舗仕入先選択マスタが登録されていません<br>企業様にお問い合わせください"
		Case "99"
			xMsg="処理がタイムアウトになりました</br>時間をおいて再度実行してください"
	End Select
%>
<html>
<head>
<meta http-equiv="Content-Type" content="text/html; charset=x-sjis">
<meta name="GENERATOR" content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<title>ﾙｰﾄ別ﾋﾟｯｷﾝｸﾞﾘｽﾄｴﾗｰ</title>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>
<body>
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<tr align="center">
	<td nowrap align="center">
		<center>
		<font color="red"><strong><%=xMsg%><br></strong></font>
		<p>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
			<input type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT:25px; WIDTH:100px">
		</form>
		</center>
	</td>
</tr>
</table>
</body>
</html>

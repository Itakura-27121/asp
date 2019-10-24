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
'*  ファイル名      : error.asp
'*  版数            : 001
'*  機能概要        : エラー画面を表示
'*  備考            :
'*  更新履歴        : 2010/06/11 Rev 10.6.11 新規登録 by oisi
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
<title>未検品伝票ダウンロード</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>
<%
Dim xMsg

	Select Case CStr(Request("errorCd"))
	Case "1"
		xMsg="企業マスタにデータがありません"
	Case "2"
		xMsg="店舗マスタにデータがありません"
	Case "3"
		xMsg="地区マスタにデータがありません"
	Case "4"
		xMsg="業態マスタにデータがありません"
	Case "5"
		xMsg="科目マスタにデータがありません"
	Case "6"
		xMsg="大分類マスタにデータがありません"
	Case "7"
		xMsg="店舗仕入先マスタにデータがありません"
	Case Else
	'データベースエラー処理
		xMsg="処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
	End Select
%>
	
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center" height="100%">
		<td NOWRAP align="center" width="100%">
			<font color="red"><strong><%=xMsg%><br></strong></font>
			<p>
			<!--ﾒﾆｭｰ画面に戻る-->
			<form method="POST" name="frmMenu" target="_parent"
			 action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>">
				<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1>
			</form>
		</td>
	</tr>
	</table>
</body>
</html>

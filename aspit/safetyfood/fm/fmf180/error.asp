<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　: error.asp
'*  版数　　　　: 001
'*  機能概要　　: ﾃﾞｰﾀ無しを表示
'*  備考　　　　:
'*  更新履歴　　: 2010/10/14 Ver 001 新規作成  by 神田
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">

<script language="javascript">
<!--
	history.forward(); 
-->
</script>

<title>データベースエラー</title>
</head>
<body>
<%
Dim xMsg
	
	'ｴﾗｰﾒｯｾｰｼﾞ
	Select Case Cstr(Request("errCd"))
	
	Case "1"
		xMsg = "仕入先データを取得できませんでした"
	
	Case "99"
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	
	End Select
%>
<table class="tblCommand" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
			<center>
				<font color="red"><strong><%=xMsg%></strong></font>
				<p>
				<%'ﾒﾆｭｰに戻る%>
				<form action="../../../food/menu/default.asp?hidMenuType=<%=Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
					<input type="submit" value="メニューに戻る" style="HEIGHT: 25px; WIDTH: 110px" id="submit1" name="submit1">
				</form>
			</center>
		</td>
	</tr>
</table>
</body>
</html>

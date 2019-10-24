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
'*  ファイル名　　: pop_information.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 項目説明画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/04/22 Rev 11.4.22 新規作成 by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<title>FC管理マスタ 項目説明</title>
</head>

<body>
	<table align="center" width="520px" border="0" cellspacing="0" cellpadding="0">
	<tr height="30px">
		<td align="right">
			<input type="button" value="閉じる" onclick="window.close();">
		</td>
	</td>
	<tr><td align="center">
		<table width="520px" align="center" border="1" cellspacing="1" cellpadding="1"
		 bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr bgcolor="<%=MASTER_TABLE_TITLE%>">
			<td>
				<font color="white">項目説明</font>
			</td>
		</tr>
		<tr bgcolor="<%=MASTER_TABLE_FIELD%>">
			<td>
			<table width="100%" border="0">
			<tr height="50px">
				<td>&nbsp;請求書には、請求元情報として、所在地１・所在地２・企業名称を表示します。
					<br>
					&nbsp;請求書に、上記以外を表示させたい場合に請求元情報１・請求元情報２・請求元情報３を
					<br>
					&nbsp;入力してください。
				</td>
			</tr>
			<tr height="36px">
				<td>&nbsp;※&nbsp;請求元情報１・請求元情報２・請求元情報３のいづれかが入力されている場合、
					<br>
					&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;請求書には、請求元情報１・請求元情報２・請求元情報３が優先されて表示されます。
				</td>
			</tr>
			</table>
			</td>
		</tr>
		</table>
	</td></tr>
	</table>
</body>
</html>
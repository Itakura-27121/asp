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
'*  ファイル名　　: head.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索条件を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/06/15 Ver 001 版数を001とする by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%= SUBWIN_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
</head>
<%
	
	'メイン
	Call asMain


Sub asMain()

	'セッションチェック
	If Not cfSessionChk() Then Exit Sub

'HTML文作成
%>
<body bgcolor="papayawhip">

<form method="post" name="frmSearch" target="fraBody"
 action="body.asp?selShiire=<%=Request.QueryString("selShiire")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&apstrTenpo=<%=Request.QueryString("apstrTenpo")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>">
	
	<input type="hidden" name="hidKensakuHoukou" value=0>
	<input type="hidden" name="hidRcdNumber" value="0">
	
	<!-- ﾀｲﾄﾙ -->
	<table width="240px" height="20px" align="center" border="1" cellspacing="1" cellpadding="2"
	 bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
				<font color=white>仕入先選択</font>
			</td>
		</tr>
	</table>
	<!-- 検索項目 -->
	<table width="240px" height="20px" align="center" border="1" cellspacing="1" cellpadding="2" 
	 bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td nowrap align="left" width="65px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
				<font color="white">表示件数</font>
			</td>
			<td nowrap bgcolor="<% = SUBWIN_TABLE_FIELD %>" >
				<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
					<option value=5>5</option>
					<option value=10 selected>10</option>
					<option value=15>15</option>
					<option value=20>20</option>
					<option value=25>25</option>
				</select>件
			</td>
		</tr>
		<tr>
			<td nowrap align="left" width="65px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
				<font color=white>コード</font>
			</td>
			<td nowrap align="center" bgcolor="<% = SUBWIN_TABLE_FIELD %>">
				<input type="text" name="txtFrom" style="height: 22px; width: 63px" maxlength=8 style="text-align:right; ime-mode:disabled">
				～
				<input type="text" name="txtTo" style="height: 22px; width: 63px" maxlength=8 style="text-align:right; ime-mode:disabled">
			</td>
		</tr>
		<tr>
			<td nowrap align="left" width="65px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
				<font color=white>名称</font>
			</td>
			<td nowrap align="center" bgcolor="<% = SUBWIN_TABLE_FIELD %>">
				＊<input type="text" name="txtKana" style="height: 22px; width: 135px">＊
			</td>
		</tr>
	</table>
</form>
</body>
</html>
<%
End Sub
%>

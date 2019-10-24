<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : usersearch.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴      : 2007/12/11 Rev 7.12.10 新規作成 by 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
</head>
<script Language="JavaScript">
<!--
history.forward();

function ajSubmit(){
	frmlist.submit();
}
//-->
</script>

<%

	'メイン処理
	call Main		

	
Sub Main()
'************************************************************************
'*  関数名　　: Main() 
'*  版数　　　: 001
'*  機能概要　: Main処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/11 Rev 7.12.11 新規作成 by 山村
'************************************************************************
	
	'セッションチェック
	if not cfSessionChk then exit sub
				
	call asEditHtml
	
end sub


Sub asEditHtml
'************************************************************************
'*  関数名　　: asEditHtml() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/11 Rev 7.12.11 新規作成 by 山村
'************************************************************************
Dim xIdx
Dim xFileNm
Dim xSearchKey
	
Const CON_RETUNO=0
Const CON_KOMOKUNM=1
Const CON_SUM=2
Const CON_FILENM=3
Const CON_SEARCHKEY=4
%>
<body>

	<center>
	<table width="370px" align="center">
	<tr valign="top"><td>
		<form action="userset.asp" method="POST" name="frmlist" target="fraPopList">
		<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
		<tr height="22px" align="center" bgcolor="<% = GI_TABLE_TITLE %>">
			<td width="*" colspan="2">
				<font color="white">ユーザ検索</font></td></tr>
		<tr height="22px"> 
			<td width="80px" nowrap align="left" bgcolor="<% = GI_TABLE_TITLE %>">
				<font color="white">ユーザ名</font></td> 
			<td nowrap align="center" bgcolor="<% = GI_TABLE_FIELD %>">
				＊<input type="text" name="txtUser" style="width:270px;height:23px">＊</td></tr>
		<tr height="22px"> 
			<td align="left" bgcolor="<% = GI_TABLE_TITLE %>">
				<font color="white">利用可否</font></td> 
			<td align="left" bgcolor="<% = GI_TABLE_FIELD %>">
				<input type="radio" name="rdoRiyo" value="0" checked>全て
				<input type="radio" name="rdoRiyo" value="1">使用可
				<input type="radio" name="rdoRiyo" value="2">使用不可</td></tr>
		<tr height="22px"> 
			<td align="left" bgcolor="<% = GI_TABLE_TITLE %>">
				<font color="white">ﾕｰｻﾞID</font></td> 
			<td align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap>
				<input type="text" name="txtUserIDF" style="width:90px;height:23px" maxlength="8">～
				<input type="text" name="txtUserIDT" style="width:90px;height:23px" maxlength="8"></td></tr>
		</table>
		<br>
		<center>
			<input type="button" name="btnSearch" style="width:90px;height:23px" onclick="ajSubmit();" value="検索">　
			<input type="button" name="btnClose" style="width:90px;height:23px" onclick="top.window.close();" value="閉じる">　
			<input type="button" name="btnReset" style="width:90px;height:23px" onclick="reset();" value="クリア">
			<input type="hidden" name="hidPatternID" value="<%=Request("hidPatternID")%>">
		</center>
		</form>
	</center>
	
</body>
</html>
<%
end sub
%>

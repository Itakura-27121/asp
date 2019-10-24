<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/07/12 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

var subWin
function afOpenWindow(apselTenpo)
{
	var url
	var option
	url = 'last.asp?selTenpoList=' + apselTenpo

	option = 'width=200,height=200,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}

//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}
//デフォルト表示件数の取得
function asSetKensu()
{
	var apintKensu = csGetCookie("DefaultKensu");
	if (apintKensu==""){
		apintKensu=15;
		}
		
	frmList.selHyoujiKensuList.value=apintKensu;
	frmCommand.selHyoujiKensuList.value=apintKensu;
	
	frmList.submit();
	frmCommand.submit();

}
-->
</script>

<%
	call csGetCookie
	
%>
<body onload="asSetKensu();" onunload="asWindowChk();">
	<table border=0 cellspacing=0 cellpadding=0 align="left">
	<tr>
		<td nowrap width=175px valign=top>
		<!--タイトル画像-->
		<img SRC="images/syainm_title.gif" width="170" height="40">
		</td>
	</tr>
	</table>

	<table border="1" cellspacing="1" cellpadding="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
			<font color="white">USER</font></td>
		<td colspan="3" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" width="100px">
			<% = Session("LogonID") %></td>
	</tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width=60px height=12px nowrap>
			<font color="white">企業名</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height=12px nowrap>
			<% = Session("wk_ComName") %>
		</td></tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width=60px height=12px nowrap>
			<font color="white">店舗名</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height=12px nowrap>
			<% = Session("wk_BrcName") %>
		</td>
		<form name="frmList" target="fraList" action="list.asp" method="post">
<%	if cint(Session("WK_ComType"))=4 then	%>
			<input type="hidden" name="hidKensakuHoukou" value="0">
<%	end if	%>
			<input type="hidden" name="selHyoujiKensuList"></form>		
		<form name="frmCommand" target="fraCommand" action="command.asp" method="post">
			<input type="hidden" name="selHyoujiKensuList"></form></tr>
	</table>

</body>
</html>
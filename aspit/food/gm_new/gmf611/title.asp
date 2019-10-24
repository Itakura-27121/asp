<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2005/04/25 Ver 1.0.0 gmf610をFC対応用に改造して作成  by 後藤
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
//FC対応。企業、店舗データを渡すように修正 2005/04/25 by goto ----------s
function afOpenWindow(apselKigyo,apselTenpo)
{
	var url
	var option
	url = 'last.asp?selTenpoList=' + apselTenpo + '&selKigyoList=' + apselKigyo

	option = 'width=200,height=300,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
//FC対応 2005/04/25 by goto ----------e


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
		<% 'FC対応 2005/04/25 by goto -------------s %>
		<img SRC="../gmf610/images/syainm_title.gif" width="170" height="40">
		<% 'FC対応 2005/04/25 by goto -------------e %>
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
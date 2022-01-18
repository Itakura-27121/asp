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
'*  ファイル名  : title.asp
'*  機能概要    : タイトル画面を表示
'*  備考        :
'*  更新履歴    : 2001/01/10 Ver 001 版数を001とする  by 山村
'*              : 2001/07/13 Ver 002 リンク表示Java追加 by 山村
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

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
var subWin;

//ウインドウを開く・データセット
function asOpenWin(aplngGyotaiCd,aplngMenuCd)
{
	var apstrUrl;
	 
	apstrUrl="../gmf570/default.asp";
 
    subWin = window.open(apstrUrl + "?hidGyotaiCd=" + aplngGyotaiCd + "&hidMenuCd=" + aplngMenuCd
    ,"subWin"
    ,"toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=yes");
}

function asCloseSubwin()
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
//-->
</script>

<% 
	call csGetCookie

%>
<body onload="asSetKensu();" onunload="asCloseSubwin();">
<div style="min-width: 680px;">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" ALIGN="left">
	<tr>
		<td NOWRAP width="175px" valign="top">
		<!--タイトル画像-->
			<img SRC="images/menum_title.gif" WIDTH="170" HEIGHT="40">
		</td>
	</tr>
	</table>

	<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
			<font color="white">USER</font>
		</td>
		<td colspan="3" NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px">
			<% = Session("LogonID") %>
		</td>
	</tr>

	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
			<font color="white">企業名</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP>
			<% = Session("wk_ComName") %>
		</td>

		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="45px" height="12px" NOWRAP>
			<font color="white">店舗名</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP>
			<% = Session("wk_BrcName") %>
		</td>
	</tr>

		<form name="frmList" target="fraList" action="list.asp" method="post">
			<input type="hidden" name="hidKensakuHoukou" value="0">
			<input type="hidden" name="selHyoujiKensuList">
		</form>		
		<form name="frmCommand" target="fraCommand" action="command.asp" method="post">
			<input type="hidden" name="selHyoujiKensuList">
		</form>		
	</table>
</div>
</body>
</html>

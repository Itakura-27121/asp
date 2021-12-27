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
'*  機能概要    : ﾀｲﾄﾙ部表示
'*  備考        :
'*  更新履歴    : 2006/02/20 Rev 6.2.23 新規作成 by Abe
'*              : Rev 21.12.27 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>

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

//デフォルト表示件数の取得
function asSetKensu()
{
	var apintKensu = csGetCookie("DefaultKensu");
	if (apintKensu==""){
		apintKensu=15;
	}

	frmTenpoList.selHyoujiKensuList.value=apintKensu;
	frmCommand.selHyoujiKensuList.value=apintKensu;
	
	frmTenpoList.submit();
	frmCommand.submit();

}

-->
</script>

<%
	Call csGetCookie()
%>
<body onload="asSetKensu();">
    <div style="min-width: 480px;">
        <table border="0" cellspacing="0" cellpadding="0" align="left">
        <tr height="24px">
            <td nowrap width="175px" valign="top"><!--タイトル画像--><img SRC="images/gmfc60.gif" WIDTH="200" HEIGHT="40"></td>
        </tr>
        </table>
        <table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
        <tr height="22px">
            <td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap><font color="white">USER</font></td>
            <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" width="200px"><% = Session("LogonID") %></td>
        </tr>
        <tr height="22px">
            <td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap><font color="white">企業名</font></td>
            <td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap><% = Session("wk_ComName") %></td>
        </tr>
        <tr height="22px">
            <td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap><font color="white">店舗名</font></td>
            <td bgcolor="<% = MASTER_TABLE_FIELD %>" width="200px"><% = Session("wk_BrcName") %></td>
        </tr>
        </table>
    </div>
    <form name="frmTenpoList" target="fraTenpoList" action="list.asp" method="post">
        <input type="hidden" name="hidKensakuHoukou" value="0">
        <input type="hidden" name="hidRcdNumber" value="0">
        <input type="hidden" name="selHyoujiKensuList">
    </form>
    <form name="frmCommand" target="fraCommand" action="command.asp" method="post">
        <input type="hidden" name="selHyoujiKensuList">
    </form>
</body>
</html>

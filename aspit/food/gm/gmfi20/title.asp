<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : title.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2011/06/20 rev 11.6.20 新規作成 山村
'*              : Rev 21.12.27 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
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
-->
</script>

<%
	call csGetCookie
%>
<body onload="asSetKensu();">
    <div style="min-width: 455px;">
        <table BORDER="0" CELLSPACING="0" CELLPADDING="0" ALIGN="left">
        <tr>
            <td NOWRAP width="200px" valign="top">
                <!--タイトル画像-->
                <img SRC="images/gmfi20.gif" HEIGHT="40">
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
            <td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
                <font color="white">営業所名</font>
            </td>
            <td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" nowrap>
                <% = Session("wk_BrcName") %>&nbsp;
            </td>
        </tr>
        </table>
    </div>
    <form name="frmList" target="fraList" action="list.asp" method="post">
        <input type="hidden" name="hidKensakuHoukou" value="0">
        <input type="hidden" name="selHyoujiKensuList" value="">
    </form>
    <form name="frmCommand" target="fraCommand" action="command.asp" method="post">
        <input type="hidden" name="selHyoujiKensuList">
    </form>
</body>
</html>

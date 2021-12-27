<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名  : title.asp
'*  機能概要    : タイトル画面を表示
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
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
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<body>
    <div style="min-width: 435px;">
        <table BORDER="0" CELLSPACING="0" CELLPADDING="0" ALIGN="LEFT">
        <tr>
            <td NOWRAP WIDTH="175px" VALIGN="top">
                <!--タイトル画像-->
                <img SRC="images/menubunruisentaku.gif" WIDTH="200" HEIGHT="40" ALT="メニュー分類選択マスタ">
            </td>
        </tr>
        </table>
        <table BORDER="1" CELLSPACING="1" CELLPADDING="2"
         BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
         BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
         BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
        <tr>
            <td NOWRAP BGCOLOR="<% = MASTER_TABLE_TITLE %>" WIDTH="60px" HEIGHT="12px">
                <font color="white">USER</font>
            </td>
            <td COLSPAN="3" NOWRAP BGCOLOR="<% = MASTER_TABLE_FIELD %>" WIDTH="100px" HEIGHT="12px">
                <% = Session("LogonID") %>
            </td>
        </tr>
        <tr>
            <td NOWRAP BGCOLOR="<% = MASTER_TABLE_TITLE %>" WIDTH="60px" HEIGHT="12px">
                <font color="white">企業名</font>
            </td>
            <td NOWRAP BGCOLOR="<% = MASTER_TABLE_FIELD %>" HEIGHT="12px">
                <% = Session("WK_ComName") %>
            </td>
            <td NOWRAP BGCOLOR="<% = MASTER_TABLE_TITLE %>" WIDTH="45px" HEIGHT="12px">
                <font color="white">店舗名</font>
            </td>
            <td NOWRAP BGCOLOR="<% = MASTER_TABLE_FIELD %>" HEIGHT="12px">
                <% = Session("WK_BrcName") %>
            </td>
        </tr>
        </table>
    </div>
</body>
</html>

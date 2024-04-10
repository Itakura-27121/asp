<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 業者食材単価マスタのタイトル画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/26 Ver 001 版数を001とする  by 白石
'*                : Rev 24.4.5 V2A9-1037 Fullstar 、チャットBOT埋め込み対応の件(help-11339) by 阿部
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
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
<tr>
	<td NOWRAP width="175px" valign="top">
	<!--タイトル画像-->
	<img SRC="images/gyosyasyokuzaitankam_title.gif"  HEIGHT="40">
	</td>
</tr>
</table>
<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">USER</font>	</td>
	<td colspan="3" NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px">
		<% = Session("LogonID") %>	</td>
</tr>
<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width=60px height=12px nowrap>
		<font color="white">企業名</font></td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" height=12px nowrap>
		<% = Session("wk_ComName") %></td>
</tr>

</table>

</body>
</html>
<script Language="JavaScript">
    //チャットBOT
    (function (c, n, s) {
        if (c[n] === void 0) {c['ULObject'] = n;
            c[n] = c[n] || function () {(c[n].q = c[n].q || []).push(arguments)};
            c[n].l = 1 * new Date();var e = document.createElement('script');
            e.async = 1;e.src = s + "/chatbot.js";
            var t = document.getElementsByTagName('script')[0];t.parentNode.insertBefore(e, t);}
    })(window, 'ul_widget', 'https://support-widget.userlocal.jp');
    ul_widget('init', { 'id': '8b8f9609164a451eb206', 'lg_id': '' });
<!--
	history.forward();		//ブラウザの戻るボタンを無効化
-->
</script>

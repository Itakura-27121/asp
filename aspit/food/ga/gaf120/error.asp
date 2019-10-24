<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  版数　　　　　: 002
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　　	 : 2001/08/09 Ver 001 版数を001とする  by 林田
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
	Dim xstrMsg
	
	Select Case Request("errorCd")
		Case 1
			xstrMsg = "企業マスタより決算月・決算日を取得できませんでした"
		Case 2
			xstrMsg = "店舗マスタに必要なデータが存在しませんでした"
		Case SQL_DATA_NONE
			xstrMsg = "検索データがありませんでした"
		Case SQL_NG
			xstrMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select

	'HTML文作成
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<SCRIPT Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</SCRIPT>
</HEAD>
<BODY>
<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<TR align="center">
	<TD NOWRAP align="center">
		<CENTER>
			<FONT color="red"><STRONG><%= xstrMsg%><BR></STRONG></FONT>
			<P>
			<!--ﾒﾆｭｰ画面に戻る-->
			<FORM action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
				<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1>
			</FORM>
		</CENTER>
	</TD>
</TR>
</TABLE>
</BODY>
</HTML>
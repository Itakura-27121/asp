<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  版数　　　　　: 1.0.0
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
''*  更新履歴　   : 2009/06/12 Rev 9.6.12 版数を001とする by 北原
'************************************************************************
	Dim xMsg
	Select Case Request("errorCd")
		Case "1"
			xMsg="企業マスタが登録されていません<br>企業様にお問い合わせください"
		Case "99"
			xMsg="処理がタイムアウトになりました</br>時間をおいて再度実行してください"
	End Select
%>

<HTML>
<HEAD>
<META http-equiv="Content-Type" content="text/html; charset=x-sjis">
<META name="GENERATOR" content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<TITLE>受注予定照会エラー</TITLE>

<SCRIPT Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

//-->
</SCRIPT>
</HEAD>

<BODY>
	<TABLE border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<TR align="center">
		<TD nowrap align="center">
			<CENTER>
			<FONT color="red"><STRONG><%=xMsg%><BR></STRONG></FONT>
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

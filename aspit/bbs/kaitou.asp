<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="vbscript.asp"-->
<%
'************************************************************************
'*  ﾌｧｲﾙ名　　　: kaitou.asp
'*  版数　　　　: 001
'*  機能概要　　: 回答入力画面を表示する [メンテナンス中メッセージ]
'*  備考　　　　:
'*  更新履歴    : Rev 18.10.1 更新処理無効・メンテナンス中メッセージ表示
'*              :              (PGはコメント化せず、全置換)  by ISP河野
'************************************************************************
%>
<%
	'■ 変数宣言
	Dim apstrMsg
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
</HEAD>
<TITLE>回答入力画面</TITLE>
<%
	'メイン処理
	Call asMain()
%>
<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 18.10.1 更新処理無効・メンテナンス中メッセージ表示
'*            :              (PGはコメント化せず、全置換)  by ISP河野
'************************************************************************
	'セッションチェック
	If Not cfPortalSessionChk Then Exit Sub
	
	'メンテナンス中メッセージ
	apstrMsg = "現在メンテナンス中のため、更新処理できません。<BR>時間を置いてから再度お試しください。"

	'HTML作成
	Call asMakeHTML
End Sub
%>
<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 18.10.1 更新処理無効・メンテナンス中メッセージ表示
'*            :              (PGはコメント化せず、全置換)  by ISP河野
'************************************************************************
%>
<BODY>
<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<%'******** 表示メッセージ ********%>
<TR align="center" valign="bottom">
	<TD nowrap align="center">
		<FONT color="red"><STRONG><%=apstrMsg%></STRONG></FONT>
	</TD>
</TR>
<TR>
	<TD style="height:20px;"></TD>
</TR>
<%'******** 閉じるボタン ********%>
<TR align="center" valign="top">
	<TD nowrap align="center">
		<INPUT type="image" width="85" height="27" name="btnClose" src="../Image/button/close.gif" value="閉じる" onclick="window.close();">
	</TD>
</TR>
</TABLE>
</BODY>
</HTML>
<%
End Sub
%>
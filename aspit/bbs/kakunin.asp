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
'*  ﾌｧｲﾙ名　　　: kakunin.asp
'*  版数　　　　: 001
'*  機能概要　　: 内容確認画面を表示する
'*  備考　　　　: 
'*  更新履歴    : Rev 18.10.1 更新処理無効・メンテナンス中メッセージ表示
'*              :              (PGはコメント化せず、全置換)  by ISP河野
'************************************************************************
%>
<%
	'■ 変数宣言
	Dim apstrMsg
	Dim apstrtProcid
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">

<SCRIPT Language="JavaScript">
<!--
// ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
history.forward();

// 『戻る』ボタン押下処理
function afOnClickReturn()
{
	document.frmSubmit.submit()
}
-->
</SCRIPT>
<%
	'PGIDを取得
	apstrtProcid	 = Request("hidProcid")
%>
<%If (apstrtProcid = "bbs") Then%>
<TITLE>掲示板</TITLE>
<%Else%>
<TITLE>社内情報交換</TITLE>
<%End If%>
</HEAD>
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
<BODY style="margin:0px;">
<TABLE cellspacing="0" cellpadding="0" border="0">
<%'******** ヘッダ画像 ********%>
<TR>
	<%If (apstrtProcid = "bbs") Then%>
	<TD><IMG src="../Image/header/bbs_toukou.gif" width="776" height="55"></TD>
	<%Else%>
	<TD><IMG src="../Image/header/intra_toukou.gif" width="776" height="55"></TD>
	<%End If%>
</TR>
<TR>
	<TD style="height:10px;"></TD>
</TR>
<%'******** Topボタン ********%>
<TR>
	<TD align="left">
		<TABLE width="750" border="0" cellspacing="0" cellpadding="0"> 
		<TR>
			<TD width="15%" align="center"> 
				<FORM action="../portal/default.asp" method="post">
					<INPUT type="image" src="../Image/button/top-go.gif" WIDTH="85" HEIGHT="27">
				</FORM>
			</TD>
			<TD width="85%">
			</TD>
		</TR>
		</TABLE>
	</TD>
</TR>
<%'******** 表示メッセージ ********%>
<TR>
	<TD align="center">
		<FONT color="red"><STRONG>
			<%= apstrMsg%>
		</STRONG></FONT>
	</TD>
</TR>
<TR>
	<TD style="height:10px;"></TD>
</TR>
<%'******** 一覧へボタン ********%>
<TR>
	<TD align="center">
		<%If (apstrtProcid = "bbs") Then%>
		<FORM action="default.asp" method="post">
		<%Else%>
		<FORM action="default_intra.asp" method="post">
		<%End If%>
			<INPUT type="image" src="../Image/button/back.gif" name="OK" border="0" WIDTH="85" HEIGHT="27">
			<%'======== 隠し項目(前画面の検索条件) ========%>
			<INPUT type="hidden" name="hidDispMode" value="2">
			<INPUT type="hidden" name="hidProcid" value="<%= apstrtProcid%>">
			<%Call asAddHiddenSearchItem()%>
		</FORM>
	</TD>
</TR>
</TABLE>
</BODY>
</HTML>
<%
End Sub
%>

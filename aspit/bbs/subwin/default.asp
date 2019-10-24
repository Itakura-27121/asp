<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴	  : 2009/08/31 Rev 9.8.31 新規作成 by 鈴木
'*  更新履歴　　　: Rev 13.2.22 PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../portal/common/include.asp"-->
<!--#INCLUDE FILE="../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../vbscript.asp"-->
<%
	'■ 変数宣言
%>
<HTML>
<!--Revision 13.2.22 -->
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</SCRIPT>
<TITLE>
<%
Select Case CInt(Request("hidSrcKbn"))
	Case 2
		Response.Write("仕入先検索")
	Case 3
		Response.Write("企業検索")
	Case 6
		Response.Write("メーカー検索")
End Select
%>
</TITLE>
</HEAD>

<%	
	'メイン処理実行
	Call asMain
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする by 鈴木
'*  更新履歴　: Rev 13.2.22 PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'************************************************************************
	
	'セッションチェック
	If Not cfPortalSessionChk Then Exit Sub
	
	'HTML文作成
%>
<FRAMESET frameborder="YES" border="0" rows="210,*,80">
	<FRAME name="fraHed"    scrolling="auto" src="head.asp?hidSrcKbn=<%= Request("hidSrcKbn")%>&hidIntraFlg=<%= Request("hidIntraFlg")%>&hidSelId=<%= Request("hidSelId")%>&hidProcid=<%= Request("hidProcid")%>">
	<FRAME name="fraBody"   scrolling="auto" src="../null.asp">
	<FRAME name="fraBottom" scrolling="auto" src="bottom.asp">
</FRAMESET>
</HTML>
<%
End Sub
%>


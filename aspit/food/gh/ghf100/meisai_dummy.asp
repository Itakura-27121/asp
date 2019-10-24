<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*	ファイル名	: meisai_dummy.asp
'*	機能概要	: 明細フレームの初期処理順序制御用asp
'*	備考		: 初期表示時にkensaku.aspから呼び出され、command.aspを呼ぶ
'*	更新履歴	: Rev 13.3.1   初期表示時のJavaScriptエラー対応 by 吉村
'************************************************************************
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="../../common/ss_gh.css">
<SCRIPT Language="JavaScript">
<!--
history.forward();
-->
</SCRIPT>
</HEAD>
<body onload="parent.fraCommand.location.href='command.asp';">

</body>
</HTML>

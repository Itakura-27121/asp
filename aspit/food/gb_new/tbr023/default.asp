<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : default.asp
'*  版数            : 001
'*  機能概要        : 初期画面を表示
'*  備考            : SVR版
'*  更新履歴        : 2010/03/01 Rev 10.3.1 帳票SVF化、SVR対応 by大庭
'*                  : 2010/11/24 Rev 10.11.24 修正データ表示対応、勤務区分追加対応
'*                  :                         FCジー・ザー・SVR従業員ポップアップ対応 by M.Iiduka
'*    　 　　　	    : Rev 12.3.19 新勤怠管理対応  by 土井
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common_t/include_ForOld.asp"-->
<%	'新系互換のための共通JavaScript読み込み
	Call csIncludeCommonJavascriptHtmlHeader_ForOld()
%>

	<html>
	<!-- Revision 12.3.19 -->
	<head>
	<meta HTTP-EQUIV="Content-Type" content="text/html; charset=x-sjis">
	<meta name="GENERATOR" content="Microsoft Visual Studio 6.0">
	<title>勤怠一覧表</title>
	<script Language="JavaScript">
	<!--
		//ブラウザの戻るボタンを無効化
		history.forward();
	-->
	</script>
	</head>
<%
	SESSION("PROCID") = "TBR023"
	'セッションの値設定
	call cfSessionSet
	'メイン
	call asMain
	
Sub asMain()		
	'セッションチェック
	if not cfSessionChk then exit sub
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	%>	
	<frameset rows="224px,*" cols="*">
	<frameset cols="*,540px,118px" cols="*">
		<frame name="title" src="../tbr020/title.asp" target="main" scrolling="no" marginheight="10px" marginwidth="2px">
		<frame name="list" src="list.asp" target="main" scrolling="no" marginheight="5px" marginwidth="5px">
		<frame name="fraCommand" src="../gbr020/command.asp" target="main" scrolling="auto" marginheight="5px" marginwidth="10px">
	</frameset>
		<frame name="main" src="../null.asp" scrolling="no">
	</frameset>
	
	<noframes>
	<body>
	<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</p>
	</body>
	</noframes>
	
	</html>
<%end sub%>

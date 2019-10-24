<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考	  	  : SVR機能
'*  更新履歴　　　: 2010/03/22 Rev10.3.22 新規作成 by 宮本
'************************************************************************
%>

<html>
<!-- Revision 10.3.22 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>

<title>オーダブック印刷</title>
</head>

<%
Dim xRow

	if cstr(Session("Wk_ComType")) = cstr(CON_SIIRE) then '【仕入先】
		xRow="230px"
	else
		xRow="205px"
	end if
	
	SESSION("PROCID") = "GMR273"
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	' ユーザ使用制限チェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	%>
	<frameset rows="<%=xRow%>,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,480px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="../gmr270/title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp?hidPhase=<%=Request("hidPhase")%>" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="../gmr270/command.asp?hidPhase=<%=Request("hidPhase")%>" marginheight="15px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(下)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
	</frameset>

	<!--フレームが使用できないブラウザでの処理-->
	<noframes>
	<body>
	<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
	</body>
	</noframes>
	</html>
	<%
end sub
%>

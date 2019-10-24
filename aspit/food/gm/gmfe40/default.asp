<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : default.asp
'*  版数            : 001
'*  機能概要        : 初期画面を表示
'*  備考            :
'*  更新履歴        : 2007/05/23 Ver 7.5.23 新規作成  by Iiduka
'*                  : 2007/11/13 Ver 7.11.13 備考表示制御機能追加対応  by Iiduka
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="./apcommon.asp"-->
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<!-- Revision 7.11.13 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>摘要管理マスタ</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<%
	SESSION("PROCID") = "GMFE40"
	'メイン
	Call asMain
	
Sub asMain()
	
	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	'使用可能ユーザであるかどうかチェック
	If afNotDebug() Then
		Call csCheckUseFunction(SESSION("PROCID"))
	End If
	%>
<frameset cols="307px,*" frameborder="YES" border="1" FRAMESPACING="1" rows="*"> 
	<frameset rows="*,70px" frameborder="YES" border="1" FRAMESPACING="1" cols="*">
		<!--リスト部分のファイル指定(左上)-->
		<frame name="fraList" scrolling="auto" src="../null.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
		<!--コマンドボタン部分のファイル指定(左下)-->
		<frame name="fraCommand" scrolling="no" src="command.asp?hidComType=<%=Request("hidComType")%>"  marginheight="5px" MARGINWIDTH="5px">
	</frameset>
	<frameset rows="130px,*" frameborder="YES" border="1" FRAMESPACING="1" cols="*">
		<!--タイトル部分のファイル指定(上中)-->
		<frame name="fraTitle" scrolling="no" src="title.asp?hidComType=<%=Request("hidComType")%>" MARGINHEIGHT="5px" MARGINWIDTH="5px">
		<!--明細部分のファイル指定(右下)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
	</frameset>
</frameset>

<!--フレームが使用できないブラウザでの処理-->
<noframes>
	<body>
		<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</p>
	</body>
</noframes>
</html>
	<%
end sub
%>


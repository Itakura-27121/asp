<%@ Language=VBScript %>
<% Option Explicit %>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!-- Revision : 1.1.0 2002/04/25 -->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/01/07 Ver 001 版数を001とする  by 宮城
'*  更新履歴　　　: 2002/04/25 Ver 002 店舗CD追加  by 宮城
'*  更新履歴　　　: 2007/11/05 Rev 7.11.05 [M_店舗住所]レイアウト変更に伴う修正  by Iiduka
'*          　　　:                        (ポケットフーズ対応)
'************************************************************************
%>
<!--Revision 7.11.05 -->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>顧客登録</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

<%
	SESSION("PROCID") = "GIF190"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	'セッションチェック
	if not cfSessionChk then exit sub

	%>
	<frameset rows="80px,*" frameborder="YES" border="1" framespacing="1" cols="*"> 
		<frameset cols="*,153px" frameborder="YES" border="1" framespacing="1" rows="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp?hidPhaseIchiran=<%=request("hidPhaseIchiran")%>" marginheight="25px" marginwidth="5px">
		</frameset>
		<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="*">
			<!--明細部分のファイル指定(下左)-->
			<frame name="fraMeisai" noresize scrolling="auto" src="meisai.asp?hidCD=<%=request("hidCD")%>&hidPhase=0&hidPhaseIchiran=<%=request("hidPhaseIchiran")%>" marginheight="0px" marginwidth="0px">
		</frameset>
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

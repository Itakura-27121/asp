<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/11/27 Ver 001 版数を001とする  by 山村
'*				 : 2003/03/25 Rev 1.1.0 買掛月度での照合対応　by toho大森
'*				 : 2003/04/02 Rev 1.1.1 ソート順不具合修正　by toho大森
'*				 : 2003/04/07 Rev 1.1.2 ソート日取得不具合修正　by toho大森
'*				 : 2004/01/08 Rev 4.1.8 初期表示日付のバグ修正　by 山村
'*				 : 2004/01/28 Rev 4.1.28 新規伝票検索機能追加　by 山村
'*               : 2005/11/10 Rev 5.11.11 検索条件に店舗選択を追加 by 安倍
'*               : 2019/05/21 Rev 19.05.21 No.18_015 軽減税率対応(s-57) by 石川
'************************************************************************
%>
<html>
<!-- Revision 19.05.21 -->
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<title>買掛照合</title>
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</SCRIPT>


<%
	SESSION("PROCID") = "GKF140"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
%>
	<frameset rows="210px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	
		<frameset cols="*,380px,103px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="15px" marginwidth="5px">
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

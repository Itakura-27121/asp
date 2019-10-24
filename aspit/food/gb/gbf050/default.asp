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
'*	ファイル名	: default.asp
'*  版数			: 001
'*  機能概要		: 初期画面表示
'*  備考			:
'*  更新履歴		: 2001/08/06 Ver 001 版数を001とする  by 山村
'*  　　　　		: 2002/04/26 Rev 1.4.2 年月の初期表示変更  by 中本
'*  　　　　		: 2002/09/19 Rev 1.5.2 日付の跨ぎチェック・検索 by 宮城
'*  　　　　		: 2002/10/09 Rev 1.6.2 店舗起動時・勤怠修正区分＝１の場合は社員非表示 by 宮城
'************************************************************************
%>
<html>

<head>
<!-- Revision 1.6.2 2002/10/09 -->
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>勤怠入力</title>
</head>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>

<%
	SESSION("PROCID") = "GBF050"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	%>
	<frameset rows="145px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,485px,105px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--ﾍｯﾀﾞｰ部指定(中)-->
			<frame name="fraSearch" scrolling="no" src="search.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--明細部指定(下)-->
		<frame name="fraList" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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

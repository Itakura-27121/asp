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
'*  ファイル名   : default.asp
'*  版数         : 002
'*  備考         : ???u?a?E?d?\?|
'*  機能概要     :
'*  更新履歴     : 2001/03/02 Ver 001 ?A???d001?A?・?e  by ?c??
'*				 : 2001/04/17 Ver 002 METAA，T?I?E?u?I?X?@by ?N?c
'*  　　　　	 : 2002/04/24 Rev 1.1.1 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*				 : 2006/06/29 rev 6.6.29 自社仕入先CD出力対応　by 山村
'*				 : 2010/05/06 rev 10.5.7 SVF帳票化対応　by 樋野
'*				 : 2010/05/06 rev 10.5.7 SVF帳票化対応　by 樋野
'*               : Rev 19.6.28 No.18_015 軽減税率対応(s-57) by 白水
'************************************************************************
%>
<html>
<!-- Revision 19.6.28 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--

	//ブラウザの戻るボタンを無効化
	history.forward();
	
-->
</script>
<title>買掛金残高一覧</title>
</head>

<%
	SESSION("PROCID") = "GKR030"	'Insert 2001/03/16(Fri) By Yamaguchi.
	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	%>
	<frameset rows="110px,*" frameborder="yes" border="1" framespacing="1" cols="*"> 
		<frameset cols="*,420px,100px" frameborder="yes" border="1" framespacing="1" rows="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
			<!--明細部分のファイル指定(下)-->
			<frame name="fraMeisai" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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

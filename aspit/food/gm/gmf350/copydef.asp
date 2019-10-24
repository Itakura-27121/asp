<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : copydef.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 店舗仕入先検索の複写登録画面のﾌﾚｰﾑ
'*  備考　　　　　:
'*  更新履歴　　　: 2007/03/13 Ver 001 版数を001とする  by 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>

<title>店舗仕入先選択(複写登録)</title>
</head>

<%
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset rows="110px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--検索部分のファイル指定(上)-->
		<frame name="fraCopyKensaku" scrolling="no" src="copysearch.asp" marginheight="5px" marginwidth="5px">
		<!--明細部分のファイル指定(下)-->
		<frame name="fraCopyMeisai" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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

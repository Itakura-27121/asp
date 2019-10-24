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
'*  ファイル名      : default.asp
'*  版数            : 001
'*  機能概要        : フレーム分割
'*  備考            :
'*  更新履歴        : 2010/03/03 Ver 10.3.3 FCｼﾞｰ機能対応(gar490より移行)  by 後藤
'************************************************************************
%>

<html>
<!-- Revision 10.3.3 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>ABC分析(F)</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>

<%
	SESSION("PROCID") = "GAR161"
'2006/05/25 Ver 6.5.26 by T.Yoshimura----BEGIN
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
'2006/05/25 Ver 6.5.26 by T.Yoshimura----END
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----BEGIN %>
<!--	<frameset rows="165px,*" frameborder="YES" border="1" framespacing="1" cols="*">-->
<!--		<frameset cols="*,640px,110px" frameborder="YES" border="1" framespacing="1" cols="*">-->
	<frameset rows="200px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,710px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----END %>
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="../gar160/title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(上中)-->
		<frame name="fraPreview" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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

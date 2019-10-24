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
'*  機能概要        : フレームを表示
'*  備考            :
'*  更新履歴        : 2006/09/27 Ver 6.9.27 FC対応でgsr090よりコピーし新規作成  by T.Yoshimura
'*                  : 2009/03/04 Ver 9.3.4  イートアンド対応 by 北原
'*　　　　　　　　　: 2010/12/21 Rev 10.12.21 仕入先別、店舗/仕入先別出力を追加　by 神田
'*					: 2012/12/25 Rev 12.12.25 帳票のポップアップ機能追加　by 渡邉
'************************************************************************
%>

<html>
<!-- Revision 12.12.25 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>食材別仕入表(店舗単位)</title>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
</head>

<%

	SESSION("PROCID") = "GSR092"
	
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
<frameset rows="348px,*" frameborder="yes" border="1" framespacing="0" cols="*">
	<frameset cols="*,725px,100px" frameborder="yes" border="1" framespacing="1" rows="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="../gsr090/title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraList" scrolling="no" src="../gsr090/list.asp" marginheight="5px" marginwidth="0px">
		<!--コマンドボタン部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="../gsr090/command.asp" marginheight="5px" marginwidth="5px">
	</frameset>
	<!--明細部分のファイル指定(下)-->
	<frame name="fraMeisai" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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

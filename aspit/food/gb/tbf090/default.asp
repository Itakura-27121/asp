<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common_t/include_ForOld.asp"-->
<%	'新系互換のための共通JavaScript読み込み
	Call csIncludeCommonJavascriptHtmlHeader_ForOld()
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/10/19 Ver 001 版数を001とする  by 山村
'*    　 　　　	  : Rev 12.3.19 新勤怠管理対応  by 土井
'*                : Rev 16.4.5  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 佐藤
'************************************************************************
%>
<html>
<!-- Rev 16.4.5 -->

<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>給与ダウンロード</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
<%
	SESSION("PROCID") = "TBF090"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub

	%>
	<frameset rows="60px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
		<frameset cols="*,130px" frameborder="YES" border="1" framespacing="1" rows="*">
			<!--タイトル部分のファイル指定(右上)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(左下)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<frameset cols="*,300px" frameborder="YES" border="1" framespacing="1" rows="*">
			<!--タイトル部分のファイル指定(右上)-->
			<frame name="fraDownSyain" scrolling="auto" src="download1.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(左下)-->
			<frame name="fraDownKintai" scrolling="no" src="download2.asp" marginheight="5px" marginwidth="5px">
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

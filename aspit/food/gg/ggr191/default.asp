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
'*  ファイル名　　: default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/10/14 Ver 001 版数を001とする  by toho大森
'*          　　　: 2008/07/30 Rev 8.7.23 棚卸単位機能対応/FCジー版(ggr290⇒ggr191)/閉店店舗対応 by M.Iiduka
'*  　　　　	  : 2009/03/16 Rev 9.3.16 棚卸複数単位対応 by 鈴木
'*  　　　　	  : 2010/02/04 Rev 10.2.4 ラベル発行機能追加 by M.Iiduka
'*  　　　　	  : 2010/03/11 Rev 10.3.11 SVF化 by M.Iiduka
'*  　　　　	  : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>

<html>
<!-- Revision 10.3.11 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>棚卸記入表(F)</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
	SESSION("PROCID") = "GGR191"
		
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
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="180px,*">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,680px,100px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="../ggr190/title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(上左)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--プレビュー部分のファイル指定(中)-->
		<frame name="fraPreview" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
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

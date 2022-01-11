<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.1.4 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2004/04/06 Ver 001 版数を001とする  by toho大森
'*              : 2006/07/25 Ver 002 金額が本部売価になっているバグ修正  by 山村
'*              : 2007/01/12 Ver 003 調整伝票が加味されていないバグ修正  by 山村
'*              : 2010/05/28 Ver 004 SVF化 by 鈴木
'*              : 2010/08/24 Rev 10.8.24 買掛締なしかつ前回の締情報が存在しない場合のバグ修正 by M.Iiduka
'*              : Rev 21.12.20 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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
<title>買掛金残高一覧</title>
</head>

<%
	SESSION("PROCID") = "GKR200"
	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	%>
	<frameset rows="150px,*" frameborder="yes" border="1" framespacing="1" cols="*"> 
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

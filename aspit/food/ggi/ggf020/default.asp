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
'*  ファイル名    : default.asp
'*  機能概要      : 初期画面を表示
'*  備考          :
'*  更新履歴      : 2002/02/28 Ver 001 版数を001とする  by 田代
'*                : 2003/12/02 Rev 3.12.2 未来日付の許可  by 山村
'*                : 2005/04/17 Rev 5.4.17 科目対応  by toho大森
'*                : 2005/10/11 Rev 5.10.14 客注対応 by 安倍
'*                : 2006/08/28 Rev 6.8.28 店舗内の別部門への振替が出来ない不具合に対応 by 山村
'*                : Rev 13.8.20 振替元と先を同一店舗・別部門で検索すると入力チェックエラーとなるバグ修正 by 鈴木
'************************************************************************
%>

<html>
<!-- Revision 13.8.20 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>食材振替一覧</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
	SESSION("PROCID") = "GGF020"
		
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="230px,*">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,580px,100px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(上左)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--プレビュー部分のファイル指定(中)-->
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

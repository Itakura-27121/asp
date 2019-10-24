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
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2002/07/19 Ver 001 版数を001とする  by 中本
'*              : 2011/04/05 rev 11.4.5 新業者食材名称が表示されていないバグ修正  by 土井
'*              : Rev12.9.10 店舗単価適用区分の取得方法が誤っているバグ修正 by 鈴木
'************************************************************************
%>
<%
	SESSION("PROCID") = "GMF910"	
	'メイン
	call Main
	
Sub Main()
dim apstrKigyoCd
dim apstrSyokuzaiCd
dim apstrSyokuzaiID

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'引継ぎデータ
	apstrSyokuzaiCd = Request("hidSyokuzaiCd")
	apstrSyokuzaiID = Request("hidSyokuzaiID")

	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<!-- Revision 11.4.5 -->

	<script Language="JavaScript">
	<!--
		//ブラウザの戻るボタンを無効化
		history.forward();
	-->
	</script>

	<title>食材仕入先設定マスタ</title>
	</head>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="80px,70px,*,110px">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,290px,100px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="auto" src="list.asp?hidSyokuzaiCd=<%=apstrSyokuzaiCd%>&hidSyokuzaiID=<%=apstrSyokuzaiID%>" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(上左)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(上)-->
		<frame name="fraMeisai" scrolling="auto" src="meisai.asp?hidSyokuzaiCd=<%=apstrSyokuzaiCd%>" marginheight="5px" marginwidth="5px">
		<!--明細部分のファイル指定(中)-->
		<frame name="fraTable" scrolling="auto" src="table.asp?hidSyokuzaiCd=<%=apstrSyokuzaiCd%>&hidSyokuzaiID=<%=apstrSyokuzaiID%>" marginheight="5px" marginwidth="5px">
		<!--入力部分のファイル指定(下)-->
		<frame name="fraUpdate" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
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
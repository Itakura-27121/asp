<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 21.10.29-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/08 Ver 001 版数を001とする  by 志藤
'*				 : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*				 : 2001/12/13 Ver 003 サブウインドウのリンク変更　by 宮城
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4のみ by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
	SESSION("PROCID") = "GMF230"	'Insert 2001/03/16(Fri) By Yamaguchi.
	'メイン
	call Main
	
Sub Main()
dim apstrKigyoCd
dim apstrSyokuzaiCd

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'引継ぎデータ
	apstrKigyoCd = Request("hidKigyoCd")
	apstrSyokuzaiCd = Request("hidSyokuzaiCd")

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

	<title>食材地区単価マスタ</title>
	</head>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="65px,125px,*,115px">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,85px,100px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="auto" src="list.asp?hidKigyoCd=<%=apstrKigyoCd%>&amp;hidSyokuzaiCd=<%=apstrSyokuzaiCd%>" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(上左)-->
			<frame name="fraCommand" scrolling="no" src marginheight="5px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(上)-->
		<frame name="fraMeisai" scrolling="auto" src="meisai.asp?hidKigyoCd=<%=apstrKigyoCd%>&amp;hidSyokuzaiCd=<%=apstrSyokuzaiCd%>" marginheight="5px" marginwidth="5px">
		<!--明細部分のファイル指定(中)-->
		<frame name="fraTable" scrolling="auto" src="table.asp?hidKigyoCd=<%=apstrKigyoCd%>&amp;hidSyokuzaiCd=<%=apstrSyokuzaiCd%>&amp;hidHyojiKensu=10" marginheight="5px" marginwidth="5px">
		<!--入力部分のファイル指定(下)-->
		<frame name="fraUpdate" scrolling="auto" src marginheight="5px" marginwidth="5px">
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
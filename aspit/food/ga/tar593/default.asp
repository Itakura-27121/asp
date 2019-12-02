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
'*  ファイル名	: default.asp
'*  版数		: 001
'*  機能概要	: フレーム分割
'*  備考		: SVR機能
'*  更新履歴	: 2010/02/15 Rev 10.2.15 新規作成  by 弓山
'*  　　　　　　: 2011/08/19 Rev 11.8.19 新売上管理対応  by 橋本
'*  　　　　　　: Rev 12.5.14 M_売上業態基本を見るように修正 by 神田
'*				: Rev 14.12.24 売上金額、税区分を追加 by 内田
'*              : Rev 19.10.7 No.19_025 業績報告書の値が桁数オーバーした際に＊になる件の改修(s-920)  by 川浪
'************************************************************************
%>
<html>
<!-- Revision 14.12.24 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<title>業績報告書</title>
</head>
<%
	SESSION("PROCID") = "TAR593"

	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset rows="220px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,450px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="../tar590/title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(上中)-->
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

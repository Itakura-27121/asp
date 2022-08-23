<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.8.23 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  機能概要	: フレーム分割
'*  備考		:
'*  更新履歴	: 2002/01/10 Ver 001 版数を001とする  by 高松
'*				: 2002/04/24 Rev 1.1.0 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*				: 2002/07/02 Rev 1.1.1 在庫締年月''を考慮  by 中本
'*				: 2008/09/02 Rev 8.9.2 標準原価、標準売価取得部修正  by 山村
'*				: 2010/04/26 Rev 10.4.26 ｼﾞｰ、ｻﾞｰ、SVR対応、SVF化対応 by 宮本
'*				: 2011/05/27 Rev 11.5.27 同一ﾒﾆｭｰCDでﾒﾆｭｰ名称が異なる場合に対応 by 鈴木
'*				: 2011/11/02 Rev 11.11.2 不要処理(単価更新)のコメント化　by 土井
'*              : Rev 12.5.23  ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*              : Rev 15.12.17 プレビュー時タイムアウト対応 by tamura
'*              : Rev 16.2.18  プレビュー時タイムアウト対応(A_日別ﾒﾆｭｰF、G_出庫F temp対応) by tamura
'*              : Rev 16.5.31  [No.16_011] 検索条件制御(売上一部機能) by 江崎
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'*              : Rev 22.8.23 V2A9-421 【保守対応】売上出庫一覧で食材の表記が2行になる（help-8028） by 鈴木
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
<title>売上出庫一覧</title>
</head>

<%
	SESSION("PROCID") = "GGR120"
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
	<frameset rows="230px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,460px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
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

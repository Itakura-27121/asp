<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 22.1.4 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/09 Ver 001 版数を001とする  by 田中
'*  　　　　　　　: 2002/01/21 Ver 002 企業の"選択なし"を不可に  by 高松
'*  　　　　　	  : 2002/04/02 Ver 004 OBに残るデータも削除  by 宮城
'*  　　　　　	  : 2003/12/23 Ver 005 管理者以外にも削除機能を開放  by 山村
'*  　　　　　	  : 2009/07/17 Ver 005 仕入先ログイン時のバグ修正(comtype判断を型を揃えてチェック)  by 山村
'*  　　　　　    : 2010/06/17 Rev 10.6.17 複写登録押下時JavaScriptエラーになる不具合を修正 by 田坂
'*  　　　　　　　: Rev 11.7.20 Session("wk_ComType")型違いによるバグ修正 by 神田
'*  　　　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>発注分類マスタ</title>
</head>
<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

-->
</script>
<%
	SESSION("PROCID") = "GMF410"	'Insert 2001/03/16(Fri) By Yamaguchi.
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset cols="252px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
		<frameset rows="*,50px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--検索部分のファイル指定(左上)-->
			<frame name="fraList" scrolling="auto" src="" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(左下)-->
			<frame name="fraCommand" scrolling="no" src="" marginheight="5px" marginwidth="5px">
		</frameset>
		<frameset rows="85px,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(右上)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--明細部分のファイル指定(右)-->
			<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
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


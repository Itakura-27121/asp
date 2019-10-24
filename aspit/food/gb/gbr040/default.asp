<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/08/08 Ver 001 版数を001とする  by 大谷
'*  更新履歴　　　: 2001/11/08 Ver 002 締日PA対応		  by 宮城
'*  更新履歴　　　: 2001/12/25 Rev 1.2.2 バグ修正(デフォルト日付が正しく表示されない) by 山村
'*  更新履歴　　　: 2002/02/06 Rev 1.3.2 単価追加対応		  by 宮城
'*  更新履歴　　　: 2002/04/01 Rev 1.3.3 ソート順の修正	  by 山村
'*  更新履歴　　　: 2002/04/03 Rev 1.3.3 ソート順追加		  by 宮城
'*  　　　　		 : 2002/04/24 Rev 1.4.3 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*  　　　　		 : 2002/04/26 Rev 1.5.3 年月の初期表示変更  by 中本
'*  　　　　		 : 2003/04/17 Rev 1.5.4 勤怠実績をメインに表示する  by 山村
'*  　　　　		 : 2003/10/10 Rev 3.10.10 レスポンス改善  by 山村
'*  　　　　		 : 2004/01/13 Rev 4.1.13 1/1からの累計がない場合に表示されないバグ修正  by 山村
'*  　　　　	   　: 2010/2/24 Ver 10.2.24 帳票SVR化対応、閉店対応 by 大庭
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<!--Revision 10.2.24  -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>勤怠集計表</title>
</head>

<%
	SESSION("PROCID") = "GBR040"	'Insert 2001/03/16(Fri) By Yamaguchi.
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
	<frameset rows="150px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,500px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(下)-->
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

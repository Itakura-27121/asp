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
'*  ファイル名	: default.asp
'*  版数		: 013
'*  機能概要	: フレーム分割
'*  備考		:
'*  更新履歴	: 2001/08/09 Ver 001 版数を001とする  by 林田
'*				: 2002/01/07 Ver 002 にしむら グラフタイトル変更
'*				: 2002/04/24 Ver 003 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*				: 2002/05/01 Ver 004 年度の取得関数変更  by 宮城
'*				: 2002/05/08 Ver 005 レポートの設定後のバグ修正  by 山村
'*				: 2002/06/13 Ver 006 店舗開店日・閉店日追加対応  by 宮城
'*				: 2002/06/28 Ver 007 明細の総合計表示部分修正  by 宮城
'*				: 2003/04/09 Ver 008 グラフに検索条件を表示するように変更  by 山村
'*				: 2003/06/16 Ver 009 初期表示日付を変更  by 山村
'*				: 2003/06/19 Ver 010 1.4.4を有効に  by toho大森
'*				: 2004/07/01 Ver 011 gar470とcrw.aspを共有化  by 山村
'*				: 2006/07/06 Ver 012 レポート設定後にグラフ表示されるバグ修正 by yamamura
'*				: 2010/03/15 Ver 013 SVF化、閉店店舗対応、ｼﾞｰｻﾞｰSVR機能追加 by 鈴木
'*				: 2011/01/06 Rev 11.1.6 店舗選択なし時に企業合計ﾃﾞｰﾀ作成時のバグ修正 by 山村
'************************************************************************
%>

<html>
<!-- Revision 11.1.6 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>ﾒﾆｭｰ部門別売上</title>
</head>


<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
	SESSION("PROCID") = "GAR040"
	'メイン
	Call asMain
	
%>

<%
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))
	
%>
<frameset rows="225px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,430px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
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
End Sub
%>

<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名		: default.asp
'*  版数			: 001
'*  機能概要		: フレーム分割
'*  備考			:
'*  更新履歴　　	: 2001/10/11 Ver 001 版数を001とする  by 中本
'*					: 2002/01/07 Rev 1.2.0  にしむら グラフタイトル変更
'*					: 2002/04/24 Rev 1.3.0  ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*					: 2002/05/01 Rev 1.3.0  年度の取得関数変更  by 宮城
'*					: 2002/09/27 Rev 1.4.0  前年対象日付を同週同曜日から近似日付の同曜日に変更  by 宮城
'*					: 2003/06/16 Rev 3.6.16 初期表示日付を変更  by 山村
'*					: 2003/06/19 Rev 3.6.19 グラフへの検索条件表示  by toho大森
'*					: 2008/04/08 Rev 8.4.8  検索条件追加  by 姫原
'*					: 2008/12/09 Rev 8.12.9 日付が正しくフォーマットされていないバグ修正 by 山村
'*					: 2009/06/04 Rev 9.6.4  PF2次フェーズ by 田中
'*					: 2009/07/13 Rev 9.7.13 FCジー・ザー機能追加 by 鈴木
'*					: 2010/02/02 Rev 10.2.2 SVF化、SVR機能追加、グラフの１項表示日数設定機能追加 by 鈴木
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
<!-- Revision 10.2.2 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>予算実績表（日別）</title>
</head>

<%
	SESSION("PROCID") = "GAR180"
	'メイン
	Call asMain
	
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))

%>
<frameset rows="210px,*" frameborder="YES" border="1" framespacing="1" cols="*"> 
	<frameset cols="*,480px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px" >
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraKensaku" scrolling="no" src="kensaku.asp?hidPhase=0" marginheight="5px" marginwidth="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp?hidPhase=0" marginheight="5px" marginwidth="5px">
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
End Sub
%>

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
'*  ファイル名		: default.asp
'*  版数			: 001
'*  機能概要		: フレーム分割
'*  備考			:
'*  更新履歴　　	: 2005/04/15 Ver 001 版数を001とする by nishimura
'*                  : 2008/01/22 Rev 8.1.22 新環境バグ対応＊2005互換モードによるバグ修正
'*                  :                       エラー時のログ追加               by M.Iiduka
'*                  : 2008/12/05 Rev 8.12.5 初期表示日付による年月日の初期表示バグ修正
'*					: 2010/03/13 Rev 10.3.13 SVF化、閉店対応、SVR機能追加 by 弓山
'*					: 2011/05/09 Rev 11.5.9 出力時間区分違いのバグ修正 by 山村
'*  　　　　		: 2011/08/19 Rev 11.8.19 新売上管理対応  by 橋本
'*					: Rev 12.5.14 M_売上業態基本を見るように修正 by 神田
'*					: Rev 14.12.24 売上金額、税区分を追加 by 内田
'*                  : Rev 17.8.16 【保守対応】返品伝票をマイナスで計算するよう修正  by 西野
'*                　: Rev 19.10.7 No.19_025 業績報告書の値が桁数オーバーした際に＊になる件の改修(s-920)  by 川浪
'************************************************************************
%>
<html>
<!-- Revision 17.8.16 -->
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
	SESSION("PROCID") = "TAR590"

	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))
	
	%>
	<frameset rows="220px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,450px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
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

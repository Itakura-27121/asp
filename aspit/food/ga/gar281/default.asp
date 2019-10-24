<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  版数			: 001
'*  機能概要		: フレーム分割
'*  備考			:
'*  更新履歴　　	: 2004/07/08 Ver 001 版数を001とする  by toho大森
'*  更新履歴		: 2004/09/28 Rev 4.9.28 通常版とcrw.aspを共有,週計の表示方法変更,経費を仕入実績に加味しないように変更  by 山村
'*  更新履歴　　	: 2004/10/21 Ver 4.10.21 週計の考え方を月初、週初日の選択式に変更  by 山村
'*  更新履歴　　	: 2004/10/22 Ver 4.10.22 週計区分の初期表示をクッキーに保存するように変更  by 山村
'*  更新履歴　　	: 2008/04/02 var 8.4.2 ID変更(gar520→gar281) [同日]検索､[総売上]検索機能追加 by 大庭
'*  更新履歴　　　　: 2010/02/10 Rev 10.2.10 企業・店舗取得共通化(閉店店舗含む)・SVF対応 by tamura
'*  更新履歴　　　　: 2010/06/16 Rev 10.6.16 年間・月次予実表対応 by 樋野
'*  更新履歴　　　　: 2010/08/26 Rev 10.8.26 金額表示区分追加 by 樋野
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<!-- Revision 10.8.26 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>店舗別日次予実表(F)</title>
</head>

<%
	SESSION("PROCID") = "GAR281"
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
	<frameset rows="230px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,470px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="../gar280/title.asp" marginheight="5px" marginwidth="5px">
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

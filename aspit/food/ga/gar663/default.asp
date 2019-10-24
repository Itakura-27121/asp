<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　: SVR(スーパーバイザー)機能
'*  更新履歴　　　: 2007/12/13 Rev 7.12.13 新規作成  by 大庭
'*          　　　: 2009/06/05 Rev 9.6.5 店舗検索ポップアップを追加
'*          　　　:                      日別データ出力に対応 By 鈴木
'*          　　　: 2010/3/10 Rev 10.3.10 SVR化対応 by 大庭
'*				  : Rev 12.12.13 SVRﾛｸﾞｲﾝ時、店舗検索画面にて常に検索ﾃﾞｰﾀなしとなるﾊﾞｸﾞ修正
'*				  :				 ﾗｼﾞｵﾎﾞﾀﾝの選択をﾗﾍﾞﾙ押下でできるよう修正					by 高木
'************************************************************************
%>

<html>
<!--Revision 12.12.13 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>営業日報</title>
</head>

<%
	SESSION("PROCID") = "GAR663"
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	'画面の使用制限チェック
	call csCheckUseFunction(SESSION("PROCID"))
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset rows="205px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,550px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="../gar660/title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="../gar660/kensaku.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="../gar660/command.asp" marginheight="5px" marginwidth="5px">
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

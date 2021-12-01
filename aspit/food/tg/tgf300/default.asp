<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.11.29 -->

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : フレームを表示
'*  備考        :
'*  更新履歴    : 2005/10/24 Rev 5.10.27 by 安倍 新規作成
'*              : 2005/12/09 Rev 5.12.9 by 安倍 検索条件に「ﾋﾟｯｷﾝｸﾞ日」検索を追加
'*              :                               振替先/振替元企業が同一時のデータのマージ機能を追加
'*              : Rev 13.11.08 検索部に配送ﾊﾟﾀｰﾝ追加 by minenaga
'*              : Rev 14.02.21 新受発注移行判定追加 by Uchida
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No7 by 吉村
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
//-->
</script>
<title>振替実績ダウンロード</title>
</head>

<%
	SESSION("PROCID") = "TGF300"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset rows="75px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<frameset cols="700px,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="auto" src="kensaku.asp" marginheight="5px" marginwidth="5px">
			<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(下)-->
			<frame name="fraDL" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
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

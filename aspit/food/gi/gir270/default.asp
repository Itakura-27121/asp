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
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2007/10/10 Rev 7.10.10 新規作成  by 田村
'*              : 2008/05/22 Rev 8.5.22 顧客構成比,注文率,ﾘﾋﾟｰﾄ率のﾊﾞｸﾞ修正 by 大庭
'*              : 2008/06/10 Rev 8.6.10 離反・脱退数の取得方法を変更 by 安倍
'*              : 2009/05/02 Rev 9.5.2  前年件数比の丸め部修正 by 山村
'*              : 2009/06/08 Rev 9.6.8  PF2次フェーズ対応 by 北原
'*              : 2010/04/12 Rev 10.4.12  閉店店舗・SVF化対応 by 弓山
'*              : Rev 12.12.6 レイアウト改修（チラシ配布実績　追加） by 高木
'*              : Rev 13.2.18 顧客ﾃﾞｰﾀ無しでもﾁﾗｼ配布実績表示されるよう改修 by tamura
'*              : Rev 14.7.16 売上が＜＞０で顧客が０の場合に出力されないバグ修正 by 山村
'*              : Rev 16.11.9 No.16_067 当年実績が無い地域の前年実績も表示されるよう対応 by 森川
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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
<title>地域別売上</title>
</head>

<%
	SESSION("PROCID") = "GIR270"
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
	<frameset rows="150px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,490px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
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

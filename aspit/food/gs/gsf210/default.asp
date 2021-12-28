<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.12.28 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="./apcommon.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2010/06/11 Rev 10.6.11 新規登録 by oisi
'*              : 2011/01/12 Ver 11.1.12 年始に仕入日に本日年が指定できないバグ修正 by M.Iiduka
'*              : Rev 12.2.1 出荷確定ﾌﾗｸﾞを追加 by 神田
'*              : Rev 13.1.29 納品先追加対応(広島駅弁当) by 福岡
'*              : Rev 13.9.17 食材特殊フォーマット使用フラグが"2"の場合のバグ対応 by 鈴木
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No7 by 吉村
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>未検品伝票ダウンロード</title>
</head>

<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

<%
	SESSION("PROCID") = "GSF210"
	'メイン
	Call asMain
	
Sub asMain()
	
	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	'使用可能ユーザであるかどうかチェック
	If afNotDebug() Then
		Call csCheckUseFunction(SESSION("PROCID"))
	End If
	%>
<frameset rows="53px,*" frameborder="YES" border="1" FRAMESPACING="1" rows="*"> 
	<frameset cols="*,110px" frameborder="YES" border="1" FRAMESPACING="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp"  marginheight="5px" marginwidth="5px">
	</frameset>
	<frameset cols="600px,*" frameborder="YES" border="1" FRAMESPACING="1" cols="*">
		<!--検索部分のファイル指定(下左)-->
		<frame name="fraKensaku" scrolling="auto" src="kensaku.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
		<!--項目選択部分のファイル指定(下右)-->
		<frame name="fraDL" scrolling="auto" src="../null.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
	</frameset>
</frameset>

<!--フレームが使用できないブラウザでの処理-->
<noframes>
	<body>
		<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</p>
	</body>
</noframes>
</html>
<%
End Sub
%>

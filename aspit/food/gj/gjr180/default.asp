<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.1.5 -->
<%
'********************************************************
' INCLUDE
'********************************************************
%>
<!--#include file="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2009/02/18 Ver 001 版数を001とする  by 鈴木
'*              : 2010/03/15 Ver 002 SVF化対応  by Oba
'*              : 2010/11/18 Ver 003 ロケーション対応 by 鈴木
'*              : Rev 12.5.29 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*              : Rev 12.8.1 [バックアップセンター] bkcenter.aspからの呼び出し時、
'*              :            gjp180.exeの代わりにgjp290.exeを呼び出すように修正 by 吉村
'*              : Rev 18.5.7 No.18_020 ルート別ピッキングリストの検索条件項目「出力順」追加(s-851) by 矢俣
'*              : Rev 22.1.5   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>ﾙｰﾄ別ﾋﾟｯｷﾝｸﾞﾘｽﾄ</title>
</head>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
	
	Session("PROCID") = "GJR180"	
	
    Call asMain
%>

<%
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
%>
<frameset rows="335px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,600px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
	</frameset>
	<!--明細部分のファイル指定(下)-->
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






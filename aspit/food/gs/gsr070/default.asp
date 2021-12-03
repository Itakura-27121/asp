<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 21.12.3 default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 分類別仕入実績表：フレームを表示
'*  備考        :
'*  更新履歴    : 2000/12/01 Ver 001 ?A???d001?A?・?e  by ?a?J
'*              : 2001/04/17 Ver 002 METAA，T?I?E?u?I?X?@by ?N?c
'*              : 2002/04/24 Rev 1.2.2 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*              : 2002/07/08 Rev 1.2.3 店舗起動時の業態・地区非表示対応 by 中本
'*              : 2003/10/03 Rev 3.10.23 部門別対応  by やまむら
'*              : 2004/03/19 Rev 4.3.19 科目単位の集計を可能に変更  by やまむら
'*              : 2009/02/19 Ver 9.2.19 イートアンド対応 by 北原
'*              : 2010/03/31 Rev 10.3.31 SVF対応、FCｼﾞｰｻﾞｰSVR機能追加 by oisi
'*              : Rev 12.5.21 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*              : 2012/08/27 Rev 12.8.27 集計分類別出力機能追加　by 酒匂
'*              : 2012/12/12 Rev 12.12.12 帳票のポップアップ機能追加　by 渡邉
'*              : Rev 16.2.19  タイムアウト対応(S_仕入日次実績F #temp対応)、タイトル追加 by tamura
'*              : Rev 21.12.3  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No32 by 吉村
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
<title>分類別仕入実績表</title>
</head>

<%
	SESSION("PROCID") = "GSR070"	'Insert 2001/03/16(Fri) By Yamaguchi.
	'メイン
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
<frameset rows="248px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,490px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="2px" marginwidth="5px">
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
End Sub
%>

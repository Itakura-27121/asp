<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 21.12.21 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 食材別仕入表(食材単位)：初期画面表示(FCｻﾞｰ)
'*  備考        :
'*  更新履歴    : 2003/09/19 Ver 001 版数を001とする  by 山村
'*              : 2004/09/13 Rev 4.9.13 2重クリック防止およびWKを使用(DLLの負担軽減)  by 山村
'*              : 2005/11/7 Rev 5.11.7 レスポンス改善  by 山村
'*              : 2009/03/05 Rev 9.3.5 閉店店舗非表示対応 gsr162時のバグ修正(店舗選択なし時､紐付きのない店舗が表示される)　by 大庭
'*              : Rev 12.5.21 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*              : Rev 21.12.21 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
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
<title>食材別仕入表(食材単位)</title>
</head>

<%
	SESSION("PROCID") = "GSR162"	
	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	'セッションチェック
	if not cfSessionChk then exit sub
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	%>
	<frameset rows="275px,*" frameborder="yes" border="1" framespacing="0" cols="*"> 
		<frameset cols="*,675px,100px" frameborder="yes" border="1" framespacing="1" rows="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="../gsr160/title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="../gsr160/list.asp" marginheight="5px" marginwidth="0px">
			<!--コマンドボタン部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="../gsr160/command.asp" marginheight="5px" marginwidth="5px">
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
end sub
%>

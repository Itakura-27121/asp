<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.12.10 -->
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
'*  更新履歴    : 2001/02/06 Ver 001 版数を001とする  by 林田
'*              : 2002/06/24 Rev 1.6.2 版数を001とする  by 宮城
'*              : 2005/11/11 Rev 5.11.11 ﾚｽﾎﾟﾝｽ改善  by 山村
'*              : 2009/11/04 Rev 9.11.4  商品情報 追加  by 池松
'*              : 2010/08/30 Rev 10.8.30  関連付けがある場合でも商品情報がない場合はリンクできないようにする。  by 山村
'*              : 2010/12/17 Rev 10.12.17 食材承認一覧のバグ対応 by 土井
'*              : 2011/01/06 Rev 11.1.6 業者取扱開始日/終了日の追加 企業食材CD=""時の対応 by 神田
'*              : 2012/04/13 Rev 12.4.13 商品情報取得部にASPIT使用期間を考慮、商品情報取得部SQLバグ修正 by 酒匂
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>

<html>
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<title>食材承認一覧</title>
</head>

<%
	SESSION("PROCID") = "GMF420"	'Insert 2001/03/16(Fri) By Yamaguchi.
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset rows="140px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	
		<frameset cols="*,430px,120px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		
		<!--明細部分のファイル指定(下)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
	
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

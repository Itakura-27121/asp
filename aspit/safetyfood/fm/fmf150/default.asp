<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 22.1.17 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2009/12/4 Ver 001 版数を001とする  by Seike
'*              : 2010/11/16 Rev 10.11.16 食の安心改善対応  by doi
'*              : 2012/02/10 Rev 12.2.10  検索条件にASPIT使用期間を追加 by 酒匂
'*              : 2014/09/17 Rev 14.9.17  食材は商品情報管理区分=対象のものだけを表示 by 西野
'*              : Rev 22.1.17  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>栄養成分単位変換マスタ</title>
</head>

<%
	SESSION("PROCID") = "FMF150"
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
	<frameset rows="245px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,600px,105px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="15px" marginwidth="5px">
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
<%end sub%>
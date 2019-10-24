<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  版数		: 006
'*  機能概要	: 初期画面を表示
'*  備考		:
'*  更新履歴	: 2000/02/20 Ver 001 版数を001とする  by 林田
'*				: 2005/01/18 Rev 5.1.25 DL/UL機能の追加  by 元野
'*				: 2005/06/02 Rev 5.6.2 項目追加(発注制御区分)  by toho大森
'*				: 2006/07/19 Rev 6.7.19 店舗ﾚｼﾋﾟ、基本食材対応  by 山村
'*				: 2009/11/30 Rev 9.11.30 添付ファイル DL/UL対応　by 池松
'*				: 2010/11/16 Rev 10.11.16 企業の商品情報関連付けに対応 by 鈴木
'*          　　: 2012/04/26 Rev 12.4.26 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*          　　: 2014/10/17 Rev 14.10.17 ﾒﾆｭｰで食材追加時、企業食材であればM_企業仕入先を考慮する by 西野
'************************************************************************
%>
<html>
<!--Revision 14.10.17 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>レシピマスタ</title>
</head>

<%
	SESSION("PROCID") = "GMF310"
	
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
<frameset rows="185px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	
	<frameset cols="*,670px,105px" frameborder="YES" border="1" framespacing="1" cols="*">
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
<%
End Sub
%>

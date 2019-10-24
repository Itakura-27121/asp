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
'*  版数			: 001
'*  機能概要		: フレーム分割
'*  備考			:
'*  更新履歴		: 2001/07/12 Ver 001 版数を001とする  by 山村
'*  更新履歴		: 2003/06/19 Rev 3.6.19 初期表示日付追加  by 山村
'*  更新履歴		: 2003/07/28 Rev 3.9.24 勤怠予定出力区分追加  by 藤田
'*  更新履歴		: 2004/03/02 Rev 4.3.2 M_企業修正にデータがない場合のバグ修正  by 山村
'*  更新履歴		: 2004/07/02 Rev 4.7.6 業態別基本マスタ対応  by 山村
'*  更新履歴		: 2009/10/09 Rev 9.10.9		入力制御対応  by Seike
'*  更新履歴		: 2009/10/26 Rev 9.10.26	項目【入力可能時刻】追加 by Seike
'************************************************************************
%>
<html>
<!---Revision 9.10.26 --->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>売上基本マスタ</title>
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</SCRIPT>
<%
	SESSION("PROCID") = "GMF540"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'使用可能ユーザであるかどうかチェック
	call csCheckUseFunction(SESSION("PROCID"))
%>
	<frameset rows="70px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(左上)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<frameset cols="270px,*" frameborder="YES" border="1" framespacing="1" rows="*">
			<frameset rows="*,70px" frameborder="YES" border="1" framespacing="1" rows="*">
				<!--業態リスト表示(左下)-->
				<frame name="fraList" scrolling="auto" src="list.asp" marginheight="5px" marginwidth="5px">
				<!--コマンドボタン部分のファイル指定(右上)-->
				<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
			</frameset>
			<!--明細表示(右下)-->
			<frame name="fraMeisai" scrolling="auto" src="meisai.asp" marginheight="5px" marginwidth="5px">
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

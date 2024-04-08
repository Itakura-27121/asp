<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 008
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2000/01/24 Ver 001 版数を001とする  by 林田
'*				  : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*				  : 2003/03/20 Ver 003 売掛月度での照合対応　by toho大森
'*				  : 2010/07/26 Ver 004 金額表示区分追加　by 樋野
'*  　　　　　　　: 2011/09/16 Rev 11.9.16 金額非表示対応 by y.ikematsu
'*  　　　　　　　: 2019/05/27 Rev 19.5.27 No.18_015 軽減税率対応(s-57) by 石川
'*				 : Rev 23.4.19 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*				 : Rev 24.1.11 V2A9-861トーホー様買掛システム（2次フェーズ）（s-1263） by 村山
'*				 : Rev 24.4.5 V2A9-1037 Fullstar 、チャットBOT埋め込み対応の件(help-11339) by 阿部
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<!-- Rev 24.4.5 -->
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<title>売掛照合</title>
</head>

<SCRIPT Language="JavaScript">
	<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
	-->
</SCRIPT>


<%

	SESSION("PROCID") = "GUF010"	'Insert 2001/03/16(Fri) By Yamaguchi.
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))

    '帳合先モジュールからの遷移フラグ
    Dim xintChoaiFlg
    If Request("isChoai") = "1" Then
        xintChoaiFlg = 1
    Else
        xintChoaiFlg = 0
    End If

	%>
	<frameset id="fraParent" rows="180px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	
		<frameset cols="*,435px,120px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="list.asp?isChoai=<%=xintChoaiFlg%>" marginheight="5px" marginwidth="5px">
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
end sub
%>

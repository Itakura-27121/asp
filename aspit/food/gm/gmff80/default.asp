<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 21.10.21 -->
<%
'********************************************************
'                       インクルード
'********************************************************
%>
<!--#include file="../../common/include.asp"-->
<!--#INCLUDE FILE="const.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2009/02/12 Ver 001 版数を001とする  by Suzuki
'*              : Rev 21.10.21 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>配送ルートマスタ</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
	
	Session("PROCID") = "GMFF80"	
	
    call asMain

sub asMain()
	'セッションの値設定
	call cfSessionSet
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'営業所選択ログインの場合、企業の存在チェック
	Dim xStr
	Dim agstrResultFlg
	Dim strTmpTbl()
	Dim intTmpCnt
	If Session("Wk_BrcCd") <> "0" Then
		
		'データベース接続
		Call cfConnectDatabase
		
		'企業データ取得
		intTmpCnt = 0
		xStr = afGetSqlSelectKigyoList(Session("wk_ComCD")	, Session("Wk_BrcCd"))
		agstrResultFlg = cfMkArraySearchData(xStr, intTmpCnt, strTmpTbl, false)
		'対象企業が存在しない場合、エラー画面表示
		If (intTmpCnt <= 1) Then
			'データベース接続解除
			Call cfCloseDatabase
			Response.Redirect("kigyouError.asp?menuBtnFlag=true")
			Exit Sub
		End If
		
		'データベース接続解除
		Call cfCloseDatabase
	End If
%>
	<frameset cols="252px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
		<frameset rows="*,65px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--検索部分のファイル指定(左上)-->
			<frame name="fraList" scrolling="auto" src="list.asp" marginheight="5px" marginwidth="5px" noresize>
			<!--コマンドボタン部分のファイル指定(左下)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px" noresize>
		</frameset>
		<frameset rows="60px,*" frameborder="YES" border="1" framespacing="1" cols="*" noresize>
			<!--タイトル部分のファイル指定(右上)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px" noresize>
			<!--明細部分のファイル指定(右)-->
			<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px" noresize>
		</frameset>
	</frameset>
<%
end sub
%>

<body>

</body>
</html>

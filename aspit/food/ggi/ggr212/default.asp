<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　　: default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　: FCｻﾞｰ版
'*  更新履歴　　　: 2010/02/25 Rev 10.2.25 新規作成 by 鈴木
'*                : Rev 14.3.19 出力単位追加対応 by 酒匂 
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<!-- Revision 14.3.19 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>棚卸一覧(F)</title>
</head>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
	SESSION("PROCID") = "GGR212"
	
    Dim agintBunruiTanaKbn          '分類別棚卸区分
	Dim agintError		'ｴﾗｰｺｰﾄﾞ
	
	'主処理
	Call asMain
%>

<%
Sub asMain()
	Dim xSql
	Dim xintHeight
	
	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'DB接続
	Call cfConnectDatabase
	
	'在庫ｺﾝﾄﾛｰﾙﾏｽﾀから分類別棚卸区分の値を取得
	xSql = ""
	xSql = xSql & "SELECT IsNull(MAX(分類別棚卸区分), 0) AS 分類別棚卸区分"
	xSql = xSql & "     , COUNT(*) AS 件数"
	xSql = xSql & "  FROM M_在庫ｺﾝﾄﾛｰﾙ"
	xSql = xSql & " WHERE 企業CD IN ( "
	xSql = xSql & "        SELECT DISTINCT"
	xSql = xSql & "               企業CD"
	xSql = xSql & "          FROM M_店舗"
	xSql = xSql & "         WHERE FCｻﾞｰ企業CD = " & Session("wk_ComCD")
	xSql = xSql & "           AND 店舗区分=0 "
	xSql = xSql & "                 ) "
	objRS.Open xSql,objConn
	If err <> 0 Then
		'エラー
		Call asErrorHTML(99)
		Call cfCloseDatabase
		Exit Sub
	End If
	If Trim(CStr(objRs("件数"))) = "0" Then
		'在庫ｺﾝﾄﾛｰﾙﾏｽﾀ登録なし
		Call asErrorHTML(2)
		Call cfCloseDatabase
		Exit Sub
	End If
	
	xintHeight = 260
	If Trim(CStr(objRs("分類別棚卸区分"))) = "0" Then
		xintHeight = xintHeight - 30
	End If
	
	'DB接続解除
	Call cfCloseDatabase
	
%>
<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="<%= xintHeight%>px,*">
	<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,715px,100px">
		<!--タイトル部分のファイル指定(上右)-->
		<frame name="fraTitle" scrolling="no" src="../ggr210/title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
		<!--コマンドボタン部分のファイル指定(上左)-->
		<frame name="fraCommand" scrolling="no" src="../ggr210/command.asp" marginheight="5px" marginwidth="5px">
	</frameset>
	<!--プレビュー部分のファイル指定(中)-->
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

<%
Sub asErrorHTML(vintErrCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: vintErrCd:ｴﾗｰ番号
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2010/02/25 Rev 10.2.25 新規作成 by 鈴木
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "../ggr210/error.asp?errorCd=<% = vintErrCd%>";
}
-->
</script>
<body OnLoad="GotoError();"></body>
<%
End Sub
%>

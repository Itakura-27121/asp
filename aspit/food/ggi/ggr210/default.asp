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
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2002/01/28 Ver 001 版数を001とする  by 田代
'*              : 2002/04/24 Rev 1.1.0 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*              : 2004/10/14 Rev 4.10.14 FC判との統合  by toho大森
'*              : 2008/08/22 Rev 8.8.22  棚卸単位変換対応、rpx対応、FC統合(ggf270→ggf211) by 大庭
'*              : 2009/03/13 Rev 9.3.13  複数棚卸単位対応 by 大庭
'*              : 2009/05/27 Rev 9.5.27  分類別棚卸対応 by 田中
'*              : 2009/11/17 Rev 9.11.17 出力区分が集計の場合、誤った単価表示がされるバグ修正 by 鈴木
'*              : 2010/02/25 Rev 10.2.25 SVF化、ｼﾞｰ/ｻﾞｰ/SVR機能追加、企業計出力区分の追加 by 鈴木
'*              : 2010/10/06 Ver 10.10.6 同一店舗で複数単位の棚卸を行った際に企業出力の棚卸金額が異常値になるバグを修正 by 鈴木
'*              : 2010/10/13 Ver 10.10.13 棚卸単位を途中で変更した場合の対応 by 山村
'*              : Rev 12.4.2 複数発注分類で同一食材を同数棚卸した場合に棚卸数量が異常値となるバグ修正 by 鈴木
'*              : Rev 12.4.20 在庫基本マスタの分類別棚卸区分が実施しない かつ 複数発注分類に属する食材が存在する場合に "コード順"、"企業単位"出力の棚卸数量が異常値となるバグ修正 by 鈴木
'*              : Rev 14.3.19 出力単位追加対応 by 酒匂 
'************************************************************************
%>
<html>
<!-- Revision 14.3.19 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>棚卸一覧</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
	
	SESSION("PROCID") = "GGR210"
		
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
	xSql = xSql & "SELECT 分類別棚卸区分"
	xSql = xSql & "  FROM M_在庫ｺﾝﾄﾛｰﾙ"
	xSql = xSql & " WHERE 企業CD = " & Session("wk_ComCD")
	objRS.Open xSql,objConn
	If err <> 0 Then
		'エラー
		Call asErrorHTML(99)
		Call cfCloseDatabase
		Exit Sub
	End If
	If objRs.EOF Then
		'マスタ登録なし
		Call asErrorHTML(1)
		Call cfCloseDatabase
		Exit Sub
	End If
	
	xintHeight = 235
	If Trim(CStr(objRs("分類別棚卸区分"))) = "0" Then
		xintHeight = xintHeight - 30
	End If
	
	'DB接続解除
	Call cfCloseDatabase
	
%>
<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="<%= xintHeight%>px,*">
	<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,705px,100px">
		<!--タイトル部分のファイル指定(上右)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
		<!--コマンドボタン部分のファイル指定(上左)-->
		<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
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
'*  更新履歴　: 2001/01/25 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "error.asp?errorCd=<% = vintErrCd%>";
}
-->
</script>
<body OnLoad="GotoError();"></body>
<%
End Sub
%>

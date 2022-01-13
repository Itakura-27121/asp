<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.1.4 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : フレーム分割
'*  備考        :
'*  更新履歴    : 2001/12/07 Ver 001 版数を001とする  by 山村
'*              : 2002/03/08 Ver 1.1.2 版数を001とする  by 宮城
'*              : 2003/03/03 Ver 1.2.3 M_発注分類・M_業態発注分類をM_企業・M_店舗と紐付け  by 不老
'*              : 2009/02/26 Rev 9.2.26 登録状況ﾀﾞｳﾝﾄｰﾄﾞ機能追加(ｲｰﾄｱﾝﾄﾞ様対応)  by 土井
'*              : 2011/12/19 Rev 11.12.19 閉店対応が不十分だったため修正(発注分類の取得)  by 山村
'*              : 2013/05/13 Rev 13.05.13 未承認食材のオーダーブック登録対応 by 江崎
'*              : Rev 21.11.02 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3 by 吉村
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>オーダブックダウンロード</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
	SESSION("PROCID") = "GMF740"	

	'メイン
	call asMain
	
Sub asMain()
Dim agintHeight

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub

	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する	add by doi	Rev9.2.26
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'upd sta Rev 13.5.13
	Select Case Session("wk_ComType")
	Case "2"
		'仕入先
		agintHeight="190px"
	Case "4"
		'店舗
		agintHeight="123px"
	Case Else
		agintHeight="160px"
	End Select
	
	'if Session("wk_ComType")="4" then
	'	agintHeight="123px"
	'else
	'	agintHeight="160px"
	'end if
	'upd end Rev 13.5.13


	'業者食材一覧
	%>
		<frameset rows="<%=agintHeight%>,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<frameset cols="*,400px,105px" frameborder="YES" border="1" framespacing="1" cols="*">
				<!--タイトル部分のファイル指定(上左)-->
				<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
				<!--検索部分のファイル指定(上中)-->
				<frame name="fraSearch" scrolling="no" src="search.asp" marginheight="5px" marginwidth="5px">
				<!--コマンド部分のファイル指定(上右)-->
				<frame name="fraCommand" scrolling="no" src="command.asp?hidCommandPhase=0" marginheight="5px" marginwidth="5px">
			</frameset>
			<!--一覧部分のファイル指定(中)-->
				<!--一覧部分のファイル指定(下)-->
				<frame name="fraList" noresize scrolling="no" src="../null.asp" marginheight="0px" marginwidth="0px">
			</frameset>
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

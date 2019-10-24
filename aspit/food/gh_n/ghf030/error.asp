<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  版数　　　　　: 001
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/01 Ver 001 版数を001とする  by 志藤
'*				  : 2011/05/10 Ver 11.5.10 ﾒｯｾｰｼﾞの追加（ﾒﾆｭｰ分類1）
'************************************************************************
Dim xErrMsg
Dim xMstName

	xErrMsg=""
select case Request("errorCd")
case "10"
	xErrMsg="データベースの接続に失敗しました"

case "80"
	xErrMsg="メニュー分類1のマスタ登録がありません"

case "92"
	xErrMsg="全ての対象食材の発注日がすでに過ぎています"
case "93"
	xErrMsg="納品日が設定されていない食材が存在しました"
case "94"
	xErrMsg="レシピ展開時に使用数量にオーバーフローが起こりました"
case "95"
	xErrMsg="レシピ展開時にエラーが起こりました"
case "96"
	xErrMsg="データの取得に失敗しました"
case "97"
	xErrMsg="ワークテーブル使用時にエラーが起こりました"
case "98"
	xMstName = ""
	select case Request("targetMstCd")
		case 1
			xMstName = "店舗"
		case 2
			xMstName = "部門"
		case 3
			xMstName = "科目"
		case 4
			xMstName = "メニュー分類"
	end select
	xErrMsg= xMstName & "マスタのデータが削除されているので<br>処理できませんでした"
case "99"
	xErrMsg="データベースエラー(管理者に問い合わせてください)"
end select	
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
</head>

<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red" ><strong><%=xErrMsg%><br></strong></font>
			<p>
			<!--ﾒﾆｭｰ画面に戻る-->
			<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
			<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1>
			</form>
			</center>
		</td></tr></table>
		
</body>
<SCRIPT Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</SCRIPT>
</html>
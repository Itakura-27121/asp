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
'*  更新履歴　　　: 2001/02/13 Ver 001 版数を001とする  by 志藤
'*  更新履歴　　　: 2005/02/22 Ver 002 全面見直し  by 山村
'*  更新履歴　    : Rev 12.8.10 新規作成 by tamura
'************************************************************************
Dim xMsg

	select case Request("errorCd")
	case "5"
		xMsg="仕入先の情報が正しく取得できませんでした。<br><br>発注状況一覧画面で<br>再度、検索を実行してください。"
	case "90"
		'データベースエラー処理
		xMsg="処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
	case "95"
		xMsg="入力した発注日を過ぎました。<br>発注条件指定からやり直してください"
	case "96"
		xMsg="データの取得に失敗しました"
	case "97"
		xMsg="ワークテーブル使用時にエラーが起こりました"
	case "98"
	'マスタにデータが存在しない
		xMsg="マスタデータが削除されているので<br>処理できませんでした"
	case "99"
		'データベースエラー処理
		xMsg="処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
	end select
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<SCRIPT Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</SCRIPT>
</head>

<body>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
		<font color="red" ><strong><%=xMsg%><p></strong></font>

<%if Request("errorCd") = "95" then%>
	<p>
	<INPUT type="button" value="発注条件指定に戻る" style="HEIGHT: 25px; WIDTH: 130px"
	onclick="document.frmHacchujokyo.submit();" id=button1 name=button1></center>
	<!--発注条件指定に戻る-->
	<form action="../ghf010/default.asp" method="POST" name="frmHacchujokyo" target="_top">
	</form>
<%else%>
	<%if Request("errorCd") = "5" or Request("errorCd") = "90" then%>
	<%'発注コメント入力ポップアップからの遷移時%>
		<p>
		<!--閉じる-->
			<input type="button" value="閉じる" onclick="top.window.close();"
			 style="HEIGHT: 25px; WIDTH: 100px" id=button1 name=button1>
		</form>
	<%else%>
		<p>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1>
		</form>
	<%end if%>
<%end if%>
	</td></tr></table>
	
</body>
</html>
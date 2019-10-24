<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="common/html.asp"-->
<%
'************************************************************************
'*  ファイル名	: error.asp
'*  版数		: 001
'*  機能概要	: ｴﾗｰ画面を表示
'*  備考		:
'*  更新履歴	: 2002/09/18 Ver 001 版数を001とする  by 山村
'*				: 2011/03/31 Rev 11.3.31 iPhone/iPad対応 by 鈴木
'*				: Rev 12.2.23 PC以外で表示時、実行時エラーになる不具合を修正 by 田坂
'************************************************************************
	Dim xErrMsg
	Dim xintErrCd
	
	'エラーコード取得
	xintErrCd = Request("errorCd")
	'メッセージ設定
	Select Case xintErrCd
		Case "1"
			xErrMsg = "仕入先関連マスタに必要なデータが存在しませんでした"
		Case "2"
			xErrMsg = "発注分類マスタに必要なデータが存在しませんでした"
		Case "3"
			xErrMsg = "店舗マスタに必要なデータが存在しませんでした"
		Case "10"
			xErrMsg = "入力した発注日を過ぎました<br>発注条件指定からやり直してください"
		Case "11"
			xErrMsg = "締時間をまたいでの発注入力はできません"
		Case "99"
			xErrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	End Select
	
	'HTML出力
	Select Case Session("LogonDevice")
		Case G_CON_IPAD,G_CON_ANDROID_TABLET	'▼▼▼ タブレットの場合 ▼▼▼
%>
<html>
<head>
<%
Call asHTMLHeaderKensaku_Webkit()
%>
</head>
<body>
<table align="center" width="100%" height="100%">
<tr align="center">
	<td NOWRAP align="center">
		<center>
			<font class="fontErrorMessage"><%=xErrMsg%></font><br>
			<%If xintErrCd = "9" Or xintErrCd = "10" Then%>
			<!--発注条件指定に戻る-->
			<input type="button" value="発注条件指定に戻る" style="height:40px; width:200px;" onclick="document.frmBackHacchuShitei.submit();" id=button2 name=button2>
			<%Else%>
			<!--ﾒﾆｭｰ画面に戻る-->
			<input type="button" value="ﾒﾆｭｰに戻る" style="height:40px; width:130px;" onclick="document.frmBackMenu.submit();" id=button1 name=button1>
			<%End If%>
		</center>
	</td>
</tr>
</table>
<%
'戻るフォームの出力
Call asHTMLReturnForm_Webkit()
%>
</body>
</html>
<%
		Case G_CON_IPHONE,G_CON_ANDROID_PHONE	'▼▼▼ スマートフォンの場合 ▼▼▼
%>
<html>
<head>
<%
Call asHTMLHeaderKensaku_Webkit()
%>
</head>
<body>
<table align="center" width="100%" height="100%">
<tr align="center">
	<td NOWRAP align="center">
		<center>
			<font class="fontErrorMessage"><%=xErrMsg%></font><br>
			<%If xintErrCd = "9" Or xintErrCd = "10" Then%>
			<!--発注条件指定に戻る-->
			<input type="button" value="発注条件指定に戻る" style="height:40px; width:200px;" onclick="document.frmBackHacchuShitei.submit();">
			<%Else%>
			<!--ﾒﾆｭｰ画面に戻る-->
			<input type="button" value="ﾒﾆｭｰに戻る" style="height:40px; width:200px;" onclick="document.frmBackMenu.submit();">
			<%End If%>
		</center>
	</td>
</tr>
</table>
<%
'戻るフォームの出力
Call asHTMLReturnForm_Webkit()
%>
</body>
</html>
<%
		Case Else	'▼▼▼ 通常ログオンの場合 ▼▼▼
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
</head>
<script Language="JavaScript">
<!--
	history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center">
	<td NOWRAP align="center">
		<center>
			<font color="red" ><strong><%= Session("LogonDevice")%><%=xErrMsg%><br></strong></font>
			<%If xintErrCd = "9" Or xintErrCd = "10" Then%>
			<!--発注条件指定に戻る-->
			<form action="../ghf010/default.asp" method="POST" name="frmHacchujokyo" target="_top">
				<input type="submit" value="発注条件指定に戻る" style="height:25px; width:130px;">
			</form>
			<%Else%>
			<!--ﾒﾆｭｰ画面に戻る-->
			<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
				<input type="submit" value="ﾒﾆｭｰに戻る" style="height:25px; width:100px;">
			</form>
			<%End If%>
		</center>
	</td>
</tr>
</table>
</body>
</html>
<%
	End Select
%>
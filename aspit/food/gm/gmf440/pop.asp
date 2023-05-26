<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : pop.asp
'*  版数            : 1.0.0
'*  機能概要        : 店舗毎単価設定ウィンドウを表示
'*  備考            :
'*  更新履歴        : Rev 23.05.24 V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 山下
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<title>店舗毎単価設定</title>
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">	
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
<%

	'メイン
	call asMain
	
Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 23.05.24 V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 山下
'************************************************************************

	'店舗毎単価の明細表示
	


%>
<body>
	<center>
	'店舗毎単価の明細表示


		'ボタンの表示
		<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
		<tr align="center">
			<td>
				<input type="button" name="btnUpdate" id="btnUpdate" style="HEIGHT: 25px; WIDTH: 110px" 
				 value="更新" onclick="<!--更新処理-->;">
			</td>
			<td>
				<input type="button" name="reset1" id="reset1" style="HEIGHT: 25px; WIDTH: 110px"
				 value="入力リセット" onclick="<!--入力リセット処理-->;">
			</td>
			<td>
				<input type="button" name="close1" id="close1" style="HEIGHT: 25px; WIDTH: 110px"
				 value="閉じる" onclick="<!--閉じる処理-->;">
			</td>
		</tr>
		</table>
		
		
	</center>
</body>
</html>

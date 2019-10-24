<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->
<%
'************************************************************************
'*  ファイル名  : error.asp
'*  機能概要    : エラー画面
'*  備考        :
'*  更新履歴    : Rev 12.10.22 新規作成  by tamura
'*              : Rev 14.7.2   M_発注支援基本設定のマスタチェック追加 by 吉村
'*              : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'************************************************************************
	Dim xMsg

	Select Case Request("hidError")
		Case 0
			xMsg = "企業マスタに必要なデータが存在しませんでした"
		Case 1
			xMsg = "店舗マスタに必要なデータが存在しませんでした"
		Case 2
			xMsg = "科目マスタに必要なデータが存在しませんでした"
		Case 3
			xMsg = "選択可能な仕入先が存在しませんでした"
		Case "4"
			xMsg = "食材管理設定マスタが存在しませんでした"
		Case "5"
			xMsg = "発注基本設定マスタが存在しませんでした"
		Case "6"
			xMsg = "棚卸ファイルが存在しませんでした"
		Case "7"
			xMsg = "発注支援基本設定データが登録されていません。<br>食材管理設定画面で登録してください。"
		Case "8"
			xMsg = "発注支援を使用しない設定になっています。<br>当機能のご利用を希望される際は、<br>アスピット担当営業までご相談ください。"
		Case Else
			xMsg = "処理がタイムアウトになりました<br>時間を置いて再度実行してください"
	End Select
	
%>
<html style="height: 100%;">
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%
'--------------------------------------------------
' CSS読み込み（全機能共通、機能別、プログラム固有）
'--------------------------------------------------
Call csIncludeCommonCssHtmlHeader()
%>
<title>該当データなしまたはDBエラー</title>

<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
</head>
<body style="height: 100%;">
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center">
	<td NOWRAP align="center">
		<span class = "forMessage"><% =xMsg %></span>
		<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent">
			<input type="submit" value="ﾒﾆｭｰへ戻る" style="HEIGHT: 25px; WIDTH: 110px" id="submit1" name="submit1">
		</form>
	</td>
</tr>
</table>
</body>
</html>

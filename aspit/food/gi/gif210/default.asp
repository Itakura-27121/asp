<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 22.2.2 -->
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「RFM分析照会」・初期アクセスファイル
'*  備考        :
'*  更新履歴    : 2002/01/07 Ver 001 版数を001とする  by 宮城
'*              : 2002/04/24 Rev 1.1.0 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*              : Rev 8.1.7    顧客のJOIN条件変更  by 山村
'*              : Rev 8.5.15   DM出力部ﾊﾞｸﾞ対応(Null回避,顧客を店舗CDで絞込)/2重ｸﾘｯｸ防止処理追加 by 大庭
'*              : Rev 8.7.16   店舗ログイン時自店舗のみ表示対応(URLのhidTenpoFlgにて判定) by 大庭
'*              : Rev 10.6.16  SVF化,操作監視履歴処理追加 by 田坂
'*              : Rev 16.3.23  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 吉村
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'*              : Rev 22.2.2 No.213 ポケットフーズ様専用画面ブラウザ対応（s-1090）by 横尾
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>RFM分析照会</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

<%
	SESSION("PROCID") = "GIF210"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	'セッションチェック
	if not cfSessionChk then exit sub

	%>
	<frameset rows="133px,*" frameborder="YES" border="1" framespacing="1" cols="*"> 
		<frameset cols="*,500px,113px" frameborder="YES" border="1" framespacing="1" rows="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="auto" src="kensaku.asp?hidTenpoFlg=<%=request("hidTenpoFlg")%>" marginheight="5px" marginwidth="2px">
			<!--コマンドボタン部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="25px" marginwidth="5px">
		</frameset>
		<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="*">
			<!--明細部分のファイル指定(下左)-->
			<frame name="fraMeisai" noresize scrolling="no" src="../null.asp" marginheight="0px" marginwidth="0px">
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

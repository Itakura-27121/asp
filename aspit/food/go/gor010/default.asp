<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.1.7 -->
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
'*  更新履歴    : 2006/08/09 Ver 6.8.9 新規作成  by T.Yoshimura
'*              : 2008/07/23 Ver 8.7.23 ﾛｲﾔﾘﾃｨ計算機能追加 by 大庭
'*              : 2008/04/08 Rev 10.4.8 SVF対応 by tamura
'*              : 2011/02/24 Rev 11.2.24 FC請求改善対応 by M.Iiduka
'*              : 2011/04/22 Rev 11.4.22 請求元ﾍｯﾀﾞｰ項目可変対応 by 神田
'*              : 2011/12/06 Rev 11.12.6 伝票表示時に請求対象外仕入先が出るバグ修正 by 山村
'*              : Rev 18.10.9  出力対象としていない仕入先、店舗合計ヘッダーが表示される不具合対応 (help-3226) by tamura
'*              : Rev 19.8.6  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 松尾み
'*              : Rev 22.1.6 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 横尾
'*              : Rev 22.1.7   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<title>請求書発行</title>
</head>

<%
	SESSION("PROCID") = "GOR010"
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
%>
<frameset rows="290px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,440px,120px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
	</frameset>
	<!--明細部分のファイル指定(下)-->
	<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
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

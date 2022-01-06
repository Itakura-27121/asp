<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.1.5 -->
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
'*              : 2004/04/16 Rev 4.4.16 新規作成 by 山村
'*              : 2004/12/07 Rev 4.12.7 店単位仕分リスト対応,AR2(rpx)対応 by 山村
'*              : 2007/01/17 Rev 7.1.17 検索条件追加 by 姫原
'*              : 2007/04/04 Rev 7.4.4 改頁KEYを追加 by 山村
'*              : 2007/11/05 Rev 7.11.5 食材別表示時、納品日を検索条件から削除(バグ修正)追加 by 山村
'*              : 2009/04/22 Rev 9.4.22 単価、単位、金額表示追加 by M.Iiduka
'*              : 2010/03/17 Rev 10.3.17 SVF化対応 by 大庭
'*              : Rev 21.10.26 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'*              : Rev 22.1.5   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>店別仕分リスト</title>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>

<%
	SESSION("PROCID") = "GJR140"	
	'メイン
	call Main
	
Sub Main()

	'セッションの値設定onSet
	
	call cfSessionSet
	'セッションチェック
	if not cfSessionChk then exit sub

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
%>
	<frameset rows="180px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,420px,130px" frameborder="YES" border="1" framespacing="1" rows="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上右)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(下)-->
		<frame name="fraCrw" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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

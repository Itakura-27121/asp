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
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2001/05/07 Ver 001 版数を001とする  by 田中
'*              : 2001/11/08 Ver 002 諸口,相場品対応  by 山村
'*              : 2001/12/13 Ver 003 相場品区分によるエラーチェック方法変更  by 宮城
'*              : 2002/08/01 Ver 1.3.0 本部売価入力時に店舗売価に反映させる  by 宮城
'*              : 2002/08/01 Ver 1.4.0 前回情報に反映させる  by 宮城
'*              : 2003/01/10 Ver 1.4.1 WHERE文修正  by 山村
'*              : 2004/04/13 Ver 4.4.13 単価チェック修正  by 山村
'*              : 2006/02/14 Ver 6.2.14 企業食材名称検索部バグ修正  by 山村
'*              : 2019/03/28 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'*              : Rev 21.10.28 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'*              : Rev 21.12.3  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No32 by 吉村
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<script language="JavaScript">
<!--

	//ブラウザの戻るボタンを無効化
	history.forward();
	
-->
</script>
<title>企業食材単価マスタ</title>
</head>

<%
	SESSION("PROCID") = "GMF500"	
	
	'メイン
	call Main
	
Sub Main()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset rows="215px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,460px,130px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(下)-->
		<frame name="fraMeisai" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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

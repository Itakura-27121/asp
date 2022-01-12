<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.1.7 -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2008/12/03 Rev 8.12.3 店舗単位での締めに伴う対応  by M.Iiduka
'*              : 2009/10/01 Rev 9.10.1 一度も締めが行われていない場合、検索結果なしとなるバグ修正 by M.Iiduka
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'*              : Rev 22.1.7   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
<%
'********************************************************
' INCLUDE 
'********************************************************
%>
<!--#include file="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>小口現金入金入力</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
	SESSION("PROCID") = "GFF120"	
    call asMain

sub asMain()
	'セッションの値設定
	call cfSessionSet
	'セッションチェック
	if not cfSessionChk then exit sub
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
%>
	<frameset rows="130px,*" frameborder="YES" border="1" framespacing="1" cols="*" >
	<frameset cols="*,500px,100px" frameborder="YES" border="1" framespacing="1" rows="*"> 
		<!--タイトル部分のファイル指定(右上)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
		<!--コマンドボタン部分のファイル指定(左下)-->
		<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
	</frameset>
		<!--明細部分のファイル指定-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
	</frameset>
<%
end sub
%>

<body>

</body>
</html>

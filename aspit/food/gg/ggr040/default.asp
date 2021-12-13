<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.12.10 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 納品明細書
'*  備考        :
'*  更新履歴    : 2000/12/01 Ver 001 版数を001とする    by ?a?J
'*              : 2001/04/17 Ver 002 METAA，T?I?E?u?I?X?@by ?N?c
'*              : 2002/04/24 Rev 1.1.0 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*              : 2002/07/02 Rev 1.1.1 在庫締年月''を考慮	 by 中本
'*              : 2003/12/02 Rev 3.12.2 未来日付の許可  by 山村
'*              : 2005/03/15 Rev 5.3.15 配送センター対応・AR2化  by toho大森
'*              : 2005/04/25 Rev 5.4.25 科目対応	by toho大森
'*              : 2005/07/01 Rev 5.7.1 改ページ時のバグ修正  by 山村
'*              : 2005/10/18 Rev 5.10.19 客注対応 by 安倍
'*              : 2010/04/06 Rev 10.4.5 閉店店舗非表示対応 by 田坂
'*              : 2010/04/06 Rev 10.4.6 SVF化対応 by 田坂
'*              : 2011/02/10 Rev 11.2.10 納品明細書レイアウト変更対応 by M.Iiduka
'*              : 2013/11/15 Rev 13.11.15 配送ﾊﾟﾀｰﾝ追加対応 by 酒匂
'*              : 2014/10/17 Rev 14.10.17 振替元部門対応 by 末永
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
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
<title>納品明細書</title>
</head>

<%
	SESSION("PROCID") = "GGR040"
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
	<frameset rows="270px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,590px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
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

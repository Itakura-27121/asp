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
'*  機能概要    : 食材別推移表
'*  備考        :
'*  更新履歴    : 2001/04/11 Ver 001 ?A???d001?A?・?e  by ???I
'*              : 2001/04/17 Ver 002 METAA，T?I?E?u?I?X?@by ?N?c
'*              : 2002/02/12 Rev1.1.0 レスポンス改善
'*              : 2002/04/03 Rev1.1.1 複数店舗選択時のバグ修正(三件以上時) miyagi
'*              : 2002/04/04 Rev1.2.1 表示条件追加  miyagi
'*              : 2002/04/24 Rev 1.3.1 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*              : 2003/10/14 Rev 3.10.14 部門対応 by 山村
'*              : 2003/12/22 Ver 3.12.22 抽出条件追加対応 by toho大森
'*              : 2004/08/23 Ver 4.8.23 抽出条件追加(仕入先)対応 by 山村
'*              : 2006/07/05 Rev 6.7.5 不具合修正(店舗or食材大分類未選択時エラー)
'*              :                      L_ログへの出力処理削除、ﾕｰｻﾞ仕様制限機能追加 by 安倍
'*              : 2009/03/09 Rev 9.3.9 ストアド移行 AR2.0移行対応 by 鈴木
'*              : 2010/04/19 Rev 10.4.19 SVF化 by 田坂
'*              : 2010/04/26 Rev 10.4.26 FCジー・FCザー・SVR機能追加 by 田坂
'*              : Rev 16.3.14 レスポンス対応 by tamura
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
<title>食材別推移表</title>
</head>

<%

	SESSION("PROCID") = "GSR110"	
	
	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset rows="210px,*" frameborder="yes" border="1" framespacing="0" cols="*"> 
		<frameset cols="*,700px,100px" frameborder="yes" border="1" framespacing="1" rows="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="list.asp" marginheight="0px" marginwidth="0px">
			<!--コマンドボタン部分のファイル指定(上右)-->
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

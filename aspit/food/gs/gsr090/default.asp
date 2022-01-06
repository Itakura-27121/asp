<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.1.6 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : フレームを表示
'*  備考        :
'*  更新履歴    : 2001/04/16 Ver 001 ?A???d001?A?・?e  by ?c??
'*              : 2001/04/17 Ver 002 METAA，T?I?E?u?I?X?@by ?N?c
'*              : 2002/04/04 Ver 003 sougoukeinomiTuika by miyagi
'*              : 2002/04/24 Rev 1.4.1 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*              : 2003/09/19 Rev 3.9.19 部門対応  by 山村
'*              : 2003/09/19 Rev 3.10.24 業態/地区計の表示/非表示対応  by 山村
'*              : 2004/06/30 Rev 4.6.30 Rev 3.10.24のバグ対応  by toho大森
'*              : 2004/07/29 Rev 4.7.29 店舗、大分類の選択件数チェック削除 by　山村
'*              : 2004/09/13 Rev 4.9.13 WKを使用しレスポンス改善及びDLL内での負荷軽減 by　山村
'*              : 2005/01/19 Rev 5.1.19 SQLを変更し、レスポンス改善 by　山村
'*              : 2006/09/27 Ver 6.9.27 検索条件追加 ActiveReport2.0化 FC対応 by T.Yoshimura
'*              : 2009/03/04 Ver 9.3.4  イートアンド対応 by 北原
'*              : 2010/04/07 Rev 10.4.7 FCｼﾞｰ機能追加、SVR対応、帳票SVF化　by 田中
'*              : 2010/12/21 Rev 10.12.21 仕入先別、店舗/仕入先別出力を追加　by 神田
'*              : 2012/12/25 Rev 12.12.25 帳票のポップアップ機能追加　by 渡邉
'*              : 2017/03/08 No.16_096 食材別仕入表（店舗単位）プレビュー時のDBエラー対応(s-585) by 藤本
'*              : 2018/09/18 Rev 12.12.20 No.18_037 レスポンス改善(s-867)　by 松尾み
'*              : Rev 21.12.3  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No32 by 吉村
'*              : Rev 22.1.6 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 横尾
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
-->
</script>
<title>食材別仕入表(店舗単位)</title>
</head>

<%

	SESSION("PROCID") = "GSR090"
	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	'セッションチェック
	if not cfSessionChk then exit sub
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	Dim xRows1
	Dim xCols2
	if CInt(SESSION("WK_COMTYPE")) = CInt(CON_HONBU) then
		xRows1 = "322px"
		xCols2 = "725px"
	else
		xRows1 = "273px"
		xCols2 = "559px"
	end if
%>
<frameset rows="<% =xRows1 %>,*" frameborder="yes" border="1" framespacing="0" cols="*">
	<frameset cols="*,<% =xCols2 %>,100px" frameborder="yes" border="1" framespacing="1" rows="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="0px">
		<!--コマンドボタン部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
	</frameset>
	<!--明細部分のファイル指定(下)-->
	<frame name="fraMeisai" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
</frameset>
	
<!--フレームが使用できないブラウザでの処理-->
<noframes>
	<body>
		<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</p>
	</body>
</noframes>
</html>
	<%
end sub
%>

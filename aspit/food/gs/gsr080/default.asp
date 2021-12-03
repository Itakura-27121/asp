<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.12.3 -->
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
'*  更新履歴    : 2001/03/23 Ver 001 ?A???d001?A?・?e  by ?c??
'*              : 2001/04/17 Ver 002 METAA，T?I?E?u?I?X?@by ?N?c
'*              : 2002/04/24 Rev 1.2.1 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*              : 2003/10/02 Rev 3.10.24 部門別対応  by やまむら
'*              : 2006/06/30 Ver 6.6.30 自社仕入先CDを選択できるように変更
'*              :                       WZ_操作監視履歴への出力追加 by T.Yoshimura
'*              : 2006/09/19 Ver 6.9.19 金額表示区分追加 ActiveReport2.0化  by T.Yoshimura
'*              : 2009/03/02 Ver 9.3.2 100店舗超え対応 閉店店舗非表示対応  by大庭
'*              : 2010/03/24 Ver 10.3.24 SVF帳票対応  by樋野
'*              : 2012/12/20 Rev 12.12.20 帳票のポップアップ機能追加　by 渡邉
'*              : 2018/09/18 Rev 12.12.20 No.18_037 レスポンス改善(s-867)　by 松尾み
'*              : Rev 21.12.3  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No32 by 吉村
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
<title>仕入先別順位表</title>
</head>

<%
	SESSION("PROCID") = "GSR080"
	
	'メイン
	Call asMain
%>

<%
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
%>
<%If CInt(SESSION("wk_ComType")) = CInt(CON_TENPO) Then%>
<frameset rows="131px,*" frameborder="yes" border="1" framespacing="1" cols="*">
<%Else%>
<frameset rows="260px,*" frameborder="yes" border="1" framespacing="1" cols="*">
<%End If%>
	<frameset cols="*,520px,100px" frameborder="yes" border="1" framespacing="1" rows="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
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
End Sub
%>

<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.1.5 -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2001/01/23 Ver 001 版数を001とする  by山本
'*              : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*              : 2002/04/09 Ver 003 日付指定追加　by 宮城
'*              : 2002/10/07 Ver 004 CSVダウンロード追加　by 宮城
'*              : 2003/05/01 Rev 3.5.1 CSVダウンロード順位(order by)追加　by 山村
'*              : 2003/05/02 Rev 3.5.2 ｶﾚﾝﾀﾞ設定方法変更による修正　by 山村
'*              : 2003/05/02 Rev 3.12.16 初期表示をしないように変更、2重押し防止　by 山村
'*              : 2004/02/13 Ver 4.2.13 操作監視履歴作成処理追加  by toho大森
'*              : 2004/03/10 Ver 4.3.10 操作監視履歴に検索完了時間を更新するように変更  by 山村
'*              : 2005/04/01 Ver 5.4.1 営業所設定があり店舗が設定されていない場合のバグ修正  by 山村
'*              : 2005/09/22 Ver 5.9.22 配送ﾊﾟﾀｰﾝ対応  by 山村
'*              : 2005/10/04 Ver 5.10.4 基本配送ﾊﾟﾀｰﾝが設定されていない場合のバグ修正  by 山村
'*              : 2006/12/07 Ver 6.12.7 納品日ﾁｪｯｸ部バグ修正  by 山村
'*              : 2009/02/20 Rev 9.2.20 ｽﾄｱﾄﾞより移植　ﾚｽﾎﾟﾝｽ改善 by 大庭
'*              : 2009/06/16 Ver 9.6.16 納品日検索時も締め日付が出てくるバグ修正　by　東嶋
'*              : 2010/03/17 Ver 016 SVF化 by 鈴木
'*              : 2011/12/13 Rev 11.12.13 企業名に"&"があった場合のｴﾗｰ対応 by 土井
'*              : Rev 12.6.13 【案件No.369】[IBK] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*              : Rev 12.9.12 【案件No.12_016】発注コメント機能追加対応 by tamura
'*              : Rev 22.1.5   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script language="javascript">
<!--
	history.forward(); 
-->
</script>

<title>受注照会(企業)</title>

</head>

<%
	SESSION("PROCID") = "GJF010"
	'メイン
	Call asMain
	
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))	
	
%>
<frameset rows="125px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,420px,130px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
		<!--検索部分のファイル指定(上右)-->
		<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight=5px marginwidth=5px>
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp" marginheight=5px marginwidth=5px>
	</frameset>
	<!--明細部分のファイル指定(下)-->
	<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px>
</frameset>
	
<!--フレームが使用できないブラウザでの処理-->
<noframes>
<body>
<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
</body>
</noframes>
</html>
<%
End Sub
%>

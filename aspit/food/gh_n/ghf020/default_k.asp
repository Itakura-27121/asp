<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="common/UserActionLog.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : メイン
'*  備考        :
'*  更新履歴    : 2001/03/26 Ver 001 版数を001とする  by 志藤
'*              : 2003/09/04 Ver 3.9.4 部門名を表示  by 山村
'*              : 2003/12/12 Ver 3.12.16レスポンス改善(全面改訂)  by 山村
'*              : 2004/01/26 Ver 4.1.26 新旧仕入先が設定されている食材を納品日指定するとエラーになるバグ修正  by 山村
'*              : 2004/02/13 Ver 4.2.13 操作監視履歴作成処理追加  by toho大森
'*              : 2004/03/11 Ver 4.3.10 操作監視履歴に検索完了時間を更新するように変更  by 山村
'*              : 2004/08/03 Ver 4.8.3 締時間チェック追加(締時間過ぎた後に検索した場合)  by 山村
'*              : 2004/08/19 Ver 4.8.19 仕入先優先順位を設定した場合のバグ修正  by 山村
'*              : 2004/08/26 Ver 4.8.26 頁切替ボタンをレイヤ化  by 山村
'*              : 2005/03/04 Ver 5.3.4 配送部門対応 by 山村
'*              : 2005/05/17 Ver 5.5.17 科目指定対応 by 山村
'*              : 2005/07/15 Ver 5.8.19 配送パターン対応,項目表示順の制御 by 山村
'*              : 2005/10/17 Ver 5.10.17 発注金額バグ修正(発注済がある場合) by 山村
'*              : 2006/02/10 Rev 6.2.13 検索条件に食材名検索を追加 by 安倍
'*              : 2006/04/11 Ver 6.4.11 改ページ時の発注金額バグ修正(発注済がある場合) by 山村
'*              : 2007/05/30 Ver 7.5.30 発注入力摘要文言追加対応  by 飯塚
'*              : 2007/08/06 Rev 7.8.6 発注済検索機能変更対応 by 安倍
'*              : Rev 11.3.25 iPhone/iPad対応 by 鈴木
'*              : Rev 11.10.4 複数部門入力対応(仕入先発注) by 田坂
'*              : Rev 11.11.9 ﾏﾙﾁ端末対応 by 神田
'*              : Rev 11.11.14 複数部門入力対応(仕入先発注) 発注量追加 by 田坂
'*              : Rev 12.6.12 発注ログ出力 by 鈴木
'*              : 
'*              : ghから移植
'*              : Rev 13.2.25 適正在庫自動発注対応  by tamura
'*              : Rev 13.5.7  適正在庫自動発注バグ修正(適正在庫数判断)  by tamura
'************************************************************************
%>
<!-- Revision 13.5.7 -->
<%
	SESSION("PROCID") = "GHF02K"
	
	'メイン
	Call asMain
%>

<%
Sub asMain()
	Dim xQueryKensaku
	Dim xQueryCommand
	
	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'画面起動ログ出力
	Call asPutUserActionLog_Start_k(Request("hidTenpoCd"), Request("hidBumonCd"), Request("hidBumonInputKbn"), Request("hidKamoku"), Request("hidHacchuDay"), Request("hidShiireCd"), Request("hidNouhinDay"))
	
	'クエリ文字列作成 (検索部)
	xQueryKensaku = ""
	xQueryKensaku = xQueryKensaku & "hidDispPhase=1"
	xQueryKensaku = xQueryKensaku & "&hidKamoku="          & Request("hidKamoku")
	xQueryKensaku = xQueryKensaku & "&hidTenpoCd="         & Request("hidTenpoCd")
	xQueryKensaku = xQueryKensaku & "&hidHacchuDay="       & Request("hidHacchuDay")
	xQueryKensaku = xQueryKensaku & "&hidBumonCd="         & Request("hidBumonCd")
	xQueryKensaku = xQueryKensaku & "&hidHBunruiCd="       & Request("hidHBunruiCd")
	xQueryKensaku = xQueryKensaku & "&hidTenpoHonbuFlg="   & Request("hidTenpoHonbuFlg")
	xQueryKensaku = xQueryKensaku & "&hidShiireCd="        & Request("hidShiireCd")
	xQueryKensaku = xQueryKensaku & "&hidNouhinDay="       & Request("hidNouhinDay")
	xQueryKensaku = xQueryKensaku & "&hidWkTime="          & Request("hidWkTime")
	xQueryKensaku = xQueryKensaku & "&hidHJyokyoWkTime="   & Request("hidWkTime")
	xQueryKensaku = xQueryKensaku & "&hidJissaiHacchuDay=" & Request("hidJissaiHacchuDay")
	xQueryKensaku = xQueryKensaku & "&hidZensyuRiyou="     & Request("hidZensyuRiyou")
	xQueryKensaku = xQueryKensaku & "&hidSyokiHyoji="      & Request("hidSyokiHyoji")
	xQueryKensaku = xQueryKensaku & "&hidMenuHyoji="       & Request("hidMenuHyoji")
	xQueryKensaku = xQueryKensaku & "&hidIchiranTime="     & Request("hidIchiranTime")
	xQueryKensaku = xQueryKensaku & "&hidNouhinKbn="       & Request("hidNouhinKbn")
	xQueryKensaku = xQueryKensaku & "&hidHaisoPtn="        & Request("hidHaisoPtn")
	xQueryKensaku = xQueryKensaku & "&hidFlgGhf010="       & Request("hidFlgGhf010")
	
	'クエリ文字列作成 (コマンド部)
	xQueryCommand = ""
	xQueryCommand = xQueryCommand & "hidDispPhase=1"
	xQueryCommand = xQueryCommand & "&hidSyokiHyoji=" & Request("hidSyokiHyoji")
	
	'ﾀﾌﾞﾚｯﾄの場合 ⇒ 専用検索画面へ遷移
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		Response.Redirect("kensaku_ipad.asp?" & xQueryKensaku)
		Exit Sub
	End If
	
	'ｽﾏｰﾄﾌｫﾝの場合 ⇒ 専用検索画面へ遷移
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		Response.Redirect("kensaku_iphone.asp?" & xQueryKensaku)
		Exit Sub
	End If
	
	'PC版のみ複数部門入力対応(仕入先発注)
	xQueryKensaku = xQueryKensaku & "&hidBumonInputKbn=" & Request("hidBumonInputKbn")
	
	'自動発注区分取得
	Dim xSql 
	Dim xAutoKbn
	
	xAutoKbn = 0
	
	xSql = ""
	xSql = xSql & "SELECT 自動発注区分"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = " & Session("wk_ComCD")
	xSql = xSql & "   AND 店舗CD = " & Request("hidTenpoCd")
	Select Case cfGetSearchData(xSql, xAutoKbn, true)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "default.asp:" & err.Description & "【SQL】" & xSql, "Error", "ghf020")
			Call asHTMLError_PC(99)
			Exit Sub
		Case SQL_DATA_NONE
		Case Else
			If CInt(xAutoKbn) = 0 Then
				xAutoKbn=0
			Else
				xAutoKbn=1
			End If
	End Select
	'自動発注区分セット
	xQueryCommand = xQueryCommand & "&hidAutokbn=" & xAutoKbn
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>発注入力(仕入先指定)</title>
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
</head>

<frameset rows="190px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,375px,100px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp?hidDispPhase=1" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraKensaku" scrolling="no" src="kensaku.asp?<%=xQueryKensaku%>" marginheight="3px" marginwidth="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no"  src="command.asp?<%=xQueryCommand%>" marginheight="5px" marginwidth="5px">
	</frameset>
	<!--明細部分のファイル指定(下)-->
	<frame name="fraMeisai" scrolling="no" src="../null.asp" marginheight="3px" marginwidth="5px">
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

<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="common/html.asp"-->
<!--#INCLUDE FILE="common/UserActionLog.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 画面を表示
'*  備考        :
'*  更新履歴    : 2001/01/12 Ver 001     版数を001とする  by 志藤
'*              : 2002/04/01 Ver 2.5.1   自動発注対応  by 志藤
'*              : 2002/04/10 Ver 2.5.2   表示件数追加&高速化  by 宮城
'*              : 2002/04/24 Ver 2.6.2   仕入先優先順位考慮  by 宮城
'*              : 2002/05/07 Ver 2.7.2   業者食材マスタの存在チェック追加  by 宮城
'*              : 2002/05/21 Ver 2.7.3   発注分類マスタにデータ無し時のバグ修正  by 宮城
'*              : 2002/05/21 Ver 2.7.4   配送部門時の更新時バグ修正・自動発注区分による表示項目の変更  by 宮城
'*              : 2002/07/02 Ver 2.8.4   締時間をまたぐ入力チェック変更(同タイム不可に)  by 宮城
'*              : 2002/07/10 Ver 2.8.5   更新時のバグ修正	  by 宮城
'*              : 2002/07/16 Ver 2.9.5   食材別発注入力レスポンス改善 by 山村
'*              : 2002/08/26 Ver 2.10.5  ???
'*              : 2002/09/11 Ver 2.10.6  新仕入先開始日の判断修正(食材別以外) by 宮城
'*              : 2002/09/11 Ver 2.10.7  新仕入先開始日の判断修正(食材別) by 山村
'*              : 2002/09/11 Ver 2.11.8  納品日の判断修正(食材別) by 山村
'*              : 2003/04/23 Ver 2.11.9  納品日の判断修正(食材別) by 山村
'*              : 2003/05/15 Ver 3.5.15  半製品の発注を可能にする by 山村
'*              : 2003/06/24 Ver 3.6.24  ﾒﾆｭｰ表示ｵﾌﾟｼｮﾝ追加 by 藤田
'*              : 2003/09/03 Ver 3.9.3   前回実績取得方法修正 by 山村
'*              : 2003/09/04 Ver 3.9.4   部門名を表示  by 山村
'*              : 2003/12/12 Ver 3.12.16 レスポンス改善(全面改訂)  by 山村
'*              : 2004/01/26 Ver 4.1.26  新旧仕入先が設定されている食材を納品日指定するとエラーになるバグ修正  by 山村
'*              : 2004/02/13 Ver 4.2.13  操作監視履歴作成処理追加  by toho大森
'*              : 2004/03/10 Ver 4.3.10  操作監視履歴に検索完了時間を更新するように変更  by 山村
'*              : 2004/08/03 Ver 4.8.3   締時間チェック追加(締時間過ぎた後に検索した場合)  by 山村
'*              : 2004/08/19 Ver 4.8.19  仕入先優先順位を設定した場合のバグ修正  by 山村
'*              : 2004/08/26 Ver 4.8.26  頁切替ボタンをレイヤ化  by 山村
'*              : 2004/08/26 Ver 4.8.26  頁切替ボタンをレイヤ化  by 山村
'*              : 2005/03/04 Ver 5.3.4   配送部門対応 by 山村
'*              : 2005/05/17 Ver 5.5.17  科目指定対応 by 山村
'*              : 2005/07/15 Ver 5.8.19  配送パターン対応,項目表示順の制御 by 山村
'*              : 2005/10/17 Ver 5.10.17 発注金額バグ修正(発注済がある場合) by 山村
'*              : 2006/02/10 Rev 6.2.13  検索条件に食材名検索を追加 by 安倍
'*              : 2006/04/11 Ver 6.4.11  改ページ時の発注金額バグ修正(発注済がある場合) by 山村
'*              : 2007/05/17 Ver 7.5.17  締済みのﾁｪｯｸを追加  by 山村
'*              : 2007/05/30 Ver 7.5.30  発注入力摘要文言追加対応  by 飯塚
'*              : 2007/08/06 Rev 7.8.6   発注済検索機能変更対応 by 安倍
'*              : 2008/05/22 Rev 8.5.22  取引終了日の過ぎている仕入先を表示しないよう修正 by 姫原
'*              : Rev 11.3.25 iPhone/iPad対応 by 鈴木
'*              : Rev 11.10.4 複数部門入力対応(仕入先発注) by 田坂
'*              : Rev 11.11.9 ﾏﾙﾁ端末対応 by 神田
'*              : Rev 11.11.14 複数部門入力対応(仕入先発注) 発注量追加 by 田坂
'*              : Rev 12.1.31 食材の取扱終了日が正しく判別されないバグ修正 by 鈴木
'*              : Rev 12.6.7 PC以外の仕入先別発注入力で発注数が増えるバグを修正 by 田坂
'*              : Rev 12.6.12 発注ログ出力 by 鈴木
'*              : Rev 12.12.20 食材ｶﾅ名検索対応  by 吉村
'*              : 
'*              : ghから移植
'*              : Rev 13.2.25 適正在庫自動発注対応  by tamura
'*              : Rev 13.5.7  適正在庫自動発注バグ修正(適正在庫数判断)  by tamura
'************************************************************************
%>
<!-- Revision 13.5.7 -->
<%
	Dim apstrTenpoCd
	Dim apstrHacchuDay
	Dim apstrBumonCd
	Dim apstrHBunruiCd
	Dim apstrZensyuRiyou
	Dim apstrSyokiHyoji
	Dim apstrMenuHyoji
	Dim apstrTenpoHonbuFlg
	Dim agstrWkTime				'ワークファイル登録用作成日時
	Dim apstrDispBaseDay		'表示基点日
	Dim apstrKamokuCd
	Dim apstrBumonInputKbn		'部門別入力区分(0:しない 1:する)
	
	SESSION("PROCID") = "GHF020"
	
	'メイン
	Call asMain
%>

<%
Sub asMain()
	Dim xTemp
	
	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'引継値取得
	apstrTenpoCd		= Request("hidTenpoCd")
	apstrHacchuDay		= Request("hidHacchuDay")
	apstrBumonCd		= Request("hidBumonCd")
	apstrHBunruiCd		= Request("hidHBunruiCd")
	apstrTenpoHonbuFlg	= Request("hidTenpoHonbuFlg")
	apstrZensyuRiyou    = Request("hidZensyuRiyou")
	apstrSyokiHyoji     = Request("hidSyokiHyoji")
	apstrMenuHyoji      = Request("hidMenuHyoji")
	agstrWkTime			= Request("hidWkTime")	'ワークファイル登録用作成日時
	apstrDispBaseDay    = Request("hidBaseDay")	'表示基点日
	apstrKamokuCd       = Request("hidKamoku")
	apstrBumonInputKbn  = Request("hidBumonInputKbn")
	
	'前画面で選択チェックボックスがひとつでも入っているかチェック
	xStr = ""
	xStr = xStr & "SELECT 選択"
	xStr = xStr & "  FROM WH_発注状況一覧"
	xStr = xStr & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xStr = xStr & "   AND 作成日時 = '" & agstrWkTime & "'"
	xStr = xStr & "   AND 発注日 = '" & apstrHacchuDay & "'"
	xStr = xStr & "   AND 選択 = 1"
	'SQL実行
	Select Case cfGetSearchData(xStr, xTemp, True)
	Case SQL_DATA_NONE
		Call asHTMLDataNone()	
	Case SQL_NG
		Call asHTMLError()
	Case Else
		Call asHTMLDefault()
	End Select

End Sub
%>


<%
Sub asHTMLDataNone()
'************************************************************************
'*  関数名　　: Sub asHTMLDataNone() 
'*  版数　　　: 001
'*  機能概要　: 仕入先未選択時のHTML文作成
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴　: 2011/03/25 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xMsg
	xMsg = "仕入先を選択してください"
	
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'ｽﾏｰﾄﾌｫﾝ
		Call asHTMLDefaultError_iPhone(xMsg, 0)
		Exit Sub
	End If
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾀﾌﾞﾚｯﾄ
		Call asHTMLDefaultError_iPad(xMsg, 0)
		Exit Sub
	End If
	'PC
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
-->
</script>
</head>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center">
	<td nowrap align="center">
		<center>
			<font color="red" size="4"><strong>仕入先を選択してください<p></strong></font>
			<input type="button" value="発注状況一覧に戻る" style="height:25px; width:130px;" onclick="document.frmHacchujokyo.submit();">
		</center>
	</td>
</tr>
</table>
<!--発注状況一覧に戻る-->
<form action="../ghf100/default.asp" method="POST" name="frmHacchujokyo" target="_top">
	<input type="hidden" name="hidHacchuDay"     value="<%= apstrHacchuDay%>">
	<input type="hidden" name="hidTenpoCd"       value="<%= apstrTenpoCd%>">
	<input type="hidden" name="hidBumonCd"       value="<%= apstrBumonCd%>">
	<input type="hidden" name="hidHBunruiCd"     value="<%= apstrHBunruiCd%>">
	<input type="hidden" name="hidTenpoHonbuFlg" value="<%= apstrTenpoHonbuFlg%>">
	<input type="hidden" name="hidZensyuRiyou"   value="<%= apstrZensyuRiyou%>">
	<input type="hidden" name="hidSyokiHyoji"    value="<%= apstrSyokiHyoji%>">
	<input type="hidden" name="hidMenuHyoji"     value="<%= apstrMenuHyoji%>">
	<input type="hidden" name="hidWkTime"        value="<%= agstrWkTime%>">
	<input type="hidden" name="hidBaseDay"       value="<%= apstrDispBaseDay%>">
	<input type="hidden" name="hidPhase"         value="3">
	<input type="hidden" name="hidKamoku"        value="<%= apstrKamokuCd%>">
	<input type="hidden" name="hidBumonInputKbn" value="<%= apstrBumonInputKbn%>">
</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asHTMLError()
'************************************************************************
'*  関数名      : Sub asHTMLError() 
'*  機能概要    : エラー時のHTML文作成
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 11.3.25 新規作成 by 鈴木
'************************************************************************
	Dim xMsg
	
	'ｽﾏｰﾄﾌｫﾝの場合 ⇒ 専用エラー画面を表示
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		Call asHTMLDefaultError_iPhone(xMsg, 0)
		Exit Sub
	End If
	
	'ﾀﾌﾞﾚｯﾄの場合 ⇒ 専用エラー画面を表示
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		Call asHTMLDefaultError_iPad(xMsg, 0)
		Exit Sub
	End If
	
	Call asHTMLError_PC(99)
	
End Sub
%>


<%
Sub asHTMLDefault()
'************************************************************************
'*  関数名      : Sub asHTMLDefault() 
'*  機能概要    : 通常表示時のHTML文作成
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 11.3.25 新規作成 by 鈴木
'*              : Rev 11.10.4 複数部門入力対応(仕入先発注) by 田坂
'*				: Rev 12.6.12 発注ログ出力 by 鈴木
'*              : Rev 13.2.25 適正在庫自動発注対応  by tamura
'************************************************************************
	Dim xQueryKensaku
	Dim xQueryCommand
	
	'画面起動ログ出力
	Call asPutUserActionLog_Start(apstrTenpoCd, apstrBumonCd, apstrBumonInputKbn, apstrKamokuCd, apstrHacchuDay)
	
	'クエリ文字列作成 (検索部)
	xQueryKensaku = ""
	xQueryKensaku = xQueryKensaku & "hidDispPhase=0"
	xQueryKensaku = xQueryKensaku & "&hidKamoku="        & apstrKamokuCd
	xQueryKensaku = xQueryKensaku & "&hidTenpoCd="       & apstrTenpoCd
	xQueryKensaku = xQueryKensaku & "&hidBaseDay="       & apstrDispBaseDay
	xQueryKensaku = xQueryKensaku & "&hidHacchuDay="     & apstrHacchuDay
	xQueryKensaku = xQueryKensaku & "&hidBumonCd="       & apstrBumonCd
	xQueryKensaku = xQueryKensaku & "&hidHBunruiCd="     & apstrHBunruiCd
	xQueryKensaku = xQueryKensaku & "&hidTenpoHonbuFlg=" & apstrTenpoHonbuFlg
	xQueryKensaku = xQueryKensaku & "&hidWkTime="        & agstrWkTime
	xQueryKensaku = xQueryKensaku & "&hidHJyokyoWkTime=" & agstrWkTime
	xQueryKensaku = xQueryKensaku & "&hidZensyuRiyou="   & apstrZensyuRiyou
	xQueryKensaku = xQueryKensaku & "&hidSyokiHyoji="    & apstrSyokiHyoji
	xQueryKensaku = xQueryKensaku & "&hidMenuHyoji="     & apstrMenuHyoji
	xQueryKensaku = xQueryKensaku & "&hidIchiranTime="   & Request("hidIchiranTime")
	xQueryKensaku = xQueryKensaku & "&hidFlgGhf010="     & Request("hidFlgGhf010")
	
	'クエリ文字列作成 (コマンド部)
	xQueryCommand = ""
	xQueryCommand = xQueryCommand & "hidDispPhase=0"
	xQueryCommand = xQueryCommand & "&hidSyokiHyoji=" & apstrSyokiHyoji
	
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
	xQueryKensaku = xQueryKensaku & "&hidBumonInputKbn=" & apstrBumonInputKbn

	'自動発注区分取得
	Dim xSql 
	Dim xAutoKbn
	
	xAutoKbn = 0
	
	xSql = ""
	xSql = xSql & "SELECT 自動発注区分"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = " & Session("wk_ComCD")
	xSql = xSql & "   AND 店舗CD = " & apstrTenpoCd
	Select Case cfGetSearchData(xSql, xAutoKbn, true)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "default.asp:" & err.Description & "【SQL】" & xSql, "Error", "ghf020")
			call asHTMLError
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
<title>発注入力</title>
</head>
<frameset rows="190px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,375px,100px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp?hidDispPhase=0" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraKensaku" scrolling="no" src="kensaku.asp?<%= xQueryKensaku%>" marginheight="3px" marginwidth="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp?<%= xQueryCommand%>" marginheight="5px" marginwidth="5px">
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

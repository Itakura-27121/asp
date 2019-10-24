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
'*  機能概要    : メイン
'*  備考        :
'*  更新履歴    : 2001/03/26 Ver 001 版数を001とする  by 志藤
'*              : 2003/09/04 Ver 3.9.4 部門名を表示  by 山村
'*              : 2003/12/12 Ver 3.12.16レスポンス改善(全面改訂)  by 山村
'*              : 2004/01/26 Ver 4.1.26 新旧仕入先が設定されている食材を納品日指定するとエラーになるバグ修正  by 山村
'*              : 2004/02/13 Ver 4.2.13 操作監視履歴作成処理追加  by toho大森
'*              : 2004/03/11 Ver 4.3.10 操作監視履歴に検索完了時間を更新するように変更  by 山村
'*              : 2004/03/18 Ver 4.3.18 当日納品ありで当日締時間未設定時のバグ修正  by 山村
'*              : 2004/08/03 Ver 4.8.3 締時間チェック追加(締時間過ぎた後に検索した場合)  by 山村
'*              : 2004/08/19 Ver 4.8.19 仕入先優先順位を設定した場合のバグ修正  by 山村
'*              : 2004/08/26 Ver 4.8.26 頁切替ボタンをレイヤ化  by 山村
'*              : 2005/05/17 Ver 5.5.17 科目指定対応 by 山村
'*              : 2005/07/15 Ver 5.8.19 配送パターン対応,項目表示順の制御 by 山村
'*              : 2005/10/17 Ver 5.10.17 発注金額バグ修正(発注済がある場合) by 山村
'*              : 2006/02/10 Rev 6.2.13 検索条件に食材名検索を追加 by 安倍
'*              : 2006/04/11 Ver 6.4.11 改ページ時の発注金額バグ修正(発注済がある場合) by 山村
'*              : 2007/06/01 Ver 7.5.30 発注入力摘要文言追加対応/ログの出力追加  by 飯塚
'*              : 2007/08/06 Rev 7.8.6 発注済検索機能変更対応 by 安倍
'*              : 2010/09/01 Rev 10.9.1 ユーザ単位での保存機能対応 by 山村
'*              : Rev 11.3.25 iPhone/iPad対応 by 鈴木
'*              : Rev 11.11.9 ﾏﾙﾁ端末対応 by 神田
'*              : Rev 12.6.12 発注ログ出力 by 鈴木
'*              : Rev 13.2.8 検索データ無し時にワークが作り変えられるバグ修正 by 鈴木
'*              : 
'*              : ghから移植
'*              : Rev 13.2.25 適正在庫自動発注対応  by tamura
'*              : Rev 13.5.7  適正在庫自動発注バグ修正(適正在庫数判断)  by tamura
'************************************************************************
%>
<!-- Revision 13.5.7 -->
<%
	SESSION("PROCID") = "GHF02N"
	
	'メイン
	Call asMain
%>

<%
Sub asMain()
	Dim xSql
	Dim apstrTenpoCd
	Dim apstrHacchuDay
	Dim apstrBumonCd
	Dim apstrHBunruiCd
	Dim apstrTenpoHonbuFlg
	Dim apstrZensyuRiyou
	Dim apstrMenuHyoji
	Dim agstrWkTime				'ワークファイル登録用作成日時
	Dim apstrTime
	Dim apstrTempTbl()
	Dim apstrSyokiHyoji
	Dim xTemp
	Dim apstrKamokuCd
	Dim xQueryKensaku
	Dim xQueryCommand
	
	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	If Session("Wk_ComType") = "3" Then
		Call csCheckUseFunction("GHF010")
	Else
		Call csCheckUseFunction("ghf020/default_n.asp")
	End If

	
	If Request("hidTenpoCd") = "" then
		'店舗起動の時のみ直接プログラム起動可能
		xSql = ""
		xSql = xSql & "SELECT IsNull(H_発注方法管理F_USER.規定部門CD, H_発注方法管理F.規定部門CD)"
		xSql = xSql & "     , IsNull(H_発注方法管理F_USER.規定発注分類, H_発注方法管理F.規定発注分類)"
		xSql = xSql & "     , M_店舗.店舗CD"
		xSql = xSql & "     , IsNull(H_発注方法管理F_USER.規定発注区分, H_発注方法管理F.規定発注区分)"
		xSql = xSql & "     , M_店舗.店舗区分"
		xSql = xSql & "     , IsNull(H_発注方法管理F_USER.既定発注分類種別, H_発注方法管理F.既定発注分類種別)"
		xSql = xSql & "     , IsNull(H_発注方法管理F_USER.ﾒﾆｭｰ表示, H_発注方法管理F.ﾒﾆｭｰ表示)"
		xSql = xSql & "     , IsNull(H_発注方法管理F_USER.初期表示, H_発注方法管理F.初期表示)"	
		xSql = xSql & "  FROM M_店舗"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       H_発注方法管理F" 
		xSql = xSql & "    ON M_店舗.店舗CD = H_発注方法管理F.店舗CD"
		xSql = xSql & "   AND M_店舗.企業CD = H_発注方法管理F.企業CD "
		xSql = xSql & "   AND H_発注方法管理F.設定ﾕｰｻﾞID = ''"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       H_発注方法管理F H_発注方法管理F_USER" 
		xSql = xSql & "    ON M_店舗.店舗CD = H_発注方法管理F_USER.店舗CD"
		xSql = xSql & "   AND M_店舗.企業CD = H_発注方法管理F_USER.企業CD "
		xSql = xSql & "   AND H_発注方法管理F_USER.設定ﾕｰｻﾞID = '" & Session("LogonID") & "'"
		xSql = xSql & " WHERE M_店舗.企業CD = " & Session("wk_ComCD")
		xSql = xSql & "   AND M_店舗.店舗CD = " & Session("wk_BrcCD")
		xSql = xSql & "   AND (M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2)"
		Select Case cfMkArraySearchData(xSql, xTemp, apstrTempTbl, True)
			Case SQL_DATA_NONE,SQL_NG	'本部起動なのでエラー(ありえないけど)
				Call csOutputLogTxt(err.number, "asMain(default_n.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf020")
				Call asHTMLError()
				Exit Sub
				
			Case SQL_SUCCESS
				apstrTenpoCd = apstrTempTbl(2,0)
				apstrTenpoHonbuFlg = apstrTempTbl(4,0)
				if isnull(apstrTempTbl(0,0)) = true then
					apstrBumonCd = 0
				else
					apstrBumonCd = apstrTempTbl(0,0)
				end if
				if isnull(apstrTempTbl(1,0)) = true then
					apstrHBunruiCd = 0
				else
					if cstr(apstrTempTbl(5,0)) = "1" then
						apstrHBunruiCd = "G" & apstrTempTbl(1,0)
					else
						apstrHBunruiCd = apstrTempTbl(1,0)
					end if
				end if
				if isnull(apstrTempTbl(3,0)) = true then
					apstrZensyuRiyou = 0
				else
					apstrZensyuRiyou = apstrTempTbl(3,0)
				end if
				if isnull(apstrTempTbl(6,0)) = true then
					apstrMenuHyoji = 0
				else
					apstrMenuHyoji = apstrTempTbl(6,0)
				end if
				if isnull(apstrTempTbl(7,0)) = true then
					apstrSyokiHyoji = 1
				else
					if apstrHBunruiCd<>"0" then
						apstrSyokiHyoji = apstrTempTbl(7,0)
					else
						apstrSyokiHyoji = 1
					end if
				end if
				agstrWkTime = cfSetDatetime
				'M_ｺﾝﾄﾛｰﾙからデータ取得
				xSql = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
				Select Case cfGetSearchData(xSql, xTemp, True)
					Case SQL_DATA_NONE,SQL_NG
						Call csOutputLogTxt(err.number, "asMain(default_n.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf020")
						Call asHTMLError()
						Exit Sub
				End Select
				'発注日設定
				apstrTime = cfSetDatetime()
				if cstr(xTemp) > cstr(mid(apstrTime,12,5)) then
					'システム日付－1
					apstrHacchuDay = left(dateadd("d",-1,apstrTime),10)
				else
					'システム日付
					apstrHacchuDay = left(apstrTime,10)
				end if
		End Select
	Else
		apstrTenpoCd		= Request("hidTenpoCd")
		apstrHacchuDay		= Request("hidHacchuDay")
		apstrBumonCd		= Request("hidBumonCd")
		apstrHBunruiCd		= Request("hidHBunruiCd")
		apstrTenpoHonbuFlg	= Request("hidTenpoHonbuFlg")
		apstrZensyuRiyou	= Request("hidZensyuRiyou")
		apstrMenuHyoji  	= Request("hidMenuHyoji")
		agstrWkTime			= Request("hidWkTime")
		apstrSyokiHyoji     = Request("hidSyokiHyoji")
		apstrKamokuCd       = Request("hidKamoku")
	End If
	
	'部門選択チェック
	xSql = ""
	If CInt(apstrBumonCd) = 0 Then
		xSql = xSql & "SELECT 部門名称"
		xSql = xSql & "  FROM M_部門"
		xSql = xSql & " WHERE 企業CD = " & Session("wk_ComCD")
		xSql = xSql & "   AND 店舗CD = " & apstrTenpoCd 
		xSql = xSql & "   AND IsNull(M_部門.終了日付,'9999/99/99') >='" & format(now,"yyyy/mm/dd") & "'"
		If cfGetSearchData(xSql, xTemp, True) = SQL_SUCCESS Then
			'部門が存在する場合
			Response.Redirect("../ghf010/default.asp?pPop=1")
		End If
	Else
		xSql = xSql & "SELECT 部門名称"
		xSql = xSql & "  FROM M_部門"
		xSql = xSql & " WHERE 企業CD = " & Session("wk_ComCD")
		xSql = xSql & "   AND 店舗CD = " & apstrTenpoCd
		xSql = xSql & "   AND 部門CD = " & apstrBumonCd 
		xSql = xSql & "   AND IsNull(M_部門.終了日付,'9999/99/99') >='" & format(now,"yyyy/mm/dd") & "'"
		If cfGetSearchData(xSql, xTemp, True) <> SQL_SUCCESS Then
			'部門が存在しない場合
			Response.Redirect("../ghf010/default.asp?pPop=1")
		End If
	End If
	
	'画面起動ログ出力
	Call asPutUserActionLog_Start_n(apstrTenpoCd, apstrBumonCd, apstrKamokuCd, apstrHacchuDay)
	
	'クエリ文字列作成 (検索部)
	xQueryKensaku = ""
	xQueryKensaku = xQueryKensaku & "hidDispPhase=2"
	xQueryKensaku = xQueryKensaku & "&hidKamoku="        & apstrKamokuCd
	xQueryKensaku = xQueryKensaku & "&hidSyokiHyoji="    & apstrSyokiHyoji
	xQueryKensaku = xQueryKensaku & "&hidTenpoCd="       & apstrTenpoCd
	xQueryKensaku = xQueryKensaku & "&hidHacchuDay="     & apstrHacchuDay
	xQueryKensaku = xQueryKensaku & "&hidBumonCd="       & apstrBumonCd
	xQueryKensaku = xQueryKensaku & "&hidHBunruiCd="     & apstrHBunruiCd
	xQueryKensaku = xQueryKensaku & "&hidTenpoHonbuFlg=" & apstrTenpoHonbuFlg
	xQueryKensaku = xQueryKensaku & "&hidWkTime="        & agstrWkTime
	xQueryKensaku = xQueryKensaku & "&hidHJyokyoWkTime=" & agstrWkTime
	xQueryKensaku = xQueryKensaku & "&hidZensyuRiyou="   & apstrZensyuRiyou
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
	
	'自動発注区分取得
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
<title>食材別発注入力</title>
</head>
<frameset rows="190px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,375px,100px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp?hidDispPhase=2" marginheight="5px" marginwidth="5px">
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

<%
Sub asHTMLError()
'************************************************************************
'*  関数名　　: Sub asHTMLError() 
'*  版数　　　: 001
'*  機能概要　: エラー時のHTML文作成
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴　: 2011/03/25 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xMsg
	xMsg = afGetErrorMessage_Common(99)

	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'ｽﾏｰﾄﾌｫﾝ
		Call asHTMLDefaultError_iPhone(xMsg, 2)
		Exit Sub
	End If
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾀﾌﾞﾚｯﾄ
		Call asHTMLDefaultError_iPad(xMsg, 2)
		Exit Sub
	End If
	'PC
	Call asHTMLError_PC(99)

End Sub
%>

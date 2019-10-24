<%@ Language=VBScript %>
<%Option Explicit%>
<%Response.Buffer = TRUE%>
<%
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名　  : crw.asp
'*  版数　　　　　: 003
'*  機能概要　　　: 予算実績表(日別)の帳票・グラフ表示
'*  備考　　　　　:
'*  更新履歴　	  : 2001/10/11 Ver 001 版数を001とする  by 中本
'*          　	  : 2009/07/13 Ver 002 FCジー・ザー機能追加 by 鈴木
'*          　	  : 2010/02/02 Ver 003 SVF化 by 鈴木
'************************************************************************
	'■変数宣言
	Dim apstrKigyoCd				'企業CD
	Dim apstrTenpoCd				'店舗CD
	Dim apstrKigyoKbn				'企業区分
	Dim apstrSysDate				'システム日付
	Dim apintError					'ｴﾗｰ処理ｺｰﾄﾞ
	Dim apblnFlgOutputSumKigyo		'企業総合計出力フラグ
	Dim apblnFlgOutputSumTenpo		'店舗総合計出力フラグ
	Dim apblnFlgTenpoNoSelect		'店舗選択無しフラグ
	Dim apblnFlgTenpoMultiSelect	'店舗複数選択フラグ
	'ユーザー入力値
	Dim apintEditFlg				'検索結果表示方法(1:グラフ 2:プレビュー)
	Dim apintSort					'ｿｰﾄ順(1:日順 2:金額順 3:客数順)
	Dim apintRuikei					'表示単位(0:日計 1:累計)
	Dim apintDay					'前年比較方法(0:同日 1:同曜日)
	Dim apintUriage					'売上区分(0:純売上 1:総売上)
	Dim apintYear					'対象年
	Dim apintMonth					'対象月
	Dim apintDayPerPage				'グラフ１ページ表示列数
	'企業マスタ設定値
	Dim apstrKessanM				'決算月
	Dim apstrKessanD				'決算日
	Dim apintNendoFlg				'年度ﾌﾗｸﾞ
	Dim apintGetudoFlg				'月度ﾌﾗｸﾞ
	Dim apstrSyu_Syonichi			'週初日
	Dim apintSyu_Yobi				'週初曜日
	'出力対象期間
	Dim apstrDateF					'対象日FROM
	Dim apstrDateT					'対象日TO
	Dim apstrDateF_Zen				'対象日FROM(前年)
	Dim apstrDateT_Zen				'対象日TO(前年)
	Dim apstrSyuCd					'対象日Fromの週CD
	Dim apstrSyuSyonichi_Cal		'週初日（暦上）
	'ループ処理用変数
	Dim aparrKigyoLoopDataTbl		'企業CDﾙｰﾌﾟの配列
	Dim aparrTenpoCSVLoopDataTbl	'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列
	Dim apstrLoopKigyoCd			'ﾙｰﾌﾟ処理内企業CD
	Dim apstrLoopTenpoCdCSV			'ﾙｰﾌﾟ処理内店舗CDCSV
	Dim apintKigyoCdLoopCnt			'企業CDﾙｰﾌﾟの件数
	
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn(){
	parent.fraCommand.imgPreview.disabled=false;
	parent.fraCommand.imgPreview.src="../images/preview.gif";
	parent.fraCommand.imgGraph.disabled=false;
	parent.fraCommand.imgGraph.src="../images/graph.gif";
}
//-->
</script>

<%	
	
	'主処理
	Call asMain
%>


<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 003
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/11 Ver 001 版数を001とする  by 中本
'*          　: 2009/07/13 Ver 002 FCジー・ザー機能追加 by 鈴木
'*          　: 2010/02/02 Ver 003 SVF化 by 鈴木
'************************************************************************
	Dim xIdx				'ﾙｰﾌﾟｶｳﾝﾀ
	Dim xTempFromDate		'一時保存用変数(対象日From)
	Dim xTempEndDate		'一時保存用変数(対象日To)
	
	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionChk Then Exit Sub
	
'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus = 20
	Call csSetPGSTATUS_H()
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	
	'----------------------------------------------
	'　変数初期化
	'----------------------------------------------
	xTempFromDate = ""
	xTempEndDate  = ""
	apstrSysDate = cfSetDatetime()
	
	
	'----------------------------------------------
	'　セッション値・前画面での入力値を取得
	'----------------------------------------------
	apstrKigyoCd		= Trim(CStr(Session("wk_ComCD")))				'企業CD
	apstrTenpoCd		= Trim(CStr(Session("wk_BrcCD")))				'店舗CD
	apstrKigyoKbn       = Trim(CStr(Session("wk_ComType")))				'企業区分
	apintSort			= CInt(Trim(CStr(Request("hidSort"))))			'ｿｰﾄ順
	apintRuikei			= CInt(Trim(CStr(Request("hidGokei"))))			'表示単位
	apintEditFlg		= CInt(Trim(CStr(Request("hidEditFlg"))))		'検索結果表示方法
	apintYear			= CInt(Trim(CStr(Request("TaisyoYear"))))		'対象年	
	apintMonth			= CInt(Trim(CStr(Request("TaisyoMonth"))))		'対象月
	apintDayPerPage     = CInt(Trim(CStr(Request("selDayPerPage"))))	'1頁表示日数(グラフのみ利用)
	apintUriage         = CInt(Trim(CStr(Request("hidUriage"))))		'売上区分
	apintDay            = CInt(Trim(CStr(Request("hidDay"))))			'前年比較方法

	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	
	'----------------------------------------------
	'　DB接続
	'----------------------------------------------
	Call cfConnectDatabase
	'操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, apstrSysDate)
	End If
	
	
	'----------------------------------------------
	'　処理対象企業、店舗の設定
	'----------------------------------------------
	If Not afSetOutputKigyoTenpo() Then
		Call asErrorHTML()
		Exit Sub
	End If
	

'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'----------------------------------------------
	'　企業毎ループでワーク登録処理実行
	'----------------------------------------------
	'▽▽▽▽ 企業毎ループここから ▽▽▽▽
	For xIdx = 0 To (apintKigyoCdLoopCnt - 1)
		
		'処理対象企業CD、店舗CDのセット
		apstrLoopKigyoCd = aparrKigyoLoopDataTbl(xIdx)
		apstrLoopTenpoCdCSV = aparrTenpoCSVLoopDataTbl(xIdx)
		
		'処理対象店舗がある場合のみ以降の処理を行う
		If apstrLoopTenpoCdCSV <> "" Then
			
			'企業マスタ設定取得
			If (afGetKigyoMData = False) Then
				Call cfCloseDatabase
				Call asErrorHTML()
				Exit Sub
			End If
		
			'対象期間取得
			If (afGetHiduke = False) Then
				Call cfCloseDatabase
				Call asErrorHTML()
				Exit Sub
			End If
		
			'前年対象期間
			If (afGetHiduke_LastYear = False) Then
				Call cfCloseDatabase
				Call asErrorHTML()
				Exit Sub
			End If
		
			'複数企業の対象期間が異なる場合、企業計を出力しない
			If apblnFlgOutputSumKigyo Then
				If xTempFromDate = "" Then
					'初回、一時変数に保存
					xTempFromDate = apstrDateF
					xTempEndDate  = apstrDateT
				Else
					'2回目以降、期間チェック
					apblnFlgOutputSumKigyo = (xTempFromDate = apstrDateF) And (xTempEndDate = apstrDateT)
				End If
			End If
			
			'ワークデータ作成
			If (afInsertWkData() = False) Then
				Call cfCloseDatabase
				Call asErrorHTML()
				Exit Sub
			End If
			
'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
			
		End If
		
	Next
	'△△△△ 企業毎ループここまで △△△△
	
'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'----------------------------------------------
	'　グラフデータ・合計データ出力処理
	'----------------------------------------------
	If apintEditFlg = 1 Then
		'『グラフ』押下時、グラフ用データの出力
		If (apintKigyoCdLoopCnt = 1) Or apblnFlgOutputSumKigyo Then
			'出力対象企業が一つだけ、または複数でも企業計出力が可能(決算日設定が同じ)な場合のみデータを作成
			If (afInsertWkData_Graph() = False) Then
				Call cfCloseDatabase
				Call asErrorHTML()
				Exit Sub
			End If
		Else
			'決算日の異なる企業のデータを同時に表示できない
			Call cfCloseDatabase
			apintError = 10
			Call asErrorHTML()
			Exit Sub
		End If
	Else
		'『プレビュー』押下時、合計データの登録
		If apblnFlgOutputSumKigyo Or apblnFlgOutputSumTenpo Then
			'合計データ出力フラグが立っている場合のみ
			If (afInsertWkDataSummary() = False) Then
				Call cfCloseDatabase
				Call asErrorHTML()
				Exit Sub
			End If
		End If
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(3)
'☆☆☆　Satus表示　☆☆☆☆

	'----------------------------------------------
	'　DB接続解除
	'----------------------------------------------
	Call cfCloseDatabase
	
	
	'----------------------------------------------
	'　帳票出力処理
	'----------------------------------------------
	If apintEditFlg = 1 Then
		'「グラフ」押下時
		If (afGraphHTML = False) Then
			Call asErrorHTML()
			Exit Sub
		End If
	Else
		'「プレビュー」押下時
		If (afReportHTML = False) Then
			Call asErrorHTML()
			Exit Sub
		End If

	End If
	
End Sub
%>



<%
Function afSetOutputKigyoTenpo()
'************************************************************************
'*  関数名　　: Function afSetOutputKigyoTenpo() 
'*  版数　　　: 001
'*  機能概要　: 出力対象企業/店舗の設定
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/02/02 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xJdx
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim xarrTempTenpos
	Dim xstrReqSelKigyoCSV	'前画面選択企業CDのCSV
	Dim xstrReqSelTenpoCSV	'前画面選択店舗CDのCSV(ｼﾞｰｻﾞｰSVRの場合は企業CD+店舗CD)
	
On Error Resume Next
	
	afSetOutputKigyoTenpo = False
	
	'合計出力フラグ、店舗選択フラグを初期化
	apblnFlgOutputSumKigyo   = False
	apblnFlgOutputSumTenpo   = False
	apblnFlgTenpoNoSelect    = False
	apblnFlgTenpoMultiSelect = False
	
	'前画面入力値を取得
	xstrReqSelKigyoCSV = Replace(CStr(Request("selKigyo")), " ", "")
	xstrReqSelTenpoCSV = Replace(CStr(Request("selTenpo")), " ", "")
	'店舗選択無しの場合、全店舗分のCSV文字列を取得する
	If InStr(xstrReqSelTenpoCSV, "NOSELECT") <> 0 Then
		apblnFlgTenpoNoSelect  = True
		If Not cfGetTenpoCSV(apstrKigyoCd, Session("LogonId"), 0, Right(Session("PROCID"),1), xstrReqSelTenpoCSV, True, True, "", False) Then
			Call csOutputLogTxt(err.number, "asMain(crw.asp):店舗CSV取得ｴﾗｰ", "Error", "gar180")
			apintError = SQL_NG
			Exit Function
		End If
	Else
		apblnFlgTenpoNoSelect    = False
		apblnFlgTenpoMultiSelect = (InStr(xstrReqSelTenpoCSV, ",") <> 0)
		'各コードをｼﾝｸﾞﾙｸｫｰﾄで囲う(SQL実行時のｵｰﾊﾞｰﾌﾛｰ回避のため)
		xstrReqSelTenpoCSV = "'" & Replace(xstrReqSelTenpoCSV, ",", "','") & "'"
	End If
	
	'表示対象企業・店舗取得
	xSql = ""
	xSql = xSql & "SELECT M_企業.企業CD"
	xSql = xSql & "     , M_店舗.店舗CD"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_企業.企業CD = M_店舗.企業CD"
	xSql = xSql & " WHERE 1 = 1"
	Select Case Right(Session("PROCID"), 1)
		Case "0"	'★通常機能
			xSql = xSql & "  AND M_企業.企業CD = " & xstrReqSelKigyoCSV
			xSql = xSql & "  AND M_店舗.店舗CD IN (" & xstrReqSelTenpoCSV & ")"
		Case "1","2"	'★ｼﾞｰ/ｻﾞｰ機能
			If xstrReqSelKigyoCSV <> "0" Then
				'企業選択が有る場合
				xSql = xSql & "  AND M_企業.企業CD = " & xstrReqSelKigyoCSV
			End If
			xSql = xSql & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
			xSql = xSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & xstrReqSelTenpoCSV & ")"
		Case "3"	'★SVR機能
			xSql = xSql & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
			xSql = xSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & xstrReqSelTenpoCSV & ")"
	End Select
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_企業.企業CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)	
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afSetOutputKigyoTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar180")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintErrCd = 0
			Exit Function
	End Select
	
	'取得データを企業別に分類しながら配列にセット
	apintKigyoCdLoopCnt = 0
	For xIdx = 0 To (xintTempCnt - 1)
		If xIdx = 0 Then
			'初回時、データセット
			Redim aparrKigyoLoopDataTbl(0)
			Redim aparrTenpoCSVLoopDataTbl(0)
			apintKigyoCdLoopCnt = 1
			aparrKigyoLoopDataTbl(0)    = Trim(CStr(xarrTempTbl(0, 0)))
			aparrTenpoCSVLoopDataTbl(0) = Trim(CStr(xarrTempTbl(1, 0)))
		Else
			'２回目以降、企業ブレイクを監視
			If Trim(CStr(xarrTempTbl(0, xIdx - 1))) <> Trim(CStr(xarrTempTbl(0, xIdx))) Then
				'企業か業態のブレイク時、新たな配列を確保
				Redim Preserve aparrKigyoLoopDataTbl(apintKigyoCdLoopCnt)
				Redim Preserve aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt)
				aparrKigyoLoopDataTbl(apintKigyoCdLoopCnt)    = Trim(CStr(xarrTempTbl(0, xIdx)))
				aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt) = Trim(CStr(xarrTempTbl(1, xIdx)))
				apintKigyoCdLoopCnt = apintKigyoCdLoopCnt + 1
			Else
				'同一企業の場合、店舗CDを追加
				aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt - 1) = aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt - 1) & "," & Trim(CStr(xarrTempTbl(1, xIdx)))
			End If
		End If
	Next
	
	'店舗選択無しの場合、合計フラグの設定を行う
	If apblnFlgTenpoNoSelect Then
		apblnFlgOutputSumKigyo = (apintKigyoCdLoopCnt <> 1)
		apblnFlgOutputSumTenpo = (apintKigyoCdLoopCnt = 1)
	End If
	
	afSetOutputKigyoTenpo = True
End Function
%>


<%
Function afGetKigyoMData()
'************************************************************************
'*  関数名　　: function afGetKigyoMData() 
'*  版数　　　: 001
'*  機能概要　: 企業マスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/10/25 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim xSql		'SQL文字列
	Dim xintKensu	'件数
	Dim xstrData()	'決算ﾃﾞｰﾀ
	
	afGetKigyoMData = False
	
	'決算月・決算日を抽出
	xSql = ""
	xSql = xSql & "SELECT 決算月"
	xSql = xSql & "     , 決算日"
	xSql = xSql & "     , 年度ﾌﾗｸﾞ"
	xSql = xSql & "     , 月度ﾌﾗｸﾞ"
	xSql = xSql & "     , 週初日"
	xSql = xSql & "     , 週初曜日"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & " WHERE 企業CD = " & apstrLoopKigyoCd
	Select Case cfMkArraySearchData(xSql,xintKensu,xstrData,False)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetKigyoMData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar180")
			apintError = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			apintError = 1
			Exit Function
	End Select
	
	'取得データを変数に格納
	apstrKessanM      = Right("00" & xstrData(0,0),2)	'決算月
	apstrKessanD      = Right("00" & xstrData(1,0),2)	'決算日
	apintNendoFlg     = xstrData(2,0)					'年度ﾌﾗｸﾞ
	apintGetudoFlg    = xstrData(3,0)					'月度ﾌﾗｸﾞ
	apstrSyu_Syonichi = xstrData(4,0)					'週初日
	apintSyu_Yobi     = xstrData(5,0)					'週初曜日
	
	'正常終了
	afGetKigyoMData = True
	
End Function
%>


<%
Function afGetHiduke
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  版数　　　: 002
'*  機能概要　: 対象日付・累積日付ｹﾞｯﾄ
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 中本
'*          　: 2009/07/13 Ver 002 FCジー・ザー機能追加 by 鈴木
'************************************************************************
	Dim xstrHikaku		'累計対象日FROM
	Dim xstrDateF
	Dim xstrDateT

	afGetHiduke = False
	
	xstrHikaku = apintYear & "/" & apintMonth
	Call csGetGetudoDate(xstrHikaku,apstrKessanD,apintGetudoFlg,xstrDateF,xstrDateT)
		
	'対象日FROM
	apstrDateF = left(xstrDateF,4) & "/" & mid(xstrDateF,6,2) & "/" & right("00" & xstrDateF,2)
	'対象日TO
	apstrDateT = left(xstrDateT,4) & "/" & mid(xstrDateT,6,2) & "/" & right("00" & xstrDateT,2)

	afGetHiduke = True
End Function
%>


<%
Function afGetHiduke_LastYear
'************************************************************************
'*  関数名　　: Function afGetHiduke_LastYear() 
'*  版数　　　: 001
'*  機能概要　: 前年対象期間取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/10/22 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim xintSyoYobi			'初曜日
	Dim xintSyuSyonichi		'初日
	Dim xIdx 				'ﾙｰﾌﾟｶｳﾝﾀ
	Dim xintLastYear		'前年（年4桁）
	Dim xlngSyuFromNum		'比較週の初日
	Dim xlngSyuToNum		'比較週の最終日
	Dim xlngTaisyoNum		'対象日Fromを数値化したもの
	Dim xstrY
	Dim xstrM
	Dim xstrD
	Dim xintYear

	afGetHiduke_LastYear = False
	
	'対象年
	If (CLng(Datepart("yyyy",apstrDateF) & right("00" & Datepart("m",apstrDateF),2) & right("00" & Datepart("d",apstrDateF),2)) _
			< CLng(Datepart("yyyy",apstrDateF) & left(apstrSyu_Syonichi,2) & right(apstrSyu_Syonichi,2))) Then	
		xintYear = left(apstrDateF,4) - 1
	Else
		xintYear = left(apstrDateF,4)
	End If

	'----------------------------------------------------------------------------
	' 翌年の第1週目の初日を取得
	'----------------------------------------------------------------------------
	xintSyoYobi = weekday(xintYear+1 & "/" & apstrSyu_Syonichi)

	'第1週の開始日を求める
	if cint(apintSyu_Yobi) = xintSyoYobi then	
		'週初曜日=週初日の曜日区分の場合、週初日が開始日に
		xstrY = xintYear+1
		xstrM = Left(apstrSyu_Syonichi,2)
		xstrD = Right(apstrSyu_Syonichi,2)
	else
		'<>の場合、週初曜日の日付を開始日に
		if cint(apintSyu_Yobi) < xintSyoYobi then	
			'週初曜日<週初日の曜日区分の場合
			xstrY = Datepart("yyyy",Dateadd("d",(xintSyoYobi-cint(apintSyu_Yobi))*-1,xintYear+1 & "/" & apstrSyu_Syonichi))
			xstrM = right("00" & Datepart("m",Dateadd("d",(xintSyoYobi-cint(apintSyu_Yobi))*-1,xintYear+1 & "/" & apstrSyu_Syonichi)),2)
			xstrD = right("00" & Datepart("d",Dateadd("d",(xintSyoYobi-cint(apintSyu_Yobi))*-1,xintYear+1 & "/" & apstrSyu_Syonichi)),2)
		else
			'週初曜日>週初日の曜日区分の場合
			xstrY = Datepart("yyyy",Dateadd("d",(xintSyoYobi+(7-cint(apintSyu_Yobi)))*-1,xintYear+1 & "/" & apstrSyu_Syonichi))
			xstrM = right("00" & Datepart("m",Dateadd("d",(xintSyoYobi+(7-cint(apintSyu_Yobi)))*-1,xintYear+1 & "/" & apstrSyu_Syonichi)),2)
			xstrD = right("00" & Datepart("d",Dateadd("d",(xintSyoYobi+(7-cint(apintSyu_Yobi)))*-1,xintYear+1 & "/" & apstrSyu_Syonichi)),2)
		end if			
	end if
	apstrSyuSyonichi_Cal = xstrY & "/" & xstrM & "/" & xstrD

	'----------------------------------------------------------------------------
	' 第1週目の初日を取得
	'----------------------------------------------------------------------------
	xintSyoYobi = weekday(xintYear & "/" & apstrSyu_Syonichi)

	'第1週の開始日を求める
	if cint(apintSyu_Yobi) = xintSyoYobi then	
		'週初曜日=週初日の曜日区分の場合、週初日が開始日に
		xstrY = xintYear
		xstrM = Left(apstrSyu_Syonichi,2)
		xstrD = Right(apstrSyu_Syonichi,2)
	else
		'<>の場合、週初曜日の日付を開始日に
		if cint(apintSyu_Yobi) < xintSyoYobi then	
			'週初曜日<週初日の曜日区分の場合
			xstrY = Datepart("yyyy",Dateadd("d",(xintSyoYobi-cint(apintSyu_Yobi))*-1,xintYear & "/" & apstrSyu_Syonichi))
			xstrM = right("00" & Datepart("m",Dateadd("d",(xintSyoYobi-cint(apintSyu_Yobi))*-1,xintYear & "/" & apstrSyu_Syonichi)),2)
			xstrD = right("00" & Datepart("d",Dateadd("d",(xintSyoYobi-cint(apintSyu_Yobi))*-1,xintYear & "/" & apstrSyu_Syonichi)),2)
		else
			'週初曜日>週初日の曜日区分の場合
			xstrY = Datepart("yyyy",Dateadd("d",(xintSyoYobi+(7-cint(apintSyu_Yobi)))*-1,xintYear & "/" & apstrSyu_Syonichi))
			xstrM = right("00" & Datepart("m",Dateadd("d",(xintSyoYobi+(7-cint(apintSyu_Yobi)))*-1,xintYear & "/" & apstrSyu_Syonichi)),2)
			xstrD = right("00" & Datepart("d",Dateadd("d",(xintSyoYobi+(7-cint(apintSyu_Yobi)))*-1,xintYear & "/" & apstrSyu_Syonichi)),2)
		end if			
	end if
	xintSyuSyonichi = xstrY & "/" & xstrM & "/" & xstrD

	'----------------------------------------------------------------------------
	' 対象日FROMの週CDを求める
	'----------------------------------------------------------------------------
	for xIdx = 1 to 54
		xlngTaisyoNum = clng(Datepart("yyyy",apstrDateF) & right("00" & Datepart("m",apstrDateF),2) & right("00" & Datepart("d",apstrDateF),2))
		xlngSyuFromNum = clng(Datepart("yyyy",dateadd("d",(xIdx-1)*7,xintSyuSyonichi)) & right("00" & Datepart("m",dateadd("d",(xIdx-1)*7,xintSyuSyonichi)),2) & right("00" & Datepart("d",dateadd("d",(xIdx-1)*7,xintSyuSyonichi)),2))
		xlngSyuToNum = clng(Datepart("yyyy",dateadd("d",(xIdx)*7,xintSyuSyonichi)) & right("00" & Datepart("m",dateadd("d",(xIdx)*7,xintSyuSyonichi)),2) & right("00" & Datepart("d",dateadd("d",(xIdx)*7,xintSyuSyonichi)),2))
		if (xlngTaisyoNum >= xlngSyuFromNum and _
		    xlngTaisyoNum < xlngSyuToNum) then
			apstrSyuCd = right("00" & xIdx,2)	
		    exit for
		end if    
	next 
	
	'----------------------------------------------------------------------------
	' 前年の第1週目の初日を取得
	'----------------------------------------------------------------------------
	xintLastYear = xintYear -1
	xintSyoYobi = weekday(xintLastYear & "/" & apstrSyu_Syonichi)

	'対象期間の開始日を求める
	if cint(apintSyu_Yobi) = xintSyoYobi then	
		'週初曜日=週初日の曜日区分の場合、週初日が開始日に
		xstrY = xintLastYear
		xstrM = Left(apstrSyu_Syonichi,2)
		xstrD = Right(apstrSyu_Syonichi,2)
	else
		'<>の場合、週初曜日の日付を開始日に
		if cint(apintSyu_Yobi) < xintSyoYobi then	
			'週初曜日<週初日の曜日区分の場合
			xstrY = Datepart("yyyy",Dateadd("d",(xintSyoYobi-cint(apintSyu_Yobi))*-1,xintLastYear & "/" & apstrSyu_Syonichi))
			xstrM = right("00" & Datepart("m",Dateadd("d",(xintSyoYobi-cint(apintSyu_Yobi))*-1,xintLastYear & "/" & apstrSyu_Syonichi)),2)
			xstrD = right("00" & Datepart("d",Dateadd("d",(xintSyoYobi-cint(apintSyu_Yobi))*-1,xintLastYear & "/" & apstrSyu_Syonichi)),2)
		else
			'週初曜日>週初日の曜日区分の場合
			xstrY = Datepart("yyyy",Dateadd("d",(xintSyoYobi+(7-cint(apintSyu_Yobi)))*-1,xintLastYear & "/" & apstrSyu_Syonichi))
			xstrM = right("00" & Datepart("m",Dateadd("d",(xintSyoYobi+(7-cint(apintSyu_Yobi)))*-1,xintLastYear & "/" & apstrSyu_Syonichi)),2)
			xstrD = right("00" & Datepart("d",Dateadd("d",(xintSyoYobi+(7-cint(apintSyu_Yobi)))*-1,xintLastYear & "/" & apstrSyu_Syonichi)),2)
		end if			
	end if
	xintSyuSyonichi = xstrY & "/" & xstrM & "/" & xstrD
	
	'----------------------------------------------------------------------------
	' 対象日FROMの週CDと曜日区分より前年の対象期間を求める
	'----------------------------------------------------------------------------
	xintSyuSyonichi = dateadd("ww",cint(apstrSyuCd)-1,xintSyuSyonichi)
	for xIdx = 0 to 6
		if weekday(Dateadd("d",xIdx,xintSyuSyonichi)) = weekday(apstrDateF) then
			'前年対象期間From 
			apstrDateF_Zen = Datepart("yyyy",Dateadd("d",xIdx,xintSyuSyonichi)) & "/" & _
							 right("00" & Datepart("m",Dateadd("d",xIdx,xintSyuSyonichi)),2) & "/" & _
							 right("00" & Datepart("d",Dateadd("d",xIdx,xintSyuSyonichi)),2) 
			exit for
		end if
	next 

	'前年対象期間To
	apstrDateT_Zen = Datepart("yyyy",Dateadd("d",datediff("d",apstrDateF,apstrDateT),apstrDateF_Zen)) & "/" & _
					 right("00" & Datepart("m",Dateadd("d",datediff("d",apstrDateF,apstrDateT),apstrDateF_Zen)),2) & "/" & _
					 right("00" & Datepart("d",Dateadd("d",datediff("d",apstrDateF,apstrDateT),apstrDateF_Zen)),2)
	
	If (datediff("d",apstrDateF,dateadd("yyyy",1,apstrDateF_Zen)) >= 4 Or _
			datediff("d",apstrDateF,dateadd("yyyy",1,apstrDateF_Zen)) <= -4) Then 
		If apstrDateF > apstrDateF_Zen Then
			apstrDateF_Zen = dateadd("d",7,apstrDateF_Zen)
			apstrDateT_Zen = dateadd("d",7,apstrDateT_Zen)
		Else
			apstrDateF_Zen = dateadd("d",-7,apstrDateF_Zen)
			apstrDateT_Zen = dateadd("d",-7,apstrDateT_Zen)
		End If
	End If
	
	Dim lngYear
	Dim lngMonth
	If Request("rdoday") = "0" Then
		'対象日FROM
		apstrDateF_Zen = right("0000" & Datepart("yyyy",apstrDateF_Zen),4) & "/" & right("00" & Datepart("m",apstrDateF_Zen),2) & "/" & right("00" & Datepart("d",apstrDateF),2)
		'対象日TO
		lngYear = clng(Datepart("yyyy",dateadd("m",1,apstrDateF_Zen)))
		lngMonth = Datepart("m",dateadd("m",1,apstrDateF_Zen))
		apstrDateT_Zen = lngYear & "/" & lngMonth & "/" & right("00" & Datepart("d",apstrDateF),2)		
	Else
		'対象日FROM
		apstrDateF_Zen = right("0000" & Datepart("yyyy",apstrDateF_Zen),4) & "/" & right("00" & Datepart("m",apstrDateF_Zen),2) & "/" & right("00" & Datepart("d",apstrDateF_Zen),2)
		'対象日TO
		lngYear = clng(Datepart("yyyy",dateadd("m",1,apstrDateF_Zen)))
		lngMonth = Datepart("m",dateadd("m",1,apstrDateF_Zen))
		apstrDateT_Zen = lngYear & "/" & lngMonth & "/" & right("00" & Datepart("d",apstrDateF_Zen),2)
	End If
		
	'日付が正しくフォーマットされていないバグ修正 2008/12/09 yamamura
	apstrDateT_Zen = Format(apstrDateT_Zen,"yyyy/mm/dd")
	
	afGetHiduke_LastYear = True

End Function
%>

<%
Function afInsertWkData()
'************************************************************************
'*  関数名　　: function afInsertWkData() 
'*  版数　　　: 001
'*  機能概要　: WKデータ作成
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: 2010/02/02 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xJdx
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM
	Dim xlngJskTenpoCnt
	Dim xarrJskTenpoTbl()
	
	afInsertWkData = False

On Error Resume Next
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(apstrKigyoCd, apstrTenpoCd, apstrKigyoKbn, "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		apintError = 99
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gar180")
		Exit Function
	End If
	
	'----------------------------------------------
	'　対象期間に実績/予算データを持つ店舗CDを取得
	'　　※ 同時に帳票表示名称も取得
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT WK_TBL.企業CD"
	xSql = xSql & "     , WK_TBL.店舗CD"
	xSql = xSql & "     , " & xstrItemTenpoNM     & " AS 店舗名称"
	xSql = xSql & "     , " & xstrItemKigyoCD_L   & " AS 企業CDL"
	xSql = xSql & "     , " & xstrItemKigyoNM_L   & " AS 企業名称L"
	xSql = xSql & "     , " & xstrItemKigyoDisp_R & " AS 企業名称R"
	xSql = xSql & "  FROM (SELECT DISTINCT"
	xSql = xSql & "               A_日別売上F.企業CD"
	xSql = xSql & "             , A_日別売上F.店舗CD"
	xSql = xSql & "          FROM A_日別売上F"
	xSql = xSql & "         WHERE A_日別売上F.企業CD =   " & apstrLoopKigyoCd
	xSql = xSql & "           AND A_日別売上F.店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
	xSql = xSql & "           AND A_日別売上F.売上日 >= '" & apstrDateF & "'"
	xSql = xSql & "           AND A_日別売上F.売上日 <= '" & apstrDateT & "'"
	xSql = xSql & "         UNION "
	xSql = xSql & "        SELECT DISTINCT"
	xSql = xSql & "               A_日別売上予算F.企業CD"
	xSql = xSql & "             , A_日別売上予算F.店舗CD"
	xSql = xSql & "          FROM A_日別売上予算F"
	xSql = xSql & "         WHERE A_日別売上予算F.企業CD =   " & apstrLoopKigyoCd
	xSql = xSql & "           AND A_日別売上予算F.店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
	xSql = xSql & "           AND A_日別売上予算F.売上日 >= '" & apstrDateF & "'"
	xSql = xSql & "           AND A_日別売上予算F.売上日 <= '" & apstrDateT & "'"
	xSql = xSql & "         UNION "
	xSql = xSql & "        SELECT DISTINCT"
	xSql = xSql & "               A_日別売上F.企業CD"
	xSql = xSql & "             , A_日別売上F.店舗CD"
	xSql = xSql & "          FROM A_日別売上F"
	xSql = xSql & "         WHERE A_日別売上F.企業CD =   " & apstrLoopKigyoCd
	xSql = xSql & "           AND A_日別売上F.店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
	xSql = xSql & "           AND A_日別売上F.売上日 >= '" & apstrDateF_Zen & "'"
	xSql = xSql & "           AND A_日別売上F.売上日 <= '" & apstrDateT_Zen & "'"
	xSql = xSql & "       ) WK_TBL"
	xSql = xSql & xstrJoinSql
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xlngJskTenpoCnt, xarrJskTenpoTbl, False)
		Case SQL_NG
			'エラー
		    apintError = 99
			Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar180")
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			'実績データ無し
			afInsertWkData = True
			Exit Function
	End Select
	
	
	'----------------------------------------------
	'　日付データを作成する
	'----------------------------------------------
	Dim xintTempDateCnt		'対象日数
	Dim xintTempSyuCd		'登録用週CD
	Dim xstrTempDate		'登録用売上日
	Dim xstrTempDate_Zen	'登録用前年売上日
	Dim xintTempWeekCd		'登録用曜日区分
	xintTempDateCnt = DateDiff("d", apstrDateF, apstrDateT)
	xintTempSyuCd = CInt(apstrSyuCd)
	For xIdx = 0 To xintTempDateCnt
		'一時値の設定
		xstrTempDate     = CStr(DateAdd("d", xIdx, apstrDateF))
		xstrTempDate_Zen = CStr(DateAdd("d", xIdx, apstrDateF_Zen))
		xintTempWeekCd   = WeekDay(xstrTempDate)
		If (xIdx <> 0) And (xintTempWeekCd = CInt(apintSyu_Yobi)) Then
			xintTempSyuCd = xintTempSyuCd + 1
		End If
		'実績を持つ店舗分、日付データを作成
		For xJdx = 0 To UBound(xarrJskTenpoTbl, 2)
			'SQL作成
			xSql = ""
			xSql = xSql & "INSERT INTO SVA_日別予算実績表"
			xSql = xSql & "     ( SESSIONID"
			xSql = xSql & "     , 作成日時" 
			xSql = xSql & "     , 企業CD"
			xSql = xSql & "     , 店舗CD"
			xSql = xSql & "     , 店舗名称"
			xSql = xSql & "     , 企業CDL"
			xSql = xSql & "     , 企業名称L"
			xSql = xSql & "     , 企業名称R"
			xSql = xSql & "     , 売上日"
			xSql = xSql & "     , 週CD"
			xSql = xSql & "     , 曜日区分"
			xSql = xSql & "     , 前年売上日"
			xSql = xSql & ") VALUES ("
			xSql = xSql & "       '" & Session.SessionID & "'"
			xSql = xSql & "     , '" & apstrSysDate & "'"
			xSql = xSql & "     ,  " & xarrJskTenpoTbl(0, xJdx)
			xSql = xSql & "     ,  " & xarrJskTenpoTbl(1, xJdx)
			xSql = xSql & "     , '" & xarrJskTenpoTbl(2, xJdx) & "'"
			If (xarrJskTenpoTbl(3, xJdx) <> "") Then
				xSql = xSql & "     ,  " & xarrJskTenpoTbl(3, xJdx)
				xSql = xSql & "     , '" & xarrJskTenpoTbl(4, xJdx) & "'"
			Else
				xSql = xSql & "     , NULL"
				xSql = xSql & "     , NULL"
			End If
			If (xarrJskTenpoTbl(5, xJdx) <> "") Then
				xSql = xSql & "     , '" & xarrJskTenpoTbl(5, xJdx) & "'"
			Else
				xSql = xSql & "     , NULL"
			End If
			xSql = xSql & "     , '" & xstrTempDate & "'"
			xSql = xSql & "     , '" & Right("00" & CStr(xintTempSyuCd), 2) & "'"
			xSql = xSql & "     ,  " & xintTempWeekCd
			xSql = xSql & "     , '" & xstrTempDate_Zen & "'"
			xSql = xSql & ")"
			'SQL実行
			objConn.EXECUTE xSql
			If err <> 0 Then
				'エラー
			    apintError = 99
				Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar180")
				Exit Function
			End If
		Next
	Next
	
	'----------------------------------------------
	'　実績/予算データを登録
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "UPDATE SVA_日別予算実績表"
	xSql = xSql & "   SET 予算客数 = IsNull(WK_実績.予算客数, 0)"
	xSql = xSql & "     , 予算金額 = IsNull(WK_実績.予算金額, 0)"
	xSql = xSql & "     , 実績客数 = IsNull(WK_実績.実績客数, 0)"
	xSql = xSql & "     , 実績金額 = IsNull(WK_実績.実績金額, 0)"
	xSql = xSql & "  FROM SVA_日別予算実績表"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT WK_TBL.企業CD"
	xSql = xSql & "             , WK_TBL.店舗CD"
	xSql = xSql & "             , WK_TBL.売上日"
	xSql = xSql & "             , SUM(WK_TBL.予算客数) AS 予算客数"
	xSql = xSql & "             , SUM(WK_TBL.予算金額) AS 予算金額"
	xSql = xSql & "             , SUM(WK_TBL.実績客数) AS 実績客数"
	xSql = xSql & "             , SUM(WK_TBL.実績金額) AS 実績金額"
	xSql = xSql & "          FROM (SELECT A_日別売上F.企業CD"
	xSql = xSql & "                     , A_日別売上F.店舗CD"
	xSql = xSql & "                     , A_日別売上F.売上日"
	xSql = xSql & "                     , 0 AS 予算客数"
	xSql = xSql & "                     , 0 AS 予算金額"
	xSql = xSql & "                     , A_日別売上F.客数 AS 実績客数"
	If apintUriage = 0 Then
		xSql = xSql & "                     , A_日別売上F.純売上 AS 実績金額"
	Else
		xSql = xSql & "                     , A_日別売上F.総売上 AS 実績金額"
	End If
	xSql = xSql & "                  FROM A_日別売上F"
	xSql = xSql & "                 UNION"
	xSql = xSql & "                SELECT A_日別売上予算F.企業CD"
	xSql = xSql & "                     , A_日別売上予算F.店舗CD"
	xSql = xSql & "                     , A_日別売上予算F.売上日"
	xSql = xSql & "                     , A_日別売上予算F.客数 AS 予算客数"
	xSql = xSql & "                     , A_日別売上予算F.金額 AS 予算金額"
	xSql = xSql & "                     , 0 AS 実績客数"
	xSql = xSql & "                     , 0 AS 実績金額"
	xSql = xSql & "                  FROM A_日別売上予算F"
	xSql = xSql & "               ) AS WK_TBL"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               WK_TBL.企業CD"
	xSql = xSql & "             , WK_TBL.店舗CD"
	xSql = xSql & "             , WK_TBL.売上日"
	xSql = xSql & "       ) WK_実績"
	xSql = xSql & "    ON SVA_日別予算実績表.企業CD = WK_実績.企業CD"
	xSql = xSql & "   AND SVA_日別予算実績表.店舗CD = WK_実績.店舗CD"
	xSql = xSql & "   AND SVA_日別予算実績表.売上日 = WK_実績.売上日"
	xSql = xSql & " WHERE SVA_日別予算実績表.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND SVA_日別予算実績表.作成日時  = '" & apstrSysDate & "'"
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintError = 99
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar180")
		Exit Function
	End If
	
	
	'----------------------------------------------
	'　出力順データを登録
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "UPDATE SVA_日別予算実績表"
	xSql = xSql & "   SET 出力順 = WK_出力順.出力順"
	xSql = xSql & "  FROM SVA_日別予算実績表"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , 売上日"
	Select Case apintSort
		Case 1	'売上日順
			xSql = xSql & "     , ROW_NUMBER() OVER (PARTITION BY SESSIONID, 作成日時, 企業CD, 店舗CD ORDER BY 売上日) AS 出力順"
		Case 2	'金額順
			xSql = xSql & "     , ROW_NUMBER() OVER (PARTITION BY SESSIONID, 作成日時, 企業CD, 店舗CD ORDER BY 実績金額 DESC , 売上日 ASC) AS 出力順"
		Case 3	'客数順
			xSql = xSql & "     , ROW_NUMBER() OVER (PARTITION BY SESSIONID, 作成日時, 企業CD, 店舗CD ORDER BY 実績客数 DESC , 売上日 ASC) AS 出力順"
	End Select
	xSql = xSql & "          FROM SVA_日別予算実績表"
	xSql = xSql & "         WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "           AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & "       ) WK_出力順"
	xSql = xSql & "    ON SVA_日別予算実績表.企業CD = WK_出力順.企業CD"
	xSql = xSql & "   AND SVA_日別予算実績表.店舗CD = WK_出力順.店舗CD"
	xSql = xSql & "   AND SVA_日別予算実績表.売上日 = WK_出力順.売上日"
	xSql = xSql & " WHERE SVA_日別予算実績表.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND SVA_日別予算実績表.作成日時  = '" & apstrSysDate & "'"
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintError = 99
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar180")
		Exit Function
	End If
	
	
	'----------------------------------------------
	'　前年度データを登録
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "UPDATE SVA_日別予算実績表"
	xSql = xSql & "   SET 前年実績客数  = IsNull(A_日別売上F.客数, 0)"
	If apintUriage = 0 Then
		xSql = xSql & "     , 前年実績金額  = IsNull(A_日別売上F.純売上, 0)"
	Else
		xSql = xSql & "     , 前年実績金額  = IsNull(A_日別売上F.総売上, 0)"
	End If
	xSql = xSql & "  FROM SVA_日別予算実績表"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       A_日別売上F"
	xSql = xSql & "    ON SVA_日別予算実績表.企業CD     = A_日別売上F.企業CD"
	xSql = xSql & "   AND SVA_日別予算実績表.店舗CD     = A_日別売上F.店舗CD"
	xSql = xSql & "   AND SVA_日別予算実績表.前年売上日 = A_日別売上F.売上日"
	xSql = xSql & " WHERE SVA_日別予算実績表.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND SVA_日別予算実績表.作成日時  = '" & apstrSysDate & "'"
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintError = 99
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar180")
		Exit Function
	End If
	
	
	'----------------------------------------------
	'　累計出力の場合、累計計算を実行
	'----------------------------------------------
	If apintRuikei = 1 Then
		Dim xstrItemNm
		For xIdx = 0 To 5
			Select Case xIdx
				Case 0
					xstrItemNm = "予算客数"
				Case 1
					xstrItemNm = "予算金額"
				Case 2
					xstrItemNm = "実績客数"
				Case 3
					xstrItemNm = "実績金額"
				Case 4
					xstrItemNm = "前年実績客数"
				Case 5
					xstrItemNm = "前年実績金額"
			End Select
			xSql = ""
			xSql = xSql & "UPDATE SVA_日別予算実績表"
			xSql = xSql & "   SET " & xstrItemNm & " = TBL_累計." & xstrItemNm
			xSql = xSql & "  FROM SVA_日別予算実績表"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT SVA_日別予算実績表.SESSIONID"
			xSql = xSql & "             , SVA_日別予算実績表.作成日時"
			xSql = xSql & "             , SVA_日別予算実績表.企業CD"
			xSql = xSql & "             , SVA_日別予算実績表.店舗CD"
			xSql = xSql & "             , SVA_日別予算実績表.売上日"
			xSql = xSql & "             , (SELECT SUM(SVA_日別予算実績表_累計." & xstrItemNm & ")"
			xSql = xSql & "                  FROM SVA_日別予算実績表 SVA_日別予算実績表_累計"
			xSql = xSql & "                 WHERE SVA_日別予算実績表.SESSIONID = SVA_日別予算実績表_累計.SESSIONID"
			xSql = xSql & "                   AND SVA_日別予算実績表.作成日時  = SVA_日別予算実績表_累計.作成日時"
			xSql = xSql & "                   AND SVA_日別予算実績表.企業CD    = SVA_日別予算実績表_累計.企業CD"
			xSql = xSql & "                   AND SVA_日別予算実績表.店舗CD    = SVA_日別予算実績表_累計.店舗CD"
			xSql = xSql & "                   AND SVA_日別予算実績表.出力順   >= SVA_日別予算実績表_累計.出力順"
			xSql = xSql & "                ) AS " & xstrItemNm
			xSql = xSql & "          FROM SVA_日別予算実績表"
			xSql = xSql & "         WHERE SVA_日別予算実績表.SESSIONID = '" & Session.SessionID & "'"
			xSql = xSql & "           AND SVA_日別予算実績表.作成日時  = '" & apstrSysDate & "'"
			xSql = xSql & "       ) TBL_累計"
			xSql = xSql & "    ON SVA_日別予算実績表.SESSIONID = TBL_累計.SESSIONID"
			xSql = xSql & "   AND SVA_日別予算実績表.作成日時  = TBL_累計.作成日時"
			xSql = xSql & "   AND SVA_日別予算実績表.企業CD    = TBL_累計.企業CD"
			xSql = xSql & "   AND SVA_日別予算実績表.店舗CD    = TBL_累計.店舗CD"
			xSql = xSql & "   AND SVA_日別予算実績表.売上日    = TBL_累計.売上日"
			xSql = xSql & " WHERE SVA_日別予算実績表.SESSIONID = '" & Session.SessionID & "'"
			xSql = xSql & "   AND SVA_日別予算実績表.作成日時  = '" & apstrSysDate & "'"
			'SQL実行
			objConn.EXECUTE xSql
			If err <> 0 Then
				'エラー
			    apintError = 99
				Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar180")
				Exit Function
			End If
		Next
	End If
	
	
	'正常終了
	afInsertWkData = True
	
End Function
%>

<%
Function afInsertWkData_Graph()
'************************************************************************
'*  関数名　　: Function afInsertWkData_Graph() 
'*  版数　　　: 001
'*  機能概要　: WKデータ作成(グラフ)
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: 2010/02/02 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xSql
	Dim xstrTitle
	
	afInsertWkData_Graph = False

On Error Resume Next
	
	'タイトルの設定
	xstrTitle = ""
	xstrTitle = xstrTitle & "予算実績表（日別）"
	If apblnFlgTenpoNoSelect Then
		'店舗選択無し
		xstrTitle = xstrTitle & "【全店舗合計】"
	ElseIf apblnFlgTenpoMultiSelect Then
		'店舗複数選択
		xstrTitle = xstrTitle & "【合計】"
	Else
		'単一店舗選択
		xstrTitle = xstrTitle & "【' + 店舗名称 + '】"
	End If
	xstrTitle = xstrTitle & CStr(apintYear) & "年" & CStr(apintMonth) & "月度"
	Select Case apintSort
		Case 1
			xstrTitle = xstrTitle & "（日順"
		Case 2
			xstrTitle = xstrTitle & "（金額順"
		Case 3
			xstrTitle = xstrTitle & "（客数順"
	End Select
	xstrTitle = xstrTitle & " － 日計）"
	
	'データ登録
	'SQL作成
	xSql = ""
	xSql = xSql & "INSERT INTO SVA_G日別予算実績表"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , タイトル"
	xSql = xSql & "     , 改頁区分"
	xSql = xSql & "     , 売上日"
	xSql = xSql & "     , 予算客数"
	xSql = xSql & "     , 予算金額"
	xSql = xSql & "     , 実績客数"
	xSql = xSql & "     , 実績金額"
	xSql = xSql & "     , 前年実績客数"
	xSql = xSql & "     , 前年実績金額 ) "
	xSql = xSql & "SELECT SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , '" & xstrTitle & "'"
	xSql = xSql & "     , (ROW_NUMBER() OVER (ORDER BY"
	Select Case apintSort
		Case 1	'売上日順
			xSql = xSql & "  売上日 ASC"
		Case 2	'金額順
			xSql = xSql & "  SUM(実績金額) DESC"
			xSql = xSql & ", 売上日 ASC"
		Case 3	'客数順
			xSql = xSql & "  SUM(実績客数) DESC"
			xSql = xSql & ", 売上日 ASC"
	End Select
	xSql = xSql & "       ) - 1) / " & CStr(apintDayPerPage)
	xSql = xSql & "     , 売上日"
	xSql = xSql & "     , SUM(予算客数) AS 予算客数"
	xSql = xSql & "     , SUM(予算金額) AS 予算金額"
	xSql = xSql & "     , SUM(実績客数) AS 実績客数"
	xSql = xSql & "     , SUM(実績金額) AS 実績金額"
	xSql = xSql & "     , SUM(前年実績客数) AS 前年実績客数"
	xSql = xSql & "     , SUM(前年実績金額) AS 前年実績金額"
	xSql = xSql & "  FROM SVA_日別予算実績表"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 売上日"
	If (Not apblnFlgTenpoNoSelect) And (Not apblnFlgTenpoMultiSelect) Then
		xSql = xSql & "     , 店舗名称"
	End If
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintError = 99
		Call csOutputLogTxt(err.number, "afInsertWkData_Graph(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar180")
		Exit Function
	End If
	
	afInsertWkData_Graph = True
End Function
%>

<%
Function afInsertWkDataSummary()
'************************************************************************
'*  関数名　　: Function afInsertWkDataSummary() 
'*  版数　　　: 001
'*  機能概要　: WKデータ作成(総合計)
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: 2010/02/02 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xSql
	
	afInsertWkDataSummary = False

On Error Resume Next
	
	xSql = ""
	xSql = xSql & "INSERT INTO SVA_日別予算実績表"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 企業名称R"
	xSql = xSql & "     , 売上日"
	xSql = xSql & "     , 週CD"
	xSql = xSql & "     , 曜日区分"
	xSql = xSql & "     , 前年売上日"
	xSql = xSql & "     , 予算客数"
	xSql = xSql & "     , 予算金額"
	xSql = xSql & "     , 実績客数"
	xSql = xSql & "     , 実績金額"
	xSql = xSql & "     , 前年実績客数"
	xSql = xSql & "     , 前年実績金額 ) "
	xSql = xSql & "SELECT SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 99999999"
	'店舗名に『総合計』表示
	xSql = xSql & "     , 99999"
	xSql = xSql & "     , ''"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	If apblnFlgOutputSumKigyo Then
		'企業Rを非表示
		xSql = xSql & "     , NULL"
	Else
		'企業Rを通常表示
		xSql = xSql & "     , 企業名称R"
	End If
	xSql = xSql & "     , 売上日"
	xSql = xSql & "     , ''"
	xSql = xSql & "     , 曜日区分"
	xSql = xSql & "     , 前年売上日"
	xSql = xSql & "     , SUM(予算客数) AS 予算客数"
	xSql = xSql & "     , SUM(予算金額) AS 予算金額"
	xSql = xSql & "     , SUM(実績客数) AS 実績客数"
	xSql = xSql & "     , SUM(実績金額) AS 実績金額"
	xSql = xSql & "     , SUM(前年実績客数) AS 前年実績客数"
	xSql = xSql & "     , SUM(前年実績金額) AS 前年実績金額"
	xSql = xSql & "  FROM SVA_日別予算実績表"
	xSql = xSql & " WHERE SESSIONID = '" & SESSION.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	If Not apblnFlgOutputSumKigyo Then
		xSql = xSql & "     , 企業名称R"
	End If
	xSql = xSql & "     , 売上日"
	xSql = xSql & "     , 曜日区分"
	xSql = xSql & "     , 前年売上日"
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintError = 99
		Call csOutputLogTxt(err.number, "afInsertWkDataSummary(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar180")
		Exit Function
	End If
	
	afInsertWkDataSummary = True
End Function
%>

<%
Function afGraphHTML()
'************************************************************************
'*  関数名　　: Function afGraphHTML() 
'*  版数　　　: 001
'*  機能概要　: グラフ表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/02/02 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xSql
	Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afGraphHTML = False
	
	'グラフデータ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "  FROM SVA_G日別予算実績表"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY"
	Select Case apintSort
		Case 1	'売上日順
			xSql = xSql & "  売上日 ASC"
		Case 2	'金額順
			xSql = xSql & "  実績金額 DESC"
			xSql = xSql & ", 売上日 ASC"
		Case 3	'客数順
			xSql = xSql & "  実績客数 DESC"
			xSql = xSql & ", 売上日 ASC"
	End Select	
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, True)
		Case SQL_NG
			'SQLエラー
			apintError = 99
			Call csOutputLogTxt(err.number, "afGraphHTML(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar180")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			apintError = SQL_DATA_NONE
			Exit Function
	End Select
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gar180g.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, apstrSysDate)
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview(1);")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()

	afGraphHTML = True
End Function
%>

<%
Function afReportHTML()
'************************************************************************
'*  関数名　　: Function afReportHTML() 
'*  版数　　　: 001
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/02/02 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xSql
	Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afReportHTML = False
	
	
	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー"
	xSql = xSql & "  FROM SVA_日別予算実績表"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 出力順"
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, True)
		Case SQL_NG
			'SQLエラー
			apintError = 99
			Call csOutputLogTxt(err.number, "afReportHTML(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar180")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			apintError = SQL_DATA_NONE
			Exit Function
	End Select
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gar180.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	xobjSvf.AddItemAssign "対象年月"     , apintYear & "年" & apintMonth & "月度"
	xobjSvf.AddItemAssign "累計ﾌﾗｸﾞ"     ,apintRuikei
	Select Case apintSort
		Case 1
			xobjSvf.AddItemAssign "順番名", "日順"
		Case 2
			xobjSvf.AddItemAssign "順番名", "金額順"
		Case 3
			xobjSvf.AddItemAssign "順番名", "客数順"
	End Select
	Select Case apintRuikei	
		Case 0
			xobjSvf.AddItemAssign "計名", "日　　　　　計"
		Case 1	
			xobjSvf.AddItemAssign "計名", "累　　　　　計"
	End Select
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, apstrSysDate)
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview(2);")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afReportHTML = True
End Function
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError(IN):SQL_DATA_NONE･･･ﾃﾞｰﾀ無し・SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/11 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim xstrMsg  'エラーメッセージ
	
	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(True, apstrSysDate)
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()	'JSエラーが出るためコメント化
'☆☆☆　Satus表示　☆☆☆☆

	'エラー分別
	Select Case apintError
		Case 10
			xstrMsg = "対象日に相違があるため表示できません。"
		Case SQL_DATA_NONE
			xstrMsg = "検索データはありませんでした"
		Case SQL_NG
			xstrMsg = "データベースエラー(管理者に問い合わせてください)"
		Case SQL_DATA_DEL
			xstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		Case Else
			xstrMsg = "WKテーブルの作成に失敗しました"
	End Select

%>
<body onload="ajPrevOn();">
<center>
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<tr align="center">
	<td nowrap align="center">
		<font color="red"><strong><% = xstrMsg%><strong></font>
	</td>
</tr>
</table>
</center>
</body>
</html>
<%
End Sub
%>

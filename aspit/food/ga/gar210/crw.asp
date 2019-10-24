<%@ Language=VBScript %>
<% option explicit%>
<%
Response.Buffer = true 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim iWhichRpt
dim bHeaderAdded
Dim agstrDateH_F
Dim agstrDateH_T
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#include FILE="../../common/CfxIE.inc"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名　  : crw.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 予算実績表(月別)の検索結果・帳票・グラフ表示
'*  備考　　　　　:
'*  更新履歴　    : 2001/10/12 Ver 001 版数を001とする  by にしむら
'*  更新履歴　	  : 2010/03/12 Rev 10.3.12 SVF化対応 by 宮本
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
</head>	

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn(){
	parent.fraCommand.imgPreview.disabled=false;
	parent.fraCommand.imgPreview.src="../images/preview.gif";
	parent.fraCommand.imgKensaku.disabled=false;
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgGraph.disabled=false;
	parent.fraCommand.imgGraph.src="../images/graph.gif";
}

//-->
</script>

<%
dim Fnm
Dim aglngKigyoCd				'所属企業コード
Dim agstrTenpoData				'店舗選択ﾃﾞｰﾀ(一次元配列)
dim agintSort
dim agstrSQL
Dim agintEditFlg				'検索結果表示方法

Const agHYOJI_KENSAKU = "1"		'検索結果表示：通常
Const agHYOJI_GRAPH   = "2"		'検索結果表示：グラフ
Const agHYOJI_PREVIEW = "3"		'検索結果表示：プレビュー

Dim agstrSearch					'検索条件(グラフタイトル表示)

Dim agstrKessanD				'決算日
Dim agstrKessanM				'決算月
dim agintNendoFlg
dim agstrNendo
dim agintGetudoFlg
dim agstrGetudo
Dim agstrDateN_F				'対象期間年度FROM
Dim agstrDateN_T				'対象期間年度TO
Dim agstrMonthFrom
Dim agstrMonthTo

Dim aglngTotalData				'検索データ総数
Dim agstrTblData()				'検索結果データ
dim agstrSessionID				'SESSIONID
dim agstrSystemDate				'ｼｽﾃﾑ日付	
'work編集用
dim aplngKigyo					'企業CD(Key)
dim aplngTenp					'店舗CD(Key)
dim apstrKigyo					'企業名称
dim apstrTenp					'店舗名称
dim apintYm						'年月(Key)
dim apintYmFlg()				'金額or客数ソート時(1:ﾚｺｰﾄﾞ在り,0:無し)
'合計用変数
dim apcurKei()					'各店舗の年合計
const WORK_SET_ERR = -500		'Work作成時のエラー
dim apintLinkFlg				'1:予算実績表(店舗別)からのﾘﾝｸ時
dim agstrSysDate

Dim agintYear					'対象年
'---ins-sta Rev 1.2.0 by にしむら
dim agstrGrfTitle				'グラフタイトル
'---ins-end Rev 1.2.0

Dim apstrTenpoCd				'店舗CD
Dim apstrKigyoKbn				'企業区分

Dim apintError					'ｴﾗｰ処理ｺｰﾄﾞ

'ループ処理用変数
Dim apstrKigyoCdLoop			'ﾙｰﾌﾟ処理内企業CD
Dim apstrTenpoCdCSVLoop			'ﾙｰﾌﾟ処理内店舗CDCSV
Dim apintKigyoCdLoopCnt			'企業CDﾙｰﾌﾟの回数 - 1
Dim aparrKigyoCdLoopTbl			'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoCdCSVLoopTbl		'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列

Dim apblnFlgOutputSumKigyo		'企業総合計出力フラグ
Dim apblnFlgOutputSumTenpo		'店舗総合計出力フラグ
Dim apblnFlgTenpoNoSelect		'店舗選択無しフラグ
Dim apblnFlgTenpoMultiSelect	'店舗複数選択フラグ

Dim aparrKigyoLoopDataTbl		'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoCSVLoopDataTbl	'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列

Dim agstrDate_F					'対象期間FROM(yyyyMMdd)
Dim agstrDate_T					'対象期間TO(yyyyMMdd)

Dim agDataNon					'検索データなしカウント

call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/12 Ver 001 版数を001とする  by にしむら
'*  更新履歴　: 2010/03/12 Rev 10.3.12 SVF化対応 by 宮本
'************************************************************************
Dim apintExistFlg	'明細存在ﾌﾗｸﾞ
Dim apstrDateF_Last	'対象期間開始日
Dim apstrDateT_Last	'対象期間終了日
Dim apintYm
Dim xDateFrom
Dim xDateTo

Dim xIdx				'ﾙｰﾌﾟｶｳﾝﾀ
Dim xTempFromDate		'一時保存用変数(対象日From)
Dim xTempEndDate		'一時保存用変数(対象日To)
	
	
	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub

	agintEditFlg    = Request("hidEditFlg")			'検索結果表示方法	(1:検索,2:ｸﾞﾗﾌ,3:ﾌﾟﾚﾋﾞｭｰ)

'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)

	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,agstrSysDate)
	end if

	if (agintEditFlg = agHYOJI_PREVIEW) then 
		'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
'		call csClrRPTSTATUS()
		'帳票作成処理開始ﾒｯｾｰｼﾞ表示
'		call csSetRPTSTATUS()
	end if	
	
	aglngKigyoCd	= Session("wk_ComCD")					'企業CD
	agstrSessionID  = session.SessionID						'SESSIONID
	agstrSystemDate = cfSetDatetime()						'ｼｽﾃﾑ日付	
	agintYear		= Request("Taisho_Year")				'対象年
	agstrKessanD = right("00" & Request("hidKessanD"),2)	'決算日
	agstrKessanM = right("00" & Request("hidKessanM"),2)	'決算月
	agintNendoFlg = Request("hidNendoFlg")					'年度ﾌﾗｸﾞ
	agintGetudoFlg = Request("hidGetsudoFlg")				'月度ﾌﾗｸﾞ

	apstrTenpoCd    = Trim(CStr(Session("wk_BrcCD")))		'店舗CD
	apstrKigyoKbn   = Trim(CStr(Session("wk_ComType")))		'企業区分

	agintSort       = Request("rdoSort")			'ｿｰﾄ順(1:月順,2:客数順,3:金額順)
	
	if Request("Taisyo_Month") = "" then			'予算実績表(店舗別)からのﾘﾝｸ時のﾃﾞﾌｫﾙﾄ表示
		agintNendoFlg = Request("hidNendoFlg")
		call csChangeNendo(agintYear,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg,xDateFrom,xDateTo)
		call csGetGetudo(xDateFrom,agstrKessanD,agintGetudoFlg,agstrMonthFrom)
		agstrMonthTo    = left(Dateadd("m",11,agstrMonthFrom & "/01"),7)
	else

		'年→月に検索条件を変更
		agstrMonthFrom  = Request("Taisho_Year") & "/" & right("00" & Request("Taisyo_Month"),2)
		agstrMonthTo    = left(Dateadd("m",11,agstrMonthFrom & "/01"),7)
		agintYear	= Request("Taisho_Year")		'対象年
		agintNendoFlg = Request("hidNendoFlg")
	end if
	
	'カウンタ初期化
	agDataNon = 0
	
	'----------------------------------------------
	'　企業毎ループでワーク登録処理実行
	'----------------------------------------------
	'処理対象企業CD、店舗の設定
	Call afSetOutputKigyoTenpo
	'▽▽▽▽ 企業毎ループここから ▽▽▽▽
	For xIdx = 0 To apintKigyoCdLoopCnt - 1
		
		'処理対象企業CD、店舗CDのセット
		apstrKigyoCdLoop = aparrKigyoLoopDataTbl(xIdx)
		apstrTenpoCdCSVLoop = aparrTenpoCSVLoopDataTbl(xIdx)
		
		'処理対象店舗がある場合のみ以降の処理を行う
		If apstrTenpoCdCSVLoop <> "" Then
					
			'決算日取得
			If (afGetHiduke = False) Then
				Call asErrorHTML()
				Exit Sub
			End If
		
			'複数企業の対象期間が異なる場合、企業計を出力しない
			If apblnFlgOutputSumKigyo Then
				If xTempFromDate = "" Then
					'初回、一時変数に保存
					xTempFromDate = agstrDate_F
					xTempEndDate  = agstrDate_T
				Else
					'2回目以降、期間チェック、対象期間のFROMとTOが同じかどうか
					apblnFlgOutputSumKigyo = (xTempFromDate = agstrDate_F) And (xTempEndDate = agstrDate_T)
				End If
			End If
			
			'■ﾃﾞｰﾀ抽出■
			if afGetData = false then
				call asErrorHTML()
				exit sub
			end If
			
		End If
		
	Next
	'△△△△ 企業毎ループここまで △△△△

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	
	'----------------------------------------------
	'　グラフデータ・合計データ出力処理
	'----------------------------------------------
	select case agintEditFlg
	
	'ｸﾞﾗﾌ
	case agHYOJI_GRAPH
		'『グラフ』押下時、グラフ用データの出力
		If (apintKigyoCdLoopCnt = 1) Or apblnFlgOutputSumKigyo Then
			'出力対象企業が一つだけ、または複数でも企業計出力が可能な場合のみデータを作成
			If (afInsertWkData_Graph() = False) Then
				Call asErrorHTML()
				Exit Sub
			End If
		Else
			apintError = 10
			Call asErrorHTML()
			Exit Sub
		End If
		
	'ﾌﾟﾚﾋﾞｭｰ
	case agHYOJI_PREVIEW
		'『プレビュー』押下時、合計データの登録
		If apblnFlgOutputSumKigyo Or apblnFlgOutputSumTenpo Then
			'合計データ出力フラグが立っている場合のみ
			'■総合計ﾜｰｸ作成■
			if afInsertWkDataSummary = false then
				call asErrorHTML()
				exit sub
			end if
		End If
	end select

	
	'■検索結果表示■
	select case agintEditFlg
	'検索
	case agHYOJI_KENSAKU
		call asSetKensaku
		
	'ｸﾞﾗﾌ
	case agHYOJI_GRAPH
		'「グラフ」押下時
		If (afGraphHTML = False) Then
			Call asErrorHTML()
			Exit Sub
		End If
		
	'ﾌﾟﾚﾋﾞｭｰ
	case else
		'「プレビュー」押下時
		If (afReportHTML = False) Then
			Call asErrorHTML()
			Exit Sub
		End If
		
	end select
	
end sub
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
	
	'企業CD
	xstrReqSelKigyoCSV = Replace(CStr(Request("selKigyo")), " ", "")
	'店舗CD
	xstrReqSelTenpoCSV = Replace(CStr(Request("selTenpo")), " ", "")

	select case Right(Session("PROCID"), 1)
	case "0"
		if xstrReqSelTenpoCSV="" then		'店舗ﾛｸﾞｲﾝ時
			redim agstrTenpoData(0)
			if Request("hidTenpoCd") <> empty then
				'店舗別からﾘﾝｸ時
				xstrReqSelTenpoCSV = Right(Trim(CStr(Request("hidTenpoCd"))), 4)
			else
				'店舗
				xstrReqSelTenpoCSV = apstrTenpoCd	
			end if 
		end if
	case "1","3"
		if xstrReqSelTenpoCSV="NOSELECT" and agintEditFlg = agHYOJI_KENSAKU then		'店舗ﾛｸﾞｲﾝ時
			if Request("hidTenpoCd") <> "" then
				'店舗別からﾘﾝｸ時
				xstrReqSelKigyoCSV = Left(Trim(CStr(Request("hidTenpoCd"))), 8)
				xstrReqSelTenpoCSV = CStr(Request("hidTenpoCd"))
			else
				'店舗
				xstrReqSelTenpoCSV = apstrTenpoCd	
			end if 
		end if
	end select

	'店舗選択無しの場合、全店舗分のCSV文字列を取得する
	If InStr(xstrReqSelTenpoCSV, "NOSELECT") <> 0 Then
		apblnFlgTenpoNoSelect  = True
		If Not cfGetTenpoCSV(aglngKigyoCd, Session("LogonId"), 0, Right(Session("PROCID"),1), xstrReqSelTenpoCSV, True, True, "", True) Then
			Call csOutputLogTxt(err.number, "asMain(crw.asp):店舗CSV取得ｴﾗｰ", "Error", "gar210")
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
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, true)	
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afSetOutputKigyoTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar210")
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
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/11 Ver 001 版数を001とする  by にしむら
'************************************************************************
Dim apstrSql				'SQL文字列
Dim apintKensu				'件数
Dim apstrData()				'決算ﾃﾞｰﾀ
dim i
Dim xTemp
	
	afGetHiduke = false
	
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & apstrKigyoCdLoop

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_NG
	'ｴﾗｰ
		apintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		apintError = 1
		exit function
	case SQL_SUCCESS
	end select
		
	'決算日を求める
	agstrKessanD = right("00" & apstrData(1,0),2) '決算日
	agstrKessanM = right("00" & apstrData(0,0),2) '決算月
	agintNendoFlg = apstrData(2,0)	'年度ﾌﾗｸﾞ
	agintGetudoFlg = apstrData(3,0)	'月度ﾌﾗｸﾞ

	'月度を検索
	agstrGetudo=cfChangeNengetudo(agstrSysDate,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)

	'年度を検索
	agstrNendo= left(agstrGetudo,4)
	
	'-------------------- ins-sta Rev 1.2.0 by にしむら --------------------
	'call csChangeNendo(left(agstrGetudo,4),right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDateN_F,agstrDateN_T)

'検索条件変更に伴う修正 Rev 6.4.6 --s	
	'見出し用 2001/11/13 宮城
'	call csChangeNendo(agintYear,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg,agstrDateH_F,agstrDateH_T)

	call csGetGetudoDate(agstrMonthFrom,agstrKessanD,agintGetudoFlg,agstrDateH_F,xTemp)
	call csGetGetudoDate(agstrMonthTo,agstrKessanD,agintGetudoFlg,xTemp,agstrDateH_T)
	
		
	'対象年度の日付範囲取得(yyyy/mm/dd→"yyyymm")
	'※月度ﾌﾗｸﾞがなんであれ、日付範囲の月が月初めとなる
'	agstrDateN_F = left(agstrDateH_F,4) + mid(agstrDateH_F,6,2) rev 6.4.6
	agstrDateN_F = Replace(agstrMonthFrom,"/","")
	agstrDateN_T = Replace(agstrMonthTo,"/","")
	agstrDate_F = Replace(agstrDateH_F,"/","")
	agstrDate_T = Replace(agstrDateH_T,"/","")

'	if month(agstrDateH_F) = 1 then
'		agstrDateN_T = left(agstrDateH_F,4) + "12"
'	elseif month(agstrDateH_F) <= 10 then
'		agstrDateN_T = left(agstrDateH_T,4) + "0" + cstr(month(dateadd("m",11,left(agstrDateH_F,7) + "/01")))
'	else
'		agstrDateN_T = left(agstrDateH_T,4) + cstr(month(dateadd("m",11,left(agstrDateH_F,7) + "/01")))
'	end if 
'検索条件変更に伴う修正 Rev 6.4.6 --e	
	'------------------------- ins-end Rev 1.2.0 -------------------------
	
	afGetHiduke = true

End function
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: afGetData() 
'*  版数　　　: 001
'*  機能概要　: A_月別売上F・A_月別売上予算Fよりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: afGetData:SQL_DATA_NONE,SQL_DATA_DEL,SQL_NG
'*  備考　　　:
'*  更新履歴　: 2001/10/12 Ver 001 版数を001とする  by にしむら
'*  更新履歴　: 2010/03/12 Rev 10.3.12 SVF化対応 by 宮本
'************************************************************************
	dim apstrResultFlg
	dim apstrSql				'検索SQL文
	dim apintIdx				'ｶｳﾝﾀ
	dim apintIni				'iniｶｳﾝﾀ
	dim apintTenpoData
	dim apintUriage				'純売上:0　総売上:1

	Dim xstrItemKigyoCD_L	'企業CDL
	Dim xstrItemKigyoNM_L	'企業名称L
	Dim xstrItemKigyoDisp_R	'企業名称R
	Dim xstrItemTenpoNM		'店舗名称
	Dim xstrJoinSql
	Dim xIdx2				'検索データなしカウント
	
	xIdx2 = 0
	
	'店舗範囲
	apintTenpoData	= replace(Request("selTenpo")," ","")
	agstrTenpoData  = split(cstr(apintTenpoData),",",-1,1)

	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(aglngKigyoCd, apstrTenpoCd, apstrKigyoKbn, "M_店舗", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, True) Then
		'エラー
		apintError = 99
		Call csOutputLogTxt(err.number, "afGetData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gar210")
		Exit Function
	End If

	'売上区分
	apintUriage = Request("rdoUriage")
	
	'SQL文作成
	apstrSql = "SELECT M_企業.企業略称"
	apstrSql = apstrSql & ", " & xstrItemTenpoNM     & " AS 店舗名称"
	apstrSql = apstrSql & ",予算実績SF.企業CD,予算実績SF.店舗CD,予算実績SF.売上年月"
	apstrSql = apstrSql & ",予算実績SF.予算客数,予算実績SF.予算金額"
	apstrSql = apstrSql & ",予算実績SF.実績客数,予算実績SF.実績金額"
	apstrSql = apstrSql & ",予算実績SF.前年客数,予算実績SF.前年金額"
	apstrSql = apstrSql & ",予算実績SF.売上件数"
	apstrSql = apstrSql & ", " & xstrItemKigyoCD_L   & " AS 企業CDL"
	apstrSql = apstrSql & ", " & xstrItemKigyoNM_L   & " AS 企業名称L"
	apstrSql = apstrSql & ", " & xstrItemKigyoDisp_R & " AS 企業名称R"
	apstrSql = apstrSql & " FROM"
	'[M_企業・M_店舗]
	apstrSql = apstrSql & " M_企業 INNER JOIN M_店舗"
	apstrSql = apstrSql & " ON (M_企業.企業CD = M_店舗.企業CD)"

	'----------------------------------------------------------------
	'明細を1ﾚｺｰﾄﾞで抽出するために、A_月別売上予算F・A_月別売上F(対象年度)
	'A_月別売上F(前年度)をﾕﾆｵﾝして企業CD,店舗CD,売上年月でｸﾞﾙｰﾌﾟ化する。
	'----------------------------------------------------------------
	apstrSql = apstrSql & " RIGHT JOIN ("
	apstrSql = apstrSql & " SELECT 企業CD,店舗CD,売上年月"
	apstrSql = apstrSql & ",SUM(予算客数) AS 予算客数,SUM(予算金額) AS 予算金額"
	apstrSql = apstrSql & ",SUM(客数) AS 実績客数,SUM(純売上) AS 実績金額"
	apstrSql = apstrSql & ",SUM(前年客数) AS 前年客数,SUM(前年純売上) AS 前年金額"
	apstrSql = apstrSql & ",SUM(売上件数) AS 売上件数"
	apstrSql = apstrSql & " FROM"
	apstrSql = apstrSql & " ("
	'A_月別売上予算F
	apstrSql = apstrSql & " SELECT 企業CD,店舗CD,LEFT(売上年月,4) + RIGHT(売上年月,2) AS 売上年月"
	apstrSql = apstrSql & ",客数 AS 予算客数,金額 AS 予算金額,0 AS 純売上,0 AS 客数,0 AS 前年純売上,0 AS 前年客数,0 AS 売上件数"
	apstrSql = apstrSql & " FROM A_月別売上予算F"
	apstrSql = apstrSql & " WHERE 企業CD = " & apstrKigyoCdLoop
'検索条件の変更対応 --s
'	apstrSql = apstrSql & " AND 売上年度 = " & agintYear
	apstrSql = apstrSql & " AND 売上年月 BETWEEN '" & agstrMonthFrom & "' AND '" & agstrMonthTo & "'"
'検索条件の変更対応 --e
	'A_月別売上F(対象年度)
	apstrSql = apstrSql & " UNION"
	apstrSql = apstrSql & " SELECT 企業CD,店舗CD,LEFT(売上年月,4) + RIGHT(売上年月,2) AS 売上年月"
	apstrSql = apstrSql & ",0 AS 予算客数,0 AS 予算金額,"
	
'売上区分判定
	if cint(apintUriage) = 1 then
		apstrSql = apstrSql & " 純売上,"
	else	
		apstrSql = apstrSql & " 総売上,"
	end if	

	apstrSql = apstrSql & " 客数,0 AS 前年純売上,0 AS 前年客数,売上件数"
	apstrSql = apstrSql & " FROM A_月別売上F"
	apstrSql = apstrSql & " WHERE 企業CD = " & apstrKigyoCdLoop
'検索条件の変更対応 --s
'	apstrSql = apstrSql & " AND 売上年度 = " & agintYear
	apstrSql = apstrSql & " AND 売上年月 BETWEEN '" & agstrMonthFrom & "' AND '" & agstrMonthTo & "'"
'検索条件の変更対応 --e
	'A_月別売上F(前年度)
	apstrSql = apstrSql & " UNION"
	apstrSql = apstrSql & " SELECT 企業CD,店舗CD,STR(LEFT(売上年月,4) + 1,4) + RIGHT(売上年月,2) AS 売上年月"
	apstrSql = apstrSql & ",0 AS 予算客数,0 AS 予算金額,0 AS 純売上,0 AS 客数,"

'売上区分判定
	if cint(apintUriage) = 1 then
		apstrSql = apstrSql & " 純売上 AS 前年純売上,"
	else
		apstrSql = apstrSql & " 総売上 AS 前年純売上,"
	end if	
		
	apstrSql = apstrSql & " 客数 AS 前年客数,0 AS 売上件数"
	apstrSql = apstrSql & " FROM A_月別売上F"
	apstrSql = apstrSql & " WHERE 企業CD = " & apstrKigyoCdLoop
'検索条件の変更対応 --s
'	apstrSql = apstrSql & " AND 売上年度 = " & cint(agintYear)-1
	apstrSql = apstrSql & " AND 売上年月 BETWEEN '" & LEFT(Format(DateAdd("yyyy",-1,agstrMonthFrom & "/01"),"yyyy/mm/dd"),7) & "' AND '" & LEFT(Format(DateAdd("yyyy",-1,agstrMonthTo & "/01"),"yyyy/mm/dd"),7) & "'"
'検索条件の変更対応 --e
	
	apstrSql = apstrSql & " ) AS 予算実績F"
	apstrSql = apstrSql & " GROUP BY 企業CD,店舗CD,売上年月"
	
	apstrSql = apstrSql & " HAVING"
	apstrSql = apstrSql & " SUM(予算客数) <> 0 OR SUM(予算金額) <> 0"
	apstrSql = apstrSql & " OR SUM(客数) <> 0 OR SUM(純売上) <> 0"
	apstrSql = apstrSql & " OR SUM(前年客数) <> 0 OR SUM(前年純売上) <> 0"
		
	apstrSql = apstrSql & ") AS 予算実績SF"
	apstrSql = apstrSql & " ON M_企業.企業CD = 予算実績SF.企業CD"
	apstrSql = apstrSql & " AND CONVERT(numeric,M_店舗.店舗CD) = convert(numeric,予算実績SF.店舗CD)"
'帳票表示設定SQL追加
	apstrSql = apstrSql & xstrJoinSql
	
	apstrSql = apstrSql & " WHERE M_店舗.店舗CD IN ("
	apstrSql = apstrSql & apstrTenpoCdCSVLoop
	apstrSql = apstrSql & ")"
	
	apstrSql = apstrSql & " ORDER BY 予算実績SF.企業CD,予算実績SF.店舗CD"
	'月順
	if agintSort = 1 then
		apstrSql = apstrSql & ",売上年月"
	'実績客数
	elseif agintSort = 2 then
		apstrSql = apstrSql & ",実績客数 DESC,売上年月"
	'実績金額
	else
		apstrSql = apstrSql & ",実績金額 DESC,売上年月"
	end if 
	
	'検索データの取得
	apstrResultFlg = cfMkArraySearchData(apstrSql,aglngTotalData,agstrTblData,True)
	
	select case apstrResultFlg	
	case SQL_DATA_NONE
		'データなしカウンタカウントアップ
		agDataNon = agDataNon + 1
		'検索データが全件データなしかチェック
		if agDataNon = apintKigyoCdLoopCnt then
			'該当データ無し時の処理
			apintError = SQL_DATA_NONE
			afGetData = false
		else
			afGetData = true
		end if
		exit function
	case SQL_DATA_DEL
		'他ユーザからのデータ削除時の処理
		apintError = SQL_DATA_DEL
		exit function
	case SQL_NG
		'エラー時
		apintError = SQL_NG
		call csOutputLogTxt(Err.Number,"afGetData(craw.asp):" & Err.Description & "【SQL】" & apstrSql, "Error", "gar210")
		exit function	
	end select

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'■ﾜｰｸ作成■
	if afSetWorkf = false then
		apintError = WORK_SET_ERR
		call asErrorHTML()
		exit function
	end if 

	afGetData = true
	
end function
%>


<%
function afSetWorkf() 
'************************************************************************
'*  関数名　　: afSetWorkf() 
'*  版数　　　: 001
'*  機能概要　: ﾜｰｸﾃｰﾌﾞﾙにｾｯﾄ
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/10/12 Ver 001 版数を001とする  by にしむら
'************************************************************************
	dim apintCnt		'ｶｳﾝﾀ
	dim apintCntMm		'月ｶｳﾝﾀ
	dim apSortNo		'ｿｰﾄ順
	dim apintCnt2		
	Dim xStep
	
'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afSetWorkf = false

	'ﾃﾞｰﾀﾍﾞｰｽ接続
	if cfConnectDatabase = false then
		exit function
	end if
	
	'変数の初期化
	apstrKigyo = agstrTblData(0,apintCnt)
	apstrTenp = agstrTblData(1,apintCnt)
	aplngKigyo = clng(agstrTblData(2,apintCnt))
	aplngTenp = clng(agstrTblData(3,apintCnt))
	apSortNo = 0
	redim apcurKei(7)									'店舗計
	redim apintYmFlg(12)
	xStep=0
	'********************************* 月順 *********************************
	if agintSort = 1 then
		
		apintYm = clng(agstrDateN_F)
		
		for apintCnt = 0 to aglngTotalData - 1 step 1

'☆☆☆　Satus表示　☆☆☆☆
			if apintCnt>(Int(aglngTotalData/15))*xStep then
				call csSetPGSTATUS_Bar(1)
				xStep=xStep+1
			end if
'☆☆☆　Satus表示　☆☆☆☆
			
			'◆店舗CDﾌﾞﾚｲｸ◆
			if aplngTenp <> clng(agstrTblData(3,apintCnt)) then				
				
				'-----------------------------------------------------------
				'-----ﾌﾞﾚｲｸ前の店舗CDのﾚｺｰﾄﾞが最終月まで作成されていない時-----
				'-----------------------------------------------------------
				do until apintYm > clng(agstrDateN_T)
					
					'(空行挿入)
					apSortNo = apSortNo + 1						'店舗毎の出力順
					if afInsWork(1,0,apSortNo) = false then
						exit function
					end if		
					
					'年月ｶｳﾝﾄup
					if right(apintYm,2) = 12 then 
						apintYm = apintYm + 89 
					else
						apintYm = apintYm + 1		
					end if
					
				loop
				
				'(店舗計挿入)
				apSortNo = apSortNo + 1						'店舗毎の出力順
				if afInsWork(2,0,apSortNo) = false then
					exit function
				end if		
				
				'変数の初期化
				aplngKigyo = clng(agstrTblData(2,apintCnt))
				aplngTenp = clng(agstrTblData(3,apintCnt))
				if aplngTenp <> 99999 then
					apstrKigyo = agstrTblData(0,apintCnt)
				end if
				apstrTenp = agstrTblData(1,apintCnt)
				apintYm = clng(agstrDateN_F)
				apSortNo = 0
				redim apcurKei(7)								'店舗計
				
			end if 
					
			'-----------------------------------------------------------
			'-----              ﾚｺｰﾄﾞが無い時に空行挿入             -----
			'-----------------------------------------------------------
			do until apintYm = clng(agstrTblData(4,apintCnt))
					
				'(空行挿入)
				apSortNo = apSortNo + 1						'店舗毎の出力順
				if afInsWork(1,0,apSortNo) = false then
					exit function
				end if		
					
				'年月ｶｳﾝﾄup
				if right(apintYm,2) = 12 then 
					apintYm = apintYm + 89 
				else
					apintYm = apintYm + 1		
				end if
					
			loop
				
			'-----------------------------------------------------------
			'-----                  ｶﾚﾝﾄﾚｺｰﾄﾞ行挿入                -----
			'-----------------------------------------------------------
			apSortNo = apSortNo + 1						'店舗毎の出力順
			if afInsWork(0,apintCnt,apSortNo) = false then
				exit function
			end if	
				
			'年月ｶｳﾝﾄup
			if right(apintYm,2) = 12 then 
				apintYm = apintYm + 89 
			else
				apintYm = apintYm + 1		
			end if
			
		next 
		
		'-----------------------------------------------------------
		'-----最終ﾚｺｰﾄﾞの店舗CDのﾚｺｰﾄﾞが最終月まで作成されていない時-----
		'-----------------------------------------------------------
		do until apintYm > clng(agstrDateN_T)
					
			'(空行挿入)
			apSortNo = apSortNo + 1						'店舗毎の出力順
			if afInsWork(1,0,apSortNo) = false then
				exit function
			end if		
					
			'年月ｶｳﾝﾄup
			if right(apintYm,2) = 12 then 
				apintYm = apintYm + 89 
			else
				apintYm = apintYm + 1		
			end if
					
		loop
		
		'(店舗計挿入)
		apSortNo = apSortNo + 1							'店舗毎の出力順
		if afInsWork(2,0,apSortNo) = false then
			exit function
		end if		


	'************************* 実績金額・実績客数 ************************
	else
		
		apintYm = clng(agstrTblData(4,apintCnt))
	
		for apintCnt = 0 to aglngTotalData - 1 step 1
			
			'◆店舗CDﾌﾞﾚｲｸ◆
			if aplngTenp <> clng(agstrTblData(3,apintCnt)) then				
				
				'-----------------------------------------------------------
				'----- ﾌﾞﾚｲｸ前の店舗CDのﾚｺｰﾄﾞが12ﾚｺｰﾄﾞ作成されていない時 -----
				'-----------------------------------------------------------
				apintCntMm = cint(right(agstrDateN_F,2))
				for apintCnt2 = 1 to 12 step 1 
					
					if apintYmFlg(apintCntMm) = 0 then				'ﾚｺｰﾄﾞ無し
					
						'年月設定
						apintYm = clng(left(agstrDateN_F,4) & right(cstr(apintCntMm + 100),2))
					
						'(空行挿入)
						apSortNo = apSortNo + 1						'店舗毎の出力順
						if afInsWork(1,0,apSortNo) = false then
							exit function
						end if	
					
					end if 
					
					'月ｶｳﾝﾄup
					if apintCntMm = 12 then 
						apintCntMm = 1 
					else
						apintCntMm = apintCntMm + 1		
					end if
						
				next
								
				'(店舗計挿入)
				apSortNo = apSortNo + 1						'店舗毎の出力順
				if afInsWork(2,0,apSortNo) = false then
					exit function
				end if		
				
				'変数の初期化
				aplngKigyo = clng(agstrTblData(2,apintCnt))
				aplngTenp = clng(agstrTblData(3,apintCnt))
				if aplngTenp <> 99999 then
					apstrKigyo = agstrTblData(0,apintCnt)
				end if 
				apstrTenp = agstrTblData(1,apintCnt)
				apSortNo = 0
				redim apintYmFlg(12)
				redim apcurKei(7)							'店舗計
				
			end if
			
			'-----------------------------------------------------------
			'-----    客数順で客数=0の時,金額順で実績金額=0のとき    -----
			'-----------------------------------------------------------
			if (agintSort = 2 and clng(agstrTblData(7,apintCnt)) = 0) or _
					(agintSort = 3 and clng(agstrTblData(8,apintCnt)) = 0) then
				
				apintCntMm = cint(right(agstrDateN_F,2))
				do until apintCntMm = cint(right(agstrTblData(4,apintCnt),2))
					
					if apintYmFlg(apintCntMm) = 0 then				'ﾚｺｰﾄﾞ無し
					
						'年月設定
						apintYm = clng(left(agstrDateN_F,4) & right(cstr(apintCntMm + 100),2))
						'(空行挿入)
						apSortNo = apSortNo + 1						'店舗毎の出力順
						if afInsWork(1,0,apSortNo) = false then
							exit function
						end if	
						
						apintYmFlg(apintCntMm) = 1			'ﾚｺｰﾄﾞが存在する時→ﾌﾗｸﾞを立てる
					
					end if
					
					'月ｶｳﾝﾄup
					if apintCntMm = 12 then 
						apintCntMm = 1 
					else
						apintCntMm = apintCntMm + 1		
					end if

				loop
				
			end if
			
			'-----------------------------------------------------------
			'----                  ｶﾚﾝﾄﾚｺｰﾄﾞ行挿入                -----
			'-----------------------------------------------------------
			
			'年月設定
			apintYm = clng(agstrTblData(4,apintCnt))
			apSortNo = apSortNo + 1							'店舗毎の出力順
			if afInsWork(0,apintCnt,apSortNo) = false then
				exit function
			end if	
			
			apintYmFlg(cint(right(apintYm,2))) = 1			'ﾚｺｰﾄﾞが存在する時→ﾌﾗｸﾞを立てる
			
		next 
		
		'-----------------------------------------------------------
		'----- 最終ﾚｺｰﾄﾞの店舗CDのﾚｺｰﾄﾞが12ﾚｺｰﾄﾞ作成されていない時 -----
		'-----------------------------------------------------------
		apintCntMm = cint(right(agstrDateN_F,2))
		for apintCnt2 = 1 to 12 step 1 
					
			if apintYmFlg(apintCntMm) = 0 then				'ﾚｺｰﾄﾞ無し
					
				'年月設定
				apintYm = clng(left(agstrDateN_F,4) & right(cstr(apintCntMm + 100),2))
					
				'(空行挿入)
				apSortNo = apSortNo + 1						'店舗毎の出力順
				if afInsWork(1,0,apSortNo) = false then
					exit function
				end if	
					
			end if 
					
			'月ｶｳﾝﾄup
			if apintCntMm = 12 then 
				apintCntMm = 1 
			else
				apintCntMm = apintCntMm + 1		
			end if
						
		next
				
		'(店舗計挿入)
		apSortNo = apSortNo + 1								'店舗毎の出力順
		if afInsWork(2,0,apSortNo) = false then
			exit function
		end if		

	end if 
	
	'ﾃﾞｰﾀﾍﾞｰｽ接続解除
	call cfCloseDatabase
	
	afSetWorkf = true

end function
%>

<%
function afInsWork(pMode,pCnt,pSortNo)
'************************************************************************
'*  関数名　　: afInsWork 
'*  版数　　　: 001
'*  機能概要　: ﾜｰｸ更新
'*  引数　　　: pMode:0:ｶﾚﾝﾄ行,1:空行,apintCnt:ｶｳﾝﾀ
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/10/15 Ver 001 版数を001とする  by にしむら
'*  更新履歴　: 2010/03/12 Rev 10.3.12 SQL修正：総合計取得処理削除、SVF化対応 by 宮本
'************************************************************************
dim apintCnt		'ｶｳﾝﾀ
dim agstrSQL
Dim xKikan1
Dim xKikan2
	
	afInsWork = false
	
	xKikan1 = left(agstrMonthFrom,4) & "年" &  right(agstrMonthFrom,2) & "月" & " ～ " & left(agstrMonthTo,4) & "年" &  right(agstrMonthTo,2) & "月"
	xKikan2 = "(" & left(agstrDateH_F,4) & "年" & mid(agstrDateH_F,6,2) & "月" & right(agstrDateH_F,2) & "日" & " ～ " & left(agstrDateH_T,4) & "年" & mid(agstrDateH_T,6,2) & "月" & right(agstrDateH_T,2) & "日" & ")"
	
	agstrSql = "INSERT INTO SVA_月別予算実績表"
	agstrSql = agstrSql & "(SESSIONID,作成日時,企業CD,企業CDL,企業名称L,店舗CD,NO,店舗名称,企業名称R,年,月,検索条件"
	agstrSql = agstrSql & ",予算客数,予算客単価,予算金額"
	agstrSql = agstrSql & ",実績客数,実績客数予算比,実績客単価,実績金額"
	agstrSql = agstrSql & ",実績金額予算比,実績日平均客数,実績日平均金額"
	agstrSql = agstrSql & ",前年実績客数,前年実績客数前年比,前年実績客単価"
	agstrSql = agstrSql & ",前年実績金額,前年実績金額前年比"
	agstrSql = agstrSql & ",対象期間1,対象期間2,売上件数)"
	agstrSql = agstrSql & " VALUES("
		
	select case pMode
	'(ｶﾚﾝﾄ行)
	case 0
	
		agstrSql = agstrSql & "'" & agstrSessionID & "'"
		agstrSql = agstrSql & ",'" & agstrSystemDate & "'"
		agstrSql = agstrSql & "," & apstrKigyoCdLoop
'企業CDLがNULLの場合、企業CDL,企業名称LはNULL	
		if  (agstrTblData(12,pCnt) <> "") Then
			agstrSql = agstrSql & "," & agstrTblData(12,pCnt)		
			agstrSql = agstrSql & ",'" & agstrTblData(13,pCnt) & "'"				
		else
			agstrSql = agstrSql & ", NULL"
			agstrSql = agstrSql & ", NULL"
		end if
		agstrSql = agstrSql & "," & aplngTenp
		agstrSql = agstrSql & "," & pSortNo
		agstrSql = agstrSql & ",'" & apstrTenp & "'"
'企業名称RがNULLの場合、企業名称RはNULL	
		if  (agstrTblData(14,pCnt) <> "") Then
			agstrSql = agstrSql & ",'" & agstrTblData(14,pCnt) & "'"		
		else
			agstrSql = agstrSql & ", NULL"
		end if
		'-----終了年、且つ、開始年と終了年が異なる場合
		if cint(agintNendoFlg) = 1 then
			agstrSql = agstrSql & "," & cint(left(agstrDateN_T,4))
		else
			agstrSql = agstrSql & "," & cint(left(agstrDateN_F,4))
		end if 
		agstrSql = agstrSql & "," & cint(right(apintYm,2))
		agstrSql = agstrSql & "," & agintSort
		'予算客数
		agstrSql = agstrSql & "," & agstrTblData(5,pCnt)
		'予算客単価(予算金額/予算客数)
		if agstrTblData(5,pCnt) = "0" then
			agstrSql = agstrSql & ",0"
		else
			agstrSql = agstrSql & "," & round(ccur(agstrTblData(6,pCnt)) / ccur(agstrTblData(5,pCnt)))
		end if
		'予算金額
		agstrSql = agstrSql & "," & agstrTblData(6,pCnt)
		'実績客数
		agstrSql = agstrSql & "," & agstrTblData(7,pCnt)
		'客数予算比(実績客数/予算客数)
		if agstrTblData(5,pCnt) = "0" then
			agstrSql = agstrSql & ",0"
		else
			agstrSql = agstrSql & "," & round(ccur(agstrTblData(7,pCnt)) / ccur(agstrTblData(5,pCnt)) * 1000,0)/1000
		end if
		'実績客単価(実績金額/実績客数)
		if agstrTblData(7,pCnt) = "0" then
			agstrSql = agstrSql & ",0"
		else
			agstrSql = agstrSql & "," & round(ccur(agstrTblData(8,pCnt)) / ccur(agstrTblData(7,pCnt)))
		end if
		'実績金額
		agstrSql = agstrSql & "," & agstrTblData(8,pCnt)
		'実績金額予算比(実績金額/予算金額)
		if agstrTblData(6,pCnt) = "0" then
			agstrSql = agstrSql & ",0"
		else
			agstrSql = agstrSql & "," & round(ccur(agstrTblData(8,pCnt)) / ccur(agstrTblData(6,pCnt)) * 1000,0)/1000
		end if
		if agstrTblData(11,pCnt) = "0" then
			agstrSql = agstrSql & ",0,0"
		else
			'実績日平均客数(実績客数/その月の日数)
			agstrSql = agstrSql & "," & round(ccur(agstrTblData(7,pCnt)) / ccur(agstrTblData(11,pCnt)))
			'実績日平均金額(実績金額/その月の日数)
			agstrSql = agstrSql & "," & round(ccur(agstrTblData(8,pCnt)) / ccur(agstrTblData(11,pCnt)))
		end if 
		'前年実績客数
		agstrSql = agstrSql & "," & agstrTblData(9,pCnt)
		'客数前年比(実績客数/前年実績客数)
		if agstrTblData(9,pCnt) = "0" then
			agstrSql = agstrSql & ",0"
		else
			agstrSql = agstrSql & "," & round(ccur(agstrTblData(7,pCnt)) / ccur(agstrTblData(9,pCnt)) * 1000,0)/1000
		end if
		'前年実績客単価(前年実績金額/前年実績客数)
		if agstrTblData(9,pCnt) = "0" then
			agstrSql = agstrSql & ",0"
		else
			agstrSql = agstrSql & "," & round(ccur(agstrTblData(10,pCnt)) / ccur(agstrTblData(9,pCnt)))
		end if
		'前年実績金額
		agstrSql = agstrSql & "," & agstrTblData(10,pCnt)
		'前年実績金額前年比(実績金額/前年実績金額)
		if agstrTblData(10,pCnt) = "0" then
			agstrSql = agstrSql & ",0"
		else
			agstrSql = agstrSql & "," & round(ccur(agstrTblData(8,pCnt)) / ccur(agstrTblData(10,pCnt)) * 1000,0)/1000
		end if
		'対象期間1,対象期間2
		agstrSql = agstrSql & ",'" & xKikan1 & "','" & xKikan2 & "'"
		'売上件数
		agstrSql = agstrSql & "," & agstrTblData(11,pCnt)
		agstrSql = agstrSql & ")"
	
	'(空行)
	case 1
	
		agstrSql = agstrSql & "'" & agstrSessionID & "'"
		agstrSql = agstrSql & ",'" & agstrSystemDate & "'"
		agstrSql = agstrSql & "," & apstrKigyoCdLoop
'企業CDLがNULLの場合、企業CDL,企業名称LはNULL	
		if  (agstrTblData(12,pCnt) <> "") Then
			agstrSql = agstrSql & "," & agstrTblData(12,pCnt)		
			agstrSql = agstrSql & ",'" & agstrTblData(13,pCnt) & "'"				
		else
			agstrSql = agstrSql & ", NULL"
			agstrSql = agstrSql & ", NULL"
		end if
		agstrSql = agstrSql & "," & aplngTenp
		agstrSql = agstrSql & "," & pSortNo
		agstrSql = agstrSql & ",'" & apstrTenp & "'"
'企業名称RがNULLの場合、企業名称RはNULL	
		if  (agstrTblData(14,pCnt) <> "") Then
			agstrSql = agstrSql & ",'" & agstrTblData(14,pCnt) & "'"		
		else
			agstrSql = agstrSql & ", NULL"
		end if
		agstrSql = agstrSql & "," & cint(left(agstrDateN_F,4))
		agstrSql = agstrSql & "," & cint(right(apintYm,2))
		agstrSql = agstrSql & "," & agintSort
		'予算客数～前年実績金額前年比
		for apintCnt = 1 to 15 step 1
			agstrSql = agstrSql & ",0"
		next 
		agstrSql = agstrSql & ",'" & xKikan1 & "','" & xKikan2 & "'"
		'売上件数
		agstrSql = agstrSql & ",0"
		agstrSql = agstrSql & ")"

	'(店舗合計)
	case 2
	
		agstrSql = agstrSql & "'" & agstrSessionID & "'"
		agstrSql = agstrSql & ",'" & agstrSystemDate & "'"
		agstrSql = agstrSql & "," & apstrKigyoCdLoop
'企業CDLがNULLの場合、企業CDL,企業名称LはNULL	
		if  (agstrTblData(12,pCnt) <> "") Then
			agstrSql = agstrSql & "," & agstrTblData(12,pCnt)		
			agstrSql = agstrSql & ",'" & agstrTblData(13,pCnt) & "'"				
		else
			agstrSql = agstrSql & ", NULL"
			agstrSql = agstrSql & ", NULL"
		end if
		agstrSql = agstrSql & "," & aplngTenp
		agstrSql = agstrSql & "," & pSortNo
		agstrSql = agstrSql & ",'" & apstrTenp & "'"
'企業名称RがNULLの場合、企業名称RはNULL	
		if  (agstrTblData(14,pCnt) <> "") Then
			agstrSql = agstrSql & ",'" & agstrTblData(14,pCnt) & "'"		
		else
			agstrSql = agstrSql & ", NULL"
		end if
		agstrSql = agstrSql & "," & cint(left(agstrDateN_F,4))
		agstrSql = agstrSql & "," & 99
		agstrSql = agstrSql & "," & agintSort
		'予算客数
		agstrSql = agstrSql & "," & apcurKei(1)
		'予算客単価(予算金額/予算客数)
		if apcurKei(1) = 0 then
			agstrSql = agstrSql & ",0"
		else
			agstrSql = agstrSql & "," & round(apcurKei(2) / apcurKei(1))
		end if
		'予算金額
		agstrSql = agstrSql & "," & apcurKei(2)
		'実績客数
		agstrSql = agstrSql & "," & apcurKei(3)
		'客数予算比(実績客数/予算客数)
		if apcurKei(1) = 0 then
			agstrSql = agstrSql & ",0"
		else
			agstrSql = agstrSql & "," & round(apcurKei(3) / apcurKei(1) * 1000,0)/1000
		end if
		'実績客単価(実績金額/実績客数)
		if apcurKei(3) = 0 then
			agstrSql = agstrSql & ",0"
		else
			agstrSql = agstrSql & "," & round(apcurKei(4) / apcurKei(3))
		end if
		'実績金額
		agstrSql = agstrSql & "," & apcurKei(4)
		'実績金額予算比(実績金額/予算金額)
		if apcurKei(2) = 0 then
			agstrSql = agstrSql & ",0"
		else
			agstrSql = agstrSql & "," & round(apcurKei(4) / apcurKei(2) * 1000,0)/1000
		end if
		if apcurKei(7) = 0 then
			agstrSql = agstrSql & ",0,0"
		else
			'実績日平均客数(実績客数/その月の日数)
			agstrSql = agstrSql & "," & round(apcurKei(3) / apcurKei(7))
			'実績日平均金額(実績金額/その月の日数)
			agstrSql = agstrSql & "," & round(apcurKei(4) / apcurKei(7))
		end if 
		'前年実績客数
		agstrSql = agstrSql & "," & apcurKei(5)
		'客数前年比(実績客数/前年実績客数)
		if apcurKei(5) = 0 then
			agstrSql = agstrSql & ",0"
		else
			agstrSql = agstrSql & "," & round(apcurKei(3) / apcurKei(5) * 1000,0)/1000
		end if
		'前年実績客単価(前年実績金額/前年実績客数)
		if apcurKei(5) = 0 then
			agstrSql = agstrSql & ",0"
		else
			agstrSql = agstrSql & "," & round(apcurKei(6) / apcurKei(5))
		end if
		'前年実績金額
		agstrSql = agstrSql & "," & apcurKei(6)
		'前年実績金額前年比(実績金額/前年実績金額)
		if apcurKei(6) = 0 then
			agstrSql = agstrSql & ",0"
		else
			agstrSql = agstrSql & "," & round(apcurKei(4) / apcurKei(6) * 1000,0)/1000
		end if		
		agstrSql = agstrSql & ",'" & xKikan1 & "','" & xKikan2 & "'"
		'売上件数
		agstrSql = agstrSql & "," & apcurKei(7)
		agstrSql = agstrSql & ")"

	end select
	
	'SQL実行
	if cfExecSql(agstrSql) = false then 
		apintError = SQL_NG
		call csOutputLogTxt(Err.Number,"afInsWork(craw.asp):" & Err.Description & "【SQL】" & agstrSql, "Error", "gar210")
		exit function
	end if
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'■集計■
	if pMode = 0 then			'ｶﾚﾝﾄ行出力時のみ集計
	
		for apintCnt = 1 to 7 step 1
				
			'店舗計(予算客数～前年金額・売上件数)
			apcurKei(apintCnt) = apcurKei(apintCnt) + ccur(agstrTblData(4 + apintCnt,pCnt))	
			
		next 
	
	end if 
	
	afInsWork = true	
		
end function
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
'*  更新履歴　: 2010/03/12 Rev 10.3.12 新規作成 by 宮本
'************************************************************************
	Dim xSql
	Dim xlngDataCnt
	Dim xarrDataTbl()
	
	afInsertWkDataSummary = False

On Error Resume Next
	
		'ﾃﾞｰﾀﾍﾞｰｽ接続
	if cfConnectDatabase = false then
		exit function
	end if

	xSql = ""
	xSql = xSql & " SELECT NO,月 "
	xSql = xSql & " FROM SVA_月別予算実績表 "
	xSql = xSql & " WHERE SESSIONID = '" & SESSION.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & agstrSystemDate & "'"
	xSql = xSql & "   AND 月 BETWEEN 1 AND 12"
	xSql = xSql & "   AND 店舗CD <> 99999"
	xSql = xSql & " GROUP BY NO,月"

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xlngDataCnt, xarrDataTbl, false)
		Case SQL_NG
			'エラー
		    apintError = 99
			Call csOutputLogTxt(err.number, "afInsertWkDataSummary(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar210")
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し
			apintError = SQL_DATA_NONE
			Exit Function
	End Select
	
	xSql = ""
	xSql = xSql & "INSERT INTO SVA_月別予算実績表"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , NO"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , 企業名称R"
	xSql = xSql & "     , 年"
	xSql = xSql & "     , 月"
	xSql = xSql & "     , 検索条件"
	xSql = xSql & "     , 予算客数"
	xSql = xSql & "     , 予算客単価"
	xSql = xSql & "     , 予算金額"
	xSql = xSql & "     , 実績客数"
	xSql = xSql & "     , 実績客数予算比"
	xSql = xSql & "     , 実績客単価"
	xSql = xSql & "     , 実績金額"
	xSql = xSql & "     , 実績金額予算比"
	xSql = xSql & "     , 実績日平均客数"
	xSql = xSql & "     , 実績日平均金額"
	xSql = xSql & "     , 前年実績客数"
	xSql = xSql & "     , 前年実績客数前年比"
	xSql = xSql & "     , 前年実績客単価"
	xSql = xSql & "     , 前年実績金額"
	xSql = xSql & "     , 前年実績金額前年比"
	xSql = xSql & "     , 対象期間1"
	xSql = xSql & "     , 対象期間2"
	xSql = xSql & "     , 売上件数 ) "
	'月別or客数・金額なしの場合
	if xlngDataCnt = 12 then
		xSql = xSql & "SELECT SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "     , 99999999 AS 企業CD"
		'企業が複数の場合は企業で絞らない
		If apintKigyoCdLoopCnt = 1 Then
			xSql = xSql & "     , 企業CDL"
			xSql = xSql & "     , 企業名称L"
		Else
			xSql = xSql & "     , NULL"
			xSql = xSql & "     , NULL"
		End If
		'店舗名に『総合計』表示
		xSql = xSql & "     , 99999 AS 店舗CD"
		if xlngDataCnt = 12 then
			'月別or客数・金額なしの場合
			xSql = xSql & "     , NO"
		end if
		xSql = xSql & "     , '' AS 店舗名称"
		If apblnFlgOutputSumKigyo Then
			'企業Rを非表示
			xSql = xSql & "     , NULL"
		Else
			'企業Rを通常表示
			xSql = xSql & "     , 企業名称R"
		End If
		xSql = xSql & "     , 年"
		xSql = xSql & "     , 月"
		xSql = xSql & "     , 検索条件"
		xSql = xSql & "     , SUM(予算客数) AS 予算客数"
		xSql = xSql & "     , CASE WHEN SUM(予算客数) = 0 THEN 0 ELSE ROUND(SUM(予算金額)/SUM(予算客数),0) END AS 予算客単価"
		xSql = xSql & "     , SUM(予算金額) AS 予算金額"
		xSql = xSql & "     , SUM(実績客数) AS 実績客数"
		xSql = xSql & "     , CASE WHEN SUM(予算客数) = 0 THEN 0 ELSE ROUND(SUM(実績客数)/SUM(予算客数) * 1000,0)/1000 END AS 実績客数予算比"
		xSql = xSql & "     , CASE WHEN SUM(実績客数) = 0 THEN 0 ELSE ROUND(SUM(実績金額)/SUM(実績客数),0) END AS 実績客単価"
		xSql = xSql & "     , SUM(実績金額) AS 実績金額"
		xSql = xSql & "     , CASE WHEN SUM(予算金額) = 0 THEN 0 ELSE ROUND(SUM(実績金額)/SUM(予算金額) * 1000,0)/1000 END AS 実績金額予算比"
		xSql = xSql & "     , CASE WHEN SUM(売上件数) = 0 THEN 0 ELSE ROUND(SUM(実績客数)/SUM(売上件数),0) END AS 実績日平均客数"
		xSql = xSql & "     , CASE WHEN SUM(売上件数) = 0 THEN 0 ELSE ROUND(SUM(実績金額)/SUM(売上件数),0) END AS 実績日平均金額"
		xSql = xSql & "     , SUM(前年実績客数) AS 前年実績客数"
		xSql = xSql & "     , CASE WHEN SUM(前年実績客数) = 0 THEN 0 ELSE ROUND(SUM(実績客数)/SUM(前年実績客数) * 1000,0)/1000 END AS 前年実績客数前年比"
		xSql = xSql & "     , CASE WHEN SUM(前年実績客数) = 0 THEN 0 ELSE ROUND(SUM(前年実績金額)/SUM(前年実績客数),0) END AS 前年実績客単価"
		xSql = xSql & "     , SUM(前年実績金額) AS 前年実績金額"
		xSql = xSql & "     , CASE WHEN SUM(前年実績金額) = 0 THEN 0 ELSE ROUND(SUM(実績金額)/SUM(前年実績金額) * 1000,0)/1000 END AS 前年実績金額前年比"
		xSql = xSql & "     , 対象期間1"
		xSql = xSql & "     , 対象期間2"
		xSql = xSql & "     , SUM(売上件数) AS 売上件数"
		xSql = xSql & "  FROM SVA_月別予算実績表"
		xSql = xSql & " WHERE SESSIONID = '" & SESSION.SessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & agstrSystemDate & "'"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       SESSIONID"
		xSql = xSql & "     , 作成日時"
		'企業が複数の場合は企業で絞らない
		If apintKigyoCdLoopCnt = 1 Then
			xSql = xSql & "     , 企業CDL"
			xSql = xSql & "     , 企業名称L"
		End If
		xSql = xSql & "     , NO"
		If Not apblnFlgOutputSumKigyo Then
			xSql = xSql & "     , 企業名称R"
		End If
		xSql = xSql & "     , 年"
		xSql = xSql & "     , 月"
		xSql = xSql & "     , 検索条件"
		xSql = xSql & "     , 対象期間1"
		xSql = xSql & "     , 対象期間2"
	'実績客数、実績金額
	'客数or金額でorderし最後に合計行を取得
	else
		xSql = xSql & "SELECT *"
		xSql = xSql & " FROM ("
		xSql = xSql & "SELECT SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "     , 企業CD"
		'企業が複数の場合は企業で絞らない
		If apintKigyoCdLoopCnt = 1 Then
			xSql = xSql & "     , 企業CDL"
			xSql = xSql & "     , 企業名称L"
		Else
			xSql = xSql & "     , NULL"
			xSql = xSql & "     , NULL"
		End If
		xSql = xSql & "     , 店舗CD"
		'実績客数
		if agintSort = 2 then
			xSql = xSql & "     , row_number() over(order by 実績客数 desc) as NO"
		elseif agintSort = 3 then
			xSql = xSql & "     , row_number() over(order by 実績金額 desc) as NO"
		end if
		xSql = xSql & "     , 店舗名称"
		If apblnFlgOutputSumKigyo Then
			'企業Rを非表示
			xSql = xSql & "     , NULL"
		Else
			'企業Rを通常表示
			xSql = xSql & "     , 企業名称R"
		End If
		xSql = xSql & "     , 年"
		xSql = xSql & "     , 月"
		xSql = xSql & "     , 検索条件"
		xSql = xSql & "     , 予算客数"
		xSql = xSql & "     , 予算客単価"
		xSql = xSql & "     , 予算金額"
		xSql = xSql & "     , 実績客数"
		xSql = xSql & "     , 実績客数予算比"
		xSql = xSql & "     , 実績客単価"
		xSql = xSql & "     , 実績金額"
		xSql = xSql & "     , 実績金額予算比"
		xSql = xSql & "     , 実績日平均客数"
		xSql = xSql & "     , 実績日平均金額"
		xSql = xSql & "     , 前年実績客数"
		xSql = xSql & "     , 前年実績客数前年比"
		xSql = xSql & "     , 前年実績客単価"
		xSql = xSql & "     , 前年実績金額"
		xSql = xSql & "     , 前年実績金額前年比"
		xSql = xSql & "     , 対象期間1"
		xSql = xSql & "     , 対象期間2"
		xSql = xSql & "     , 売上件数"
		xSql = xSql & "  FROM ("
		xSql = xSql & "SELECT SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "     , 99999999 AS 企業CD"
		'企業が複数の場合は企業で絞らない
		If apintKigyoCdLoopCnt = 1 Then
			xSql = xSql & "     , 企業CDL"
			xSql = xSql & "     , 企業名称L"
		Else
			xSql = xSql & "     , NULL"
			xSql = xSql & "     , NULL"
		End If
		'店舗名に『総合計』表示
		xSql = xSql & "     , 99999 AS 店舗CD"
		if agintSort = 1 then
			'月順の場合
			xSql = xSql & "     , NO"
		end if
		xSql = xSql & "     , '' AS 店舗名称"
		If apblnFlgOutputSumKigyo Then
			'企業Rを非表示
			xSql = xSql & "     , NULL"
		Else
			'企業Rを通常表示
			xSql = xSql & "     , 企業名称R"
		End If
		xSql = xSql & "     , 年"
		xSql = xSql & "     , 月"
		xSql = xSql & "     , 検索条件"
		xSql = xSql & "     , SUM(予算客数) AS 予算客数"
		xSql = xSql & "     , CASE WHEN SUM(予算客数) = 0 THEN 0 ELSE ROUND(SUM(予算金額)/SUM(予算客数),0) END AS 予算客単価"
		xSql = xSql & "     , SUM(予算金額) AS 予算金額"
		xSql = xSql & "     , SUM(実績客数) AS 実績客数"
		xSql = xSql & "     , CASE WHEN SUM(予算客数) = 0 THEN 0 ELSE ROUND(SUM(実績客数)/SUM(予算客数) * 1000,0)/1000 END AS 実績客数予算比"
		xSql = xSql & "     , CASE WHEN SUM(実績客数) = 0 THEN 0 ELSE ROUND(SUM(実績金額)/SUM(実績客数),0) END AS 実績客単価"
		xSql = xSql & "     , SUM(実績金額) AS 実績金額"
		xSql = xSql & "     , CASE WHEN SUM(予算金額) = 0 THEN 0 ELSE ROUND(SUM(実績金額)/SUM(予算金額) * 1000,0)/1000 END AS 実績金額予算比"
		xSql = xSql & "     , CASE WHEN SUM(売上件数) = 0 THEN 0 ELSE ROUND(SUM(実績客数)/SUM(売上件数),0) END AS 実績日平均客数"
		xSql = xSql & "     , CASE WHEN SUM(売上件数) = 0 THEN 0 ELSE ROUND(SUM(実績金額)/SUM(売上件数),0) END AS 実績日平均金額"
		xSql = xSql & "     , SUM(前年実績客数) AS 前年実績客数"
		xSql = xSql & "     , CASE WHEN SUM(前年実績客数) = 0 THEN 0 ELSE ROUND(SUM(実績客数)/SUM(前年実績客数) * 1000,0)/1000 END AS 前年実績客数前年比"
		xSql = xSql & "     , CASE WHEN SUM(前年実績客数) = 0 THEN 0 ELSE ROUND(SUM(前年実績金額)/SUM(前年実績客数),0) END AS 前年実績客単価"
		xSql = xSql & "     , SUM(前年実績金額) AS 前年実績金額"
		xSql = xSql & "     , CASE WHEN SUM(前年実績金額) = 0 THEN 0 ELSE ROUND(SUM(実績金額)/SUM(前年実績金額) * 1000,0)/1000 END AS 前年実績金額前年比"
		xSql = xSql & "     , 対象期間1"
		xSql = xSql & "     , 対象期間2"
		xSql = xSql & "     , SUM(売上件数) AS 売上件数"
		xSql = xSql & "  FROM SVA_月別予算実績表"
		xSql = xSql & " WHERE SESSIONID = '" & SESSION.SessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & agstrSystemDate & "'"
		xSql = xSql & "   AND 月 BETWEEN 1 AND 12"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       SESSIONID"
		xSql = xSql & "     , 作成日時"
		'企業が複数の場合は企業で絞らない
		If apintKigyoCdLoopCnt = 1 Then
			xSql = xSql & "     , 企業CDL"
			xSql = xSql & "     , 企業名称L"
		End If
		If Not apblnFlgOutputSumKigyo Then
			xSql = xSql & "     , 企業名称R"
		End If
		xSql = xSql & "     , 年"
		xSql = xSql & "     , 月"
		xSql = xSql & "     , 検索条件"
		xSql = xSql & "     , 対象期間1"
		xSql = xSql & "     , 対象期間2"
		xSql = xSql & "      ) A"
		xSql = xSql & " UNION ALL"
		xSql = xSql & " SELECT *"
		xSql = xSql & " FROM ("
		xSql = xSql & " SELECT SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "     , 企業CD"
		'企業が複数の場合は企業で絞らない
		If apintKigyoCdLoopCnt = 1 Then
			xSql = xSql & "     , 企業CDL"
			xSql = xSql & "     , 企業名称L"
		Else
			xSql = xSql & "     , NULL"
			xSql = xSql & "     , NULL"
		End If
		xSql = xSql & "     , 店舗CD"
		xSql = xSql & "     , 13 as NO"
		xSql = xSql & "     , 店舗名称"
		If apblnFlgOutputSumKigyo Then
			'企業Rを非表示
			xSql = xSql & "     , NULL"
		Else
			'企業Rを通常表示
			xSql = xSql & "     , 企業名称R"
		End If
		xSql = xSql & "     , 年"
		xSql = xSql & "     , 月"
		xSql = xSql & "     , 検索条件"
		xSql = xSql & "     , 予算客数"
		xSql = xSql & "     , 予算客単価"
		xSql = xSql & "     , 予算金額"
		xSql = xSql & "     , 実績客数"
		xSql = xSql & "     , 実績客数予算比"
		xSql = xSql & "     , 実績客単価"
		xSql = xSql & "     , 実績金額"
		xSql = xSql & "     , 実績金額予算比"
		xSql = xSql & "     , 実績日平均客数"
		xSql = xSql & "     , 実績日平均金額"
		xSql = xSql & "     , 前年実績客数"
		xSql = xSql & "     , 前年実績客数前年比"
		xSql = xSql & "     , 前年実績客単価"
		xSql = xSql & "     , 前年実績金額"
		xSql = xSql & "     , 前年実績金額前年比"
		xSql = xSql & "     , 対象期間1"
		xSql = xSql & "     , 対象期間2"
		xSql = xSql & "     , 売上件数"
		xSql = xSql & "  FROM ("
		xSql = xSql & "SELECT SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "     , 99999999 AS 企業CD"
		'企業が複数の場合は企業で絞らない
		If apintKigyoCdLoopCnt = 1 Then
			xSql = xSql & "     , 企業CDL"
			xSql = xSql & "     , 企業名称L"
		Else
			xSql = xSql & "     , NULL"
			xSql = xSql & "     , NULL"
		End If
		'店舗名に『総合計』表示
		xSql = xSql & "     , 99999 AS 店舗CD"
		xSql = xSql & "     , '' AS 店舗名称"
		If apblnFlgOutputSumKigyo Then
			'企業Rを非表示
			xSql = xSql & "     , NULL"
		Else
			'企業Rを通常表示
			xSql = xSql & "     , 企業名称R"
		End If
		xSql = xSql & "     , 年"
		xSql = xSql & "     , 月"
		xSql = xSql & "     , 検索条件"
		xSql = xSql & "     , SUM(予算客数) AS 予算客数"
		xSql = xSql & "     , CASE WHEN SUM(予算客数) = 0 THEN 0 ELSE ROUND(SUM(予算金額)/SUM(予算客数),0) END AS 予算客単価"
		xSql = xSql & "     , SUM(予算金額) AS 予算金額"
		xSql = xSql & "     , SUM(実績客数) AS 実績客数"
		xSql = xSql & "     , CASE WHEN SUM(予算客数) = 0 THEN 0 ELSE ROUND(SUM(実績客数)/SUM(予算客数) * 1000,0)/1000 END AS 実績客数予算比"
		xSql = xSql & "     , CASE WHEN SUM(実績客数) = 0 THEN 0 ELSE ROUND(SUM(実績金額)/SUM(実績客数),0) END AS 実績客単価"
		xSql = xSql & "     , SUM(実績金額) AS 実績金額"
		xSql = xSql & "     , CASE WHEN SUM(予算金額) = 0 THEN 0 ELSE ROUND(SUM(実績金額)/SUM(予算金額) * 1000,0)/1000 END AS 実績金額予算比"
		xSql = xSql & "     , CASE WHEN SUM(売上件数) = 0 THEN 0 ELSE ROUND(SUM(実績客数)/SUM(売上件数),0) END AS 実績日平均客数"
		xSql = xSql & "     , CASE WHEN SUM(売上件数) = 0 THEN 0 ELSE ROUND(SUM(実績金額)/SUM(売上件数),0) END AS 実績日平均金額"
		xSql = xSql & "     , SUM(前年実績客数) AS 前年実績客数"
		xSql = xSql & "     , CASE WHEN SUM(前年実績客数) = 0 THEN 0 ELSE ROUND(SUM(実績客数)/SUM(前年実績客数) * 1000,0)/1000 END AS 前年実績客数前年比"
		xSql = xSql & "     , CASE WHEN SUM(前年実績客数) = 0 THEN 0 ELSE ROUND(SUM(前年実績金額)/SUM(前年実績客数),0) END AS 前年実績客単価"
		xSql = xSql & "     , SUM(前年実績金額) AS 前年実績金額"
		xSql = xSql & "     , CASE WHEN SUM(前年実績金額) = 0 THEN 0 ELSE ROUND(SUM(実績金額)/SUM(前年実績金額) * 1000,0)/1000 END AS 前年実績金額前年比"
		xSql = xSql & "     , 対象期間1"
		xSql = xSql & "     , 対象期間2"
		xSql = xSql & "     , SUM(売上件数) AS 売上件数"
		xSql = xSql & "  FROM SVA_月別予算実績表"
		xSql = xSql & " WHERE SESSIONID = '" & SESSION.SessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & agstrSystemDate & "'"
		xSql = xSql & "   AND 月 = 99"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       SESSIONID"
		xSql = xSql & "     , 作成日時"
		'企業が複数の場合は企業で絞らない
		If apintKigyoCdLoopCnt = 1 Then
			xSql = xSql & "     , 企業CDL"
			xSql = xSql & "     , 企業名称L"
		End If
		If Not apblnFlgOutputSumKigyo Then
			xSql = xSql & "     , 企業名称R"
		End If
		xSql = xSql & "     , 年"
		xSql = xSql & "     , 月"
		xSql = xSql & "     , 検索条件"
		xSql = xSql & "     , 対象期間1"
		xSql = xSql & "     , 対象期間2"
		xSql = xSql & "      ) B"
		xSql = xSql & "    ) C"
		xSql = xSql & "  ) D"
	end if 

	'SQL実行
	if cfExecSql(xSql) = false then 
		apintError = SQL_NG
		call csOutputLogTxt(Err.Number,"afInsWork(craw.asp):" & Err.Description & "【SQL】" & agstrSql, "Error", "gar210")
		exit function
	end if
	
	'ﾃﾞｰﾀﾍﾞｰｽ接続解除
	call cfCloseDatabase
	
	If err <> 0 Then
		'エラー
	    apintError = 99
		Call csOutputLogTxt(err.number, "afInsertWkDataSummary(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar210")
		Exit Function
	End If
	
	afInsertWkDataSummary = True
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
'*  更新履歴　: 2010/03/12 Rev 10.3.12 新規作成 by 宮本
'************************************************************************
	Dim xSql
	Dim xstrTitle
	Dim apstrSelTenpo
	Dim apstrSelTenpo_Array
	
	afInsertWkData_Graph = False

On Error Resume Next
	

	'グラフタイトル(店舗名称)設定
	apstrSelTenpo	= replace(Request("selTenpo")," ","")
	'(店舗起動)
	if apstrSelTenpo="" then
		apstrSelTenpo	= Session("wk_BrcCD")
	end if 
	apstrSelTenpo_Array  = split(cstr(apstrSelTenpo),",",-1,1)
	
	'(全店舗選択)
	if apstrSelTenpo = "NOSELECT" or left(apstrSelTenpo,2) = "0," then
		agstrGrfTitle = " 【全店舗合計】"
	'(複数店舗選択)
	elseif ubound(apstrSelTenpo_Array) > 0 then
		agstrGrfTitle = " 【合計】"
	else
		'店舗名称取得
		if (afGetTenpo(apstrSelTenpo)=false) then
			exit Function
		end if
		if agstrGrfTitle <> "" and isnull(agstrGrfTitle) = false then
			agstrGrfTitle = " 【" + agstrGrfTitle + "】"
		end if 
	end if 

	'グラフヘッダに表示する検索条件文字列の生成－追加 --------------------

	'対象年月
	agstrSearch = agintYear & "年　"

	'ｿｰﾄ順
	Select Case cstr(agintSort)		
	case "1"	'月順
		agstrSearch = agstrSearch & "(月順)"
	case "2"	'客数順
		agstrSearch = agstrSearch & "(客数順)"
	case "3"	'金額順
		agstrSearch = agstrSearch & "(金額順)"
	end select			
	
	agstrGrfTitle = agstrGrfTitle & agstrSearch
	
	'グラフタイトルを設定
	xstrTitle = ""
	xstrTitle = "予 算 実 績 表（月別）" + agstrGrfTitle

	'ﾃﾞｰﾀﾍﾞｰｽ接続
	if cfConnectDatabase = false then
		exit function
	end if
	
	'SQL作成
	xSql = ""
	xSql = xSql & "INSERT INTO SVA_G月別予算実績表"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , NO"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , タイトル"
	xSql = xSql & "     , 月"
	xSql = xSql & "     , 予算客数"
	xSql = xSql & "     , 予算金額"
	xSql = xSql & "     , 実績客数"
	xSql = xSql & "     , 実績金額"
	xSql = xSql & "     , 前年実績客数"
	xSql = xSql & "     , 前年実績金額 ) "
	xSql = xSql & "SELECT SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , NO"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , '" & xstrTitle & "'"
	xSql = xSql & "     , 月"
	xSql = xSql & "     , 予算客数"
	xSql = xSql & "     , 予算金額"
	xSql = xSql & "     , 実績客数"
	xSql = xSql & "     , 実績金額"
	xSql = xSql & "     , 前年実績客数"
	xSql = xSql & "     , 前年実績金額"
	xSql = xSql & "  FROM SVA_月別予算実績表"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & agstrSystemDate & "'"
	xSql = xSql & "   AND 店舗CD  <> 99999"
	'SQL実行
	if cfExecSql(xSql) = false then 
		apintError = SQL_NG
		call csOutputLogTxt(Err.Number,"afInsWork(craw.asp):" & Err.Description & "【SQL】" & agstrSql, "Error", "gar210")
		exit function
	end if
	
	'ﾃﾞｰﾀﾍﾞｰｽ接続解除
	call cfCloseDatabase

	If err <> 0 Then
		'エラー
	    apintError = 99
		Call csOutputLogTxt(err.number, "afInsertWkData_Graph(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar210")
		Exit Function
	End If
	
	afInsertWkData_Graph = True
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
'*  更新履歴　: 2010/03/12 Rev 10.3.12 新規作成 by 宮本
'************************************************************************
	Dim xSql
	Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afGraphHTML = False
	
	'グラフデータ抽出用SQL
	'グラフの表示は月を基本とする
	xSql = ""
	xSql = xSql & "SELECT タイトル, CONVERT(VARCHAR,月) + '月' AS 月, SUM(予算客数) AS 予算客数, SUM(予算金額) AS 予算金額"
	xSql = xSql & "     , SUM(実績客数) AS 実績客数, SUM(実績金額) AS 実績金額"
	xSql = xSql & "     , SUM(前年実績客数) AS 前年実績客数, SUM(前年実績金額) AS 前年実績金額"
'	if agintSort = 1 then
		'月順の場合
		xSql = xSql & "		, [NO]"
'	end if
	xSql = xSql & "  FROM SVA_G月別予算実績表"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrSystemDate & "'"
	xSql = xSql & " GROUP BY タイトル, 月"
'	if agintSort = 1 then
		'月順の場合
		xSql = xSql & " , NO"
		xSql = xSql & " HAVING NO <= 12"'合計行以外
		xSql = xSql & " ORDER BY NO"
'	elseif agintSort = 2 then
		'客順の場合
'		xSql = xSql & " HAVING 月 <= 12"'合計行以外
'		xSql = xSql & " ORDER BY 実績客数 desc"
'	else
		'金額順の場合
'		xSql = xSql & " HAVING 月 <= 12"'合計行以外
'		xSql = xSql & " ORDER BY 実績金額 desc"
'	end if

	'グラフデータの存在チェック
	Select Case csIsReportDataExist(xSql, True)
		Case SQL_NG
			'SQLエラー
			apintError = 99
			Call csOutputLogTxt(err.number, "afGraphHTML(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar210")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			apintError = SQL_DATA_NONE
			Exit Function
	End Select
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gar210g.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, agstrSystemDate)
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
'*  更新履歴　: 2010/03/12 Rev 10.3.12 新規作成 by 宮本
'************************************************************************
	Dim xSql
	Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afReportHTML = False
	
	
	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー"
	xSql = xSql & "  FROM SVA_月別予算実績表"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrSystemDate & "'"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , NO"
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, True)
		Case SQL_NG
			'SQLエラー
			apintError = 99
			Call csOutputLogTxt(err.number, "afReportHTML(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar210")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			apintError = SQL_DATA_NONE
			Exit Function
	End Select
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gar210.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, agstrSystemDate)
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
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview(3);")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afReportHTML = True
End Function
%>

<%
sub asSetKensaku()
'************************************************************************
'*  関数名　　: asSetKensaku
'*  版数　　　: 001
'*  機能概要　: 検索結果を画面に表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/18 Ver 001 版数を001とする  by にしむら
'*  更新履歴　: 2010/03/12 Rev 10.3.12 SELECT文変更 by 宮本
'************************************************************************
	dim asintCnt
	dim asintCnt2
	dim asstrResultFlg
	dim asstrlinkHtml
	dim asstrPara0
	dim asstrPara1
	dim asstrPara2
	dim asstrPara3
	dim asstrText(15)		'1～15：予算客数～前年比
	dim agstrSQL
	'------------------------2001/11/13 宮城 合計の表示
	Dim apstrGoukeiTbl() '合計
	
On error Resume next
	
	redim preserve apstrGoukeiTbl(15,0)
	
	'操作監視履歴(検索終了)
	if PG_KANSHI="ON" then
		call cfSrchWriteEndLog(false,agstrSysDate)
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
%>
<!--HTML作成 -->
<body onload="ajPrevOn();">
	<table width=100% height=100% align=center>
	<tbody>
	<tr><td WIDTH="30px">
	
		<!--左画面-->
		<div id="Layer_Left" style="position:absolute; width:100%; height:100%; z-index:1; left: 5px; top: 5px;">
		<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
		<tbody>
		
			<!--月-->
			<tr height=35px>
				<TD align="center" bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP><FONT color="white">月</FONT></TD>
			</tr>
<%
		'-----ﾜｰｸ抽出SQL作成
'		agstrSQL = "SELECT * FROM SVA_月別予算実績表"
		agstrSQL = "SELECT"
		agstrSQL = agstrSQL & " SESSIONID"
		agstrSQL = agstrSQL & ",作成日時"
		agstrSQL = agstrSQL & ",企業CD"
		agstrSQL = agstrSQL & ",店舗CD"
		agstrSQL = agstrSQL & ",NO"
		agstrSQL = agstrSQL & ",NULL AS 企業名称 "
		agstrSQL = agstrSQL & ",店舗名称"
		agstrSQL = agstrSQL & ",年"
		agstrSQL = agstrSQL & ",月"
		agstrSQL = agstrSQL & ",検索条件"
		agstrSQL = agstrSQL & ",予算客数"
		agstrSQL = agstrSQL & ",予算客単価"
		agstrSQL = agstrSQL & ",予算金額"
		agstrSQL = agstrSQL & ",実績客数"
		agstrSQL = agstrSQL & ",実績客数予算比"
		agstrSQL = agstrSQL & ",実績客単価"
		agstrSQL = agstrSQL & ",実績金額"
		agstrSQL = agstrSQL & ",実績金額予算比"
		agstrSQL = agstrSQL & ",実績日平均客数"
		agstrSQL = agstrSQL & ",実績日平均金額"
		agstrSQL = agstrSQL & ",前年実績客数"
		agstrSQL = agstrSQL & ",前年実績客数前年比"
		agstrSQL = agstrSQL & ",前年実績客単価"
		agstrSQL = agstrSQL & ",前年実績金額"
		agstrSQL = agstrSQL & ",前年実績金額前年比"
		agstrSQL = agstrSQL & ",対象期間1"
		agstrSQL = agstrSQL & ",対象期間2"
		agstrSQL = agstrSQL & " FROM SVA_月別予算実績表"
		agstrSQL = agstrSQL & " WHERE SESSIONID = '" & agstrSessionID & "'"
		agstrSQL = agstrSQL & " AND 作成日時 = '" & agstrSystemDate & "'"
		agstrSQL = agstrSQL & " AND 企業CD = " & apstrKigyoCdLoop
		agstrSQL = agstrSQL & " ORDER BY 企業CD,店舗CD,NO"
			
		'-----ﾜｰｸの取得
		asstrResultFlg = cfMkArraySearchData(agstrSQL,aglngTotalData,agstrTblData,True)
			
		for asintCnt = 1 to 12 
			
			'-----ﾃﾞｰﾀがある時予算実績表(日別)にﾘﾝｸ
			if ccur(agstrTblData(10,asintCnt-1)) <> 0 or ccur(agstrTblData(12,asintCnt-1)) <> 0 _
					 or ccur(agstrTblData(13,asintCnt-1)) <> 0  or ccur(agstrTblData(16,asintCnt-1)) <> 0 _
					 or ccur(agstrTblData(20,asintCnt-1)) <> 0  or ccur(agstrTblData(23,asintCnt-1)) <> 0 then
				
				Select Case Right(Session("PROCID"),1)
				Case "0"
					'★ 通常企業 ★
					'店舗CD
					asstrPara1 = "'" & right("0000" & agstrTblData(3,asintCnt-1),4) & "'"	
				Case "1","3"
					'★ ｻﾞｰ企業 ★,★ SVR ★
					'企業CD+店舗CD
					asstrPara1 = "'" & right("00000000" & agstrTblData(2,asintCnt-1),8) & right("0000" & agstrTblData(3,asintCnt-1),4) & "'"
				End Select
				
				'店舗名称
				asstrPara2 = "'" & agstrTblData(6,asintCnt-1) & "'"
				'年月
				if cint(agstrTblData(8,asintCnt-1)) >= cint(right(agstrDateN_F,2)) then
					asstrPara3 = "'" & agstrTblData(7,asintCnt-1) & right("00" & agstrTblData(8,asintCnt-1),2) & "'"
				else
					asstrPara3 = "'" & cstr(cint(agstrTblData(7,asintCnt-1)) + 1) & right("00" & agstrTblData(8,asintCnt-1),2) & "'"
				end if 
				'ﾘﾝｸHTML作成
				'asstrlinkHtml = "<A href=javascript:parent.fraTitle.asOpenWin(" & asstrPara1 & "," & asstrPara2 & "," & asstrPara3 & ");>" & agstrTblData(8,asintCnt-1) & "</A>"
				
				'----2008/05/08 姫原修正
				asstrlinkHtml = "<A href=javascript:parent.fraTitle.asOpenWin(" & asstrPara1 & "," & asstrPara2 & "," & asstrPara3 & "," & cint(Request("rdoUriage"))-1 & ");>" & agstrTblData(8,asintCnt-1) & "</A>"
				
			else
				asstrlinkHtml = agstrTblData(8,asintCnt-1)
			end if 
%>	
			<tr height=17px>
			    <TD align="right" bgColor="<% = SELL_TABLE_FIELD %>" NOWRAP width="5%">
					<% = asstrlinkHtml %>
				</TD>
			</tr>
<%		
		next 
%>		
			<tr height=17px>
			    <TD align="right" bgColor="<% = SELL_TABLE_FIELD %>" NOWRAP width="5%">合計
				</TD>
			</tr>
			
		<!--</form>-->
		</tbody>
		</table>
		</div>
	
	</td>
	<td WIDTH="1050px">
	
		<!--右画面-->
		<div id="Layer_Right" style="position:absolute; width:100%; height:100%; overflow: auto; z-index:1; left: 36px; top: 5px;">
		<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
		<tbody>
		
		<!--ﾍｯﾀﾞｰ部-->
		<tr height=17px align="center">
			<TD bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP colspan="3"><font color="white">予算</font></TD>
			<TD bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP colspan="7"><font color="white">実績</font></TD>
			<TD bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP colspan="5"><font color="white">前年実績</font></TD>
		</tr>
		<tr height=17px>
			<TD align="center" bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="50px"><font color="white">客数</font></TD>
			<TD align="center" bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="50px"><font color="white">客単価</font></TD>
			<TD align="center" bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="80px"><font color="white">金額</font></TD>
			<TD align="center" bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="50px"><font color="white">客数</font></TD>
			<TD align="center" bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="50px"><font color="white">予算比</font></TD>
			<TD align="center" bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="50px"><font color="white">客単価</font></TD>
			<TD align="center" bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="80px"><font color="white">金額</font></TD>
			<TD align="center" bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="50px"><font color="white">予算比</font></TD>
			<TD align="center" bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="80px"><font color="white">日平均客数</font></TD>
			<TD align="center" bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="80px"><font color="white">日平均金額</font></TD>
			<TD align="center" bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="50px"><font color="white">客数</font></TD>
			<TD align="center" bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="50px"><font color="white">前年比</font></TD>
			<TD align="center" bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="50px"><font color="white">客単価</font></TD>
			<TD align="center" bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="80px"><font color="white">金額</font></TD>
			<TD align="center" bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="50px"><font color="white">前年比</font></TD>
		</tr>
		
		
<%		for asintCnt = 1 to 13 %>
		
		<tr height=17px>
		
<%			for asintCnt2 = 1 to 15 step 1
				
				if (isnull(agstrTblData(9+asintCnt2,asintCnt-1)) = true or agstrTblData(9+asintCnt2,asintCnt-1) = "") then'or '_
					'	asintCnt = 13 and (asintCnt2 = 5 or asintCnt2 = 8 or asintCnt2 = 12 or asintCnt2 = 15) then
					'全角ｽﾍﾟｰｽ
					asstrText(asintCnt2) = cfSetSpace("")
				else
	'				if asintCnt <> 14 then
						select case asintCnt2
					
						case 5,8,12,15
							'##0.0%にﾌｫｰﾏｯﾄ
							asstrText(asintCnt2) = FormatNumber(agstrTblData(9+asintCnt2,asintCnt-1)*100,1,,-1) & "%"
						case else
							'#,###,##0にﾌｫｰﾏｯﾄ
							asstrText(asintCnt2) = FormatNumber(agstrTblData(9+asintCnt2,asintCnt-1),0,,-1)
							'合計
							apstrGoukeiTbl(asintCnt2,0) = ccur(apstrGoukeiTbl(asintCnt2,0)) + ccur(agstrTblData(9+asintCnt2,asintCnt-1))
						end select
	'				else
	'					select case asintCnt2
	'					case 5
	'						if apstrGoukeiTbl(1,0) <> 0 then 
							'##0.0%にﾌｫｰﾏｯﾄ
	'						asstrText(asintCnt2) = formatpercent(ccur(apstrGoukeiTbl(4,0))/ccur(apstrGoukeiTbl(1,0)),1)
	'						end if
	'					case 6
							'#,###,##0にﾌｫｰﾏｯﾄ
	'						if apstrGoukeiTbl(4,0) <> 0 then 
	'						asstrText(asintCnt2) = FormatNumber(round(ccur(apstrGoukeiTbl(7,0))/ccur(apstrGoukeiTbl(4,0)),0),0,,-1)
	'						end if
	'					case 8
	'						if apstrGoukeiTbl(3,0) <> 0 then 
							 '##0.0%にﾌｫｰﾏｯﾄ
	'						asstrText(asintCnt2) = formatpercent(ccur(apstrGoukeiTbl(7,0))/ccur(apstrGoukeiTbl(3,0)),1)
	'						end if
	'					case 12
							'##0.0%にﾌｫｰﾏｯﾄ
	'						if apstrGoukeiTbl(11,0) <> 0 then 
	'						asstrText(asintCnt2) = formatpercent(ccur(apstrGoukeiTbl(4,0))/ccur(apstrGoukeiTbl(11,0)),1)
	'						end if
	'					case 13
							'#,###,##0にﾌｫｰﾏｯﾄ
	'						if apstrGoukeiTbl(11,0) <> 0 then 
	'						asstrText(asintCnt2) = FormatNumber(round(ccur(apstrGoukeiTbl(14,0))/ccur(apstrGoukeiTbl(11,0)),0),0,,-1)
	'						end if
	'					case 15
							'##0.0%にﾌｫｰﾏｯﾄ
	'						if apstrGoukeiTbl(14,0) <> 0 then 
							
	'						asstrText(asintCnt2) = formatpercent(ccur(apstrGoukeiTbl(7,0))/ccur(apstrGoukeiTbl(14,0)),1)
	'						end if
	'					case else
							'#,###,##0にﾌｫｰﾏｯﾄ
	'						asstrText(asintCnt2) = FormatNumber(apstrGoukeiTbl(asintCnt2,0),0,,-1)
	'					end select
	'				end if
				end if
				 
%>
			<TD align="right" bgColor="<% = SELL_TABLE_FIELD %>" NOWRAP><% = asstrText(asintCnt2) %></TD>

<%			next %>

		</tr>
<%		next %>
		</tbody>
		</table>
		</div>
	</td></tr></tbody></table>
</body>
</html>

<%			
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTLM文作成
'*  引数　　　: apintError(IN):SQL_DATA_NONE･･･ﾃﾞｰﾀ無し・SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/22 Ver 001 版数を001とする  by にしむら
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	if apintError=SQL_DATA_NONE then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,agstrSysDate)
		end if
	end if
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
	'エラー分別
	select case apintError
		Case 10
			apstrMsg = "対象日に相違があるため表示できません。"
		case SQL_DATA_NONE
			apstrMsg = "検索データはありませんでした"
		case SQL_NG
			apstrMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
		case SQL_DATA_DEL
			apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		case WORK_SET_ERR
			apstrMsg = "WKテーブルの作成に失敗しました"
		case else
			apstrMsg = "処理中にエラーが発生しました(管理者に問い合わせてください)"
	end select
	
	'HTML作成
%>
	<body onload="ajPrevOn();">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red" ><strong><% = apstrMsg%><strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
	
<%
end sub
%>
<%
function afGetTenpo(pTempcd)
'************************************************************************
'*  関数名　　: function afGetTenpo(pTempcd) 
'*  版数　　　: 001
'*  機能概要　: 選択店舗ﾃﾞｰﾀ取得
'*  引数　　　: pTempcd:選択店舗cd
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/10 Ver 001 版数を001とする  by にしむら
'************************************************************************
Dim apstrSql		'SQL文
Dim xTempcd 
Dim xKigyoCd

	afGetTenpo = false

	Select Case Right(Session("PROCID"), 1)
		Case "0"	'★通常機能
			xTempcd = pTempcd
			xKigyoCd = aglngKigyoCd
		Case "1","3"	'★ｼﾞｰ/SVR機能
			xTempcd = Right(pTempcd,4)
			xKigyoCd = LEFT(pTempcd,8)
	End Select

	apstrSql = "SELECT 店舗名称 FROM M_店舗" & _
			   " WHERE 店舗CD=" & xTempcd & " and 企業CD = " & xKigyoCd 
 
	Select Case cfGetSearchData(apstrSql,agstrGrfTitle,true)
	case SQL_NG
	'ｴﾗｰ
		apintError = SQL_NG
		call csOutputLogTxt(Err.Number,"afGetTenpo(craw.asp):" & Err.Description & "【SQL】" & apstrSql, "Error", "gar210")
		call asErrorHTML()
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		apintError = SQL_DATA_NONE
		call asErrorHTML()
		exit function
	case SQL_SUCCESS
	end select
	
	afGetTenpo = true

End function
%>

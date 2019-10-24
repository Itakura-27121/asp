<%@ Language=VBScript %>
<% option explicit%>
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>


<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#include FILE="../../common/CfxIE.inc"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名	: crw.asp
'*  版数		: 003
'*  機能概要	: 予算実績表(店舗別)の検索結果・帳票・グラフ表示
'*  備考		:
'*  更新履歴	: 2001/11/01 Ver 001 版数を001とする  by 宮城
'*				: 2008/04/04 Rev 8.4.4 [同日]表示、[総売上]表示機能追加 by 大庭
'*				: 2010/03/03 Rev 10.3.3 SVF化対応 by 宮本
'*				: Rev 11.9.28 新売上管理リリースに伴うバグ修正 by 鈴木
'************************************************************************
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
-->
</script>
<%
dim agstrSysDate				'ｼｽﾃﾑ日付（作成日時）
dim agstrSakuseiDate			'ｼｽﾃﾑ日付（操作ログ用）
Dim aglngKigyoCd				'所属企業コード
Dim apstrTenpoCd				'店舗CD
Dim apstrKigyoKbn				'企業区分
Dim agintJyoken					'検索条件
Dim apstrUriage                 '純売上 /総売上
Dim agintZennen                 '前年実績 (1;同日 2;同曜日)
Dim agstrNengetuFrom			'対象年月From
Dim agstrNengetuTo				'対象年月To
Dim apintDayPerPage             'グラフ表示
Dim agintSort					'ｿｰﾄ順
Dim agstrKessanD				'決算日
Dim agstrKessanM				'決算月
Dim agintNendoFlg				'年度ﾌﾗｸﾞ
Dim agintGetudoFlg				'月度ﾌﾗｸﾞ
Dim agintSyuS					'週初日
Dim agintSyuY					'週初曜日
Dim agstrLinkNendo			
Dim aglngPageTotal
Dim agstrDateF					'対象日FROM
Dim agstrDateT					'対象日TO
Dim agstrDateZF					'前年対象日FROM
Dim agstrDateZT					'前年対象日TO
Dim agstrTY
Dim agstrTM
Dim agstrTD
Dim agstrFY
Dim agstrFM
Dim agstrFD

Dim agstrSearch					'検索条件(グラフタイトル表示)

Dim agstrHeader					'対象日ﾍｯﾀﾞ
Dim agstrHeaderZ				'前年対象日ﾍｯﾀﾞ
Dim agstrSql					'SQL文
Dim agintGoukeiFLG				'合計ﾌﾗｸﾞ
Dim agintEditFlg				'表示方法
Dim aglngTotalData
Dim agstrTblData()

Const HYOUJI_KENSU = 10
Dim agblnResultFlg
Dim aglngRcdNum

Dim apintError					'ｴﾗｰ処理ｺｰﾄﾞ

'ループ処理用変数
Dim apstrKigyoCdLoop			'ﾙｰﾌﾟ処理内企業CD
Dim apstrTenpoCdCSVLoop			'ﾙｰﾌﾟ処理内店舗CDCSV
Dim apintKigyoCdLoopCnt			'企業CDﾙｰﾌﾟの回数 - 1
Dim aparrKigyoLoopDataTbl		'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoCSVLoopDataTbl	'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列

Dim apstrKitenbi				'基点日	

Dim apblnFlgTenpoNoSelect

Dim apblnFlgOutputSumKigyo		'企業総合計出力フラグ
Dim apblnFlgOutputSumTenpo		'店舗総合計出力フラグ

Dim agDataNon					'検索データなしカウント

Dim agstrKigyoCd
Dim agstrTenpoCd

call asMain

Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/01 Ver 001 版数を001とする  by 宮城
'*  更新履歴　: 2008/04/04 Rev 8.4.4 [同日]表示、[総売上]表示機能追加 by 大庭
'*  更新履歴　: 2010/03/03 Rev 10.3.3 SVF化対応 by 宮本
'************************************************************************
	
	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆
	
	'企業CD
	aglngKigyoCd		= Trim(CStr(Request("hidKigyoCd")))
	'企業区分
	apstrKigyoKbn		= Trim(CStr(Request("wk_ComType")))
	'店舗CD
	apstrTenpoCd		= Trim(CStr(Session("wk_BrcCD")))
	'ｿｰﾄ順
	agintSort			= CInt(Trim(CStr(Request("rdoSort"))))
	'表示方法	
	agintEditFlg		= CInt(Trim(CStr(Request("hidEditFlg"))))
	'日付表示範囲
	agintJyoken         = CInt(Trim(CStr(Request("rdoJyoken"))))
	'前年実績
	If CStr(Request("rdoZennen")) = "" Then
		agintZennen         = ""
	Else
		agintZennen         = CInt(Trim(CStr(Request("rdoZennen"))))
	End If
	'売上金額
	if cint(Request("rdoUriage")) = 1 then
		apstrUriage = "純売上"
	else
		apstrUriage = "総売上"
	end if
	'グラフ表示
	apintDayPerPage     = CInt(Trim(CStr(Request("selDayPerPage"))))	'1頁表示日数(グラフのみ利用)
	'基点日
	apstrKitenbi        = Request("hidKitenbi")
	
	'DB接続
	Call cfConnectDatabase
	
	'操作監視履歴(検索開始)
	agstrSakuseiDate = cfSetDatetime()
	If agintEditFlg <> 1 then
		if PG_KANSHI="ON" then
			call cfSrchWriteLog(False,agstrSakuseiDate)
		end if
	end if

	If Not (agintEditFlg = 1 AND request("hidnextpage") <> 0) then
		'処理対象企業CD、店舗の設定
		Call afSetOutputKigyoTenpo
	end if
	
	if request("hidWkTime")="" then
		agstrSysDate = cfSetDatetime() 'ｼｽﾃﾑ日付	
	else
		agstrSysDate = request("hidWkTime")
	end if

'	if (agintEditFlg = "3") then 
		'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
		'call csClrRPTSTATUS()
		'帳票作成処理開始ﾒｯｾｰｼﾞ表示
		'call csSetRPTSTATUS()
'	end if	
	
	select case agintjyoken
	case 1		'年度指定
		agstrNengetuFrom = Request("TaisyoFrom_Year")
		agstrNengetuTo = Request("TaisyoTo_Year")
		agstrTY = Request("TaisyoTo_Year")
		agstrTM = 0
		agstrTD = 0
		agstrFY = Request("TaisyoFrom_Year")
		agstrFM = 0
		agstrFD = 0
	case 2		'月度指定
		agstrNengetuFrom = Request("TaisyoFrom_Year") & "/" & Request("TaisyoFrom_Month")
		agstrNengetuTo = Request("TaisyoTo_Year") & "/" & Request("TaisyoTo_Month")
		agstrTY = Request("TaisyoTo_Year")
		agstrTM = Request("TaisyoTo_Month")
		agstrTD = 0
		agstrFY = Request("TaisyoFrom_Year")
		agstrFM = Request("TaisyoFrom_Month")
		agstrFD = 0
	case 3		'日指定
		agstrNengetuFrom = Request("TaisyoFrom_Year") & "/" & Request("TaisyoFrom_Month") & "/" & Request("TaisyoFrom_Day")
		agstrNengetuTo = Request("TaisyoTo_Year") & "/" & Request("TaisyoTo_Month") & "/" & Request("TaisyoTo_Day")
		agstrTY = Request("TaisyoTo_Year")
		agstrTM = Request("TaisyoTo_Month")
		agstrTD = Request("TaisyoTo_Day")
		agstrFY = Request("TaisyoFrom_Year")
		agstrFM = Request("TaisyoFrom_Month")
		agstrFD = Request("TaisyoFrom_Day")
	end select
	
	'日付ﾃﾞｰﾀｹﾞｯﾄ
	if  (afGetHiduke=false) then
		Call cfCloseDatabase
		call asErrorHTML()
		exit sub
	end if
	
	'初回検索、グラフ、プレビュー時はﾜｰｸを作成する
	If Not (agintEditFlg = 1 AND request("hidnextpage") <> 0) then
		If (afInsertWkData() = False) Then
			Call cfCloseDatabase
			call asErrorHTML()
			exit sub
		end if	
	
		'「グラフ」押下時
		If agintEditFlg = 2 then
			'グラフ用のﾜｰｸを作成する
			If (afInsertWkData_Graph=false) then
				call asErrorHTML() 
				exit sub
			End If
		End If
	End If
		
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'DB接続解除
	Call cfCloseDatabase
	
	'----------------------------------------------
	'　帳票出力処理
	'----------------------------------------------
	'検索結果表示
	select case agintEditFlg
	case 1	
		'「検索」押下時
		call asEditHTML
		
	case 2
		'「グラフ」押下時
		If (afGraphHTML = False) Then
			Call asErrorHTML()
			Exit Sub
		End If

		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(true,agstrSakuseiDate)
		end if
				
	case 3	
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
'*  関数名　　: Sub afSetOutputKigyoTenpo() 
'*  版数　　　: 001
'*  機能概要　: 出力対象企業の設定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2010/03/03 Rev 10.3.3 新規作成  by 宮本
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xJdx
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim xarrTempTenpos
	Dim xstrReqSelKigyoCSV	'前画面選択企業CDのCSV
	Dim xstrReqSelTenpoCSV	'前画面選択店舗CDのCSV(ｼﾞｰｻﾞｰSVRの場合は企業CD+店舗CD)
		
'On Error Resume Next
	
	afSetOutputKigyoTenpo = False
	
	'合計出力フラグ、店舗選択フラグを初期化
	apblnFlgOutputSumKigyo   = False
	apblnFlgOutputSumTenpo   = False
	apblnFlgTenpoNoSelect    = False
	
	'前画面入力値を取得
	'企業CD
	xstrReqSelKigyoCSV = Replace(CStr(Request("selKigyo")), " ", "")
	'店舗CD
	xstrReqSelTenpoCSV = Replace(CStr(Request("hidAllKigyoCd")), " ", "")
	
	'全店舗分のCSV文字列を取得する
	apblnFlgTenpoNoSelect  = True
	If Not cfGetTenpoCSV(aglngKigyoCd, Session("LogonId"), 0, Right(Session("PROCID"),1), xstrReqSelTenpoCSV, True, True, "", false) Then
		Call csOutputLogTxt(err.number, "asMain(crw.asp):店舗CSV取得ｴﾗｰ", "Error", "gar230")
		apintError = SQL_NG
		Exit Function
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
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, false)	
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afSetOutputKigyoTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar230")
			apintError = 99
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintError = 0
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
		
	afSetOutputKigyoTenpo = True
	
End Function
%>

<%
Function afGetHiduke
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 対象日付・前年日付ｹﾞｯﾄ
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/11/01 Ver 001 版数を001とする  by 宮城
'*  更新履歴　: 2008/04/04 Rev 8.4.4 [同日]表示、[総売上]表示機能追加 by 大庭
'************************************************************************
	Dim apstrLink
	Dim apintTemp
	Dim apintSyuSDate
	Dim apstrKessanDate
	Dim apstrSyuCdF
	Dim apstrSyuCdT
	Dim apintYoubicdF
	Dim apintYoubicdT
	Dim apintCnt
	Dim apstrYoubiNM
	Dim apintinterval
	Dim apintYearCnt
	
	afGetHiduke = false
	
'	agstrSysDate = left(cfSetDatetime(),10) 'ｼｽﾃﾑ日付	
	
	'決算月・決算日・週初日・週初曜日・月度ﾌﾗｸﾞ・年度ﾌﾗｸﾞを抽出
	agstrKessanD = Request("hidKessanD")
	agstrKessanM = Request("hidKessanM")
	agintNendoFlg = Request("hidNendoFlg")
	agintGetudoFlg = Request("hidGetudoFlg")
	agintSyuS = Request("hidSyuS")
	agintSyuY = Request("hidSyuY")
	
	select case agintjyoken
	case 1
		'年度対象期間取得
		call csChangeNendo(agstrNengetuFrom,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg,agstrDateF,apintTemp)
		call csChangeNendo(agstrNengetuTo,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg,apintTemp,agstrDateT)
		'前年度対象期間取得
		call csChangeNendo(cint(clng(agstrNengetuFrom) - 1),agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg,agstrDateZF,apintTemp)
		call csChangeNendo(cint(clng(agstrNengetuTo) - 1),agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg,apintTemp,agstrDateZT)
		'ヘッダー
		if agstrNengetuFrom = agstrNengetuTo then
			agstrHeader = cstr(agstrNengetuFrom) & "年度"
		else 
			agstrHeader = cstr(agstrNengetuFrom) & "年度" & "  ～  " & cstr(agstrNengetuTo) & "年度" 			
		end if
		'SYS日付と比較
		'if agstrDateT > agstrSysDate then
		'	agstrDateT = agstrSysDate
		'end if		
		
		agstrHeader = agstrHeader & "     " & cstr(left(agstrDateF,4)) & "年" & cstr(mid(agstrDateF,6,2)) & "月" & cstr(right(agstrDateF,2)) & "日" & _
						"  ～  " & cstr(left(agstrDateT,4)) & "年" & cstr(mid(agstrDateT,6,2)) & "月" & cstr(right(agstrDateT,2)) & "日" 
		'検索年度セット
		agstrDateF = agstrNengetuFrom
		agstrDateT = agstrNengetuTo
		agstrDateZF = cint(clng(agstrNengetuFrom) - 1)
		agstrDateZT = cint(clng(agstrNengetuTo) - 1)
		'リンク用
		agstrLinkNendo = agstrNengetuFrom
	case 2
		'月度対象期間取得
		call csGetGetudoDate(agstrNengetuFrom,agstrKessanD,agintGetudoFlg,agstrDateF,apintTemp)
		call csGetGetudoDate(agstrNengetuTo,agstrKessanD,agintGetudoFlg,apintTemp,agstrDateT)
		'前年月度期間取得
		call csGetGetudoDate(format(dateadd("yyyy",-1,agstrNengetuFrom),"yyyy/mm"),agstrKessanD,agintGetudoFlg,agstrDateZF,apintTemp)
		call csGetGetudoDate(format(dateadd("yyyy",-1,agstrNengetuTo),"yyyy/mm"),agstrKessanD,agintGetudoFlg,apintTemp,agstrDateZT)		
		'SYS日付と比較
		'if agstrDateT > agstrSysDate then 
		'	agstrDateT = agstrSysDate
		'end if
		'ヘッダー
		if agstrNengetuFrom = agstrNengetuTo then
			agstrHeader = cstr(left(agstrNengetuFrom,4)) & "年" & cstr(right(agstrNengetuFrom,2)) & "月度"
		else
			agstrHeader = cstr(left(agstrNengetuFrom,4)) & "年" & cstr(right(agstrNengetuFrom,2)) & "月度" & _
						    "  ～  " & cstr(left(agstrNengetuTo,4)) & "年" & cstr(right(agstrNengetuTo,2)) & "月度"
		end if		
		agstrHeader = agstrHeader & "     " & cstr(left(agstrDateF,4)) & "年" & cstr(mid(agstrDateF,6,2)) & "月" & _
					    cstr(right(agstrDateF,2)) & "日" & _
						"  ～  " & cstr(left(agstrDateT,4)) & "年" & cstr(mid(agstrDateT,6,2)) & "月" & cstr(right(agstrDateT,2)) & "日" 
		'検索月度セット
		agstrDateF = agstrNengetuFrom
		agstrDateT = agstrNengetuTo
		agstrDateZF = format(dateadd("yyyy",-1,agstrNengetuFrom),"yyyy/mm")
		agstrDateZT = format(dateadd("yyyy",-1,agstrNengetuTo),"yyyy/mm")
		'リンク用
		agstrLinkNendo = year(agstrNengetuFrom) & "/" & right("00" & month(agstrNengetuFrom),2)
	case 3
	
		'同曜日
		if agintZennen = 2 then
			'決算月日取得 mm/dd
			apstrKessanDate = cstr(agstrKessanM) & "/" & cstr(agstrKessanD)
			'当年週CD&曜日区分取得from
			apstrSyuCdF = cfGetWeekCd(agstrNengetuFrom,agintSyuY, agintSyuS,apstrKessanDate,agintNendoFlg, agintGetudoFlg)
			apintYoubicdF = weekday(agstrNengetuFrom)

			'週CDから前年対象日付を取得from
			apintSyuSDate = cstr(clng(left(apstrSyuCdF,4))-1) & "/" & cstr(agintSyuS)
			apintSyuSDate = afGetChangeSyucd(agintSyuY,apintSyuSDate,right(apstrSyuCdF,2))	
			'当年指定曜日と週初曜日の間隔を取得
			apintinterval = cint(apintYoubicdF) - cint(agintSyuY)
			if apintinterval <> 0 then
				if apintinterval > 0 then
					apintinterval = apintinterval
				else
					apintinterval = cint(apintinterval) + 7
				end if
			end if
			'前年対象日付FROM
			agstrDateZF = format(dateadd("d",apintinterval,cdate(apintSyuSDate)),"yyyy/mm/dd")
			'対象From～Toの間隔取得
			apintinterval = DateDiff("d",agstrNengetuFrom,agstrNengetuTo)
			'前年Fromに上記間隔プラスして前年To取得
			agstrDateZT = DateADD("d",apintinterval,agstrDateZF)
					
	'------2002/09/27 miyagi 近似日で算出するように変更
			if datediff("d",agstrNengetuFrom,dateadd("yyyy",1,agstrDateZF)) >= 4 or _
			   datediff("d",agstrNengetuFrom,dateadd("yyyy",1,agstrDateZF)) <= -4 then 
				if agstrNengetuFrom > agstrDateZF then
					agstrDateZF = dateadd("d",7,agstrDateZF)
					agstrDateZT = dateadd("d",7,agstrDateZT)
				else
					agstrDateZF = dateadd("d",-7,agstrDateZF)
					agstrDateZT = dateadd("d",-7,agstrDateZT)
				end if
			end if
	'------End
		else
		'同日
			'対象From～Toの間隔取得
			apintinterval = DateDiff("d",agstrNengetuFrom,agstrNengetuTo)
			'前年From(1年前の同日)		
			agstrDateZF = dateadd("yyyy",-1,agstrNengetuFrom)
			'前年Fromに上記間隔プラスして前年To取得
			agstrDateZT = DateADD("d",apintinterval,agstrDateZF)
		
		end if
		
		
		'ヘッダー
		if agstrNengetuFrom = agstrNengetuTo then
			apstrYoubiNM = format(agstrNengetuFrom,"aaa")
			agstrHeader = cstr(left(agstrNengetuFrom,4)) & "年" & cstr(mid(agstrNengetuFrom,6,2)) & "月" & cstr(right(agstrNengetuFrom,2)) & "日" & "（" & cstr(apstrYoubiNM) &"）" 
		else
			agstrHeader = cstr(left(agstrNengetuFrom,4)) & "年" & cstr(mid(agstrNengetuFrom,6,2)) & "月" & cstr(right(agstrNengetuFrom,2)) & "日" & _
						    "  ～  " & cstr(left(agstrNengetuTo,4)) & "年" & cstr(mid(agstrNengetuTo,6,2)) & "月" & cstr(right(agstrNengetuTo,2)) & "日"
		end if
		'前年対象範囲ヘッダー
		agstrHeaderZ = right(agstrDateZF,5) & "  ～  " & right(agstrDateZT,5)
		
		'検索日セット
		agstrDateF = agstrNengetuFrom
		agstrDateT = agstrNengetuTo
		
		'リンク用
		Call csGetGetudo(agstrNengetuFrom,agstrKessanD,agintGetudoFlg,apstrLink)   '月度取得
		agstrLinkNendo = apstrLink
		
	end select
	
	
	afGetHiduke = true
	

end Function

function afGetChangeSyucd(xFirstWeekday,xFirstday,xSyucd)
'************************************************************************
'*  関数名　　: function afGetChangeSyucd() 
'*  版数　　　: 001
'*  機能概要　: 週CDから対象週の初日を取得
'*  引数　　　: xFirstWeekday:週初曜日(9),xFirstday:週初日(yyyy/mm/dd)
'*  引数　　　: xSyucd:週CD(99)
'*  戻り値　　: 対象週の初日(yyyy/mm/dd)
'*  備考　　　:
'*  更新履歴　: 2001/11/02 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintCnt
Dim apintinterval
Dim apstrDate
Dim apintidx

	apintidx = 0
	apstrDate = xFirstday
	
	apintidx = cint(cint(xSyucd)-1) * 7
	apstrDate = dateadd("d",apintidx,datevalue(apstrDate))
	
	apintCnt = weekday(cdate(format(apstrDate,"yyyy/mm/dd")))
	
	apintinterval = cint(apintCnt) - cint(xFirstWeekday)
	
	if apintinterval >= 0 then
		apintCnt = apintinterval
	else
		apintCnt = cint(apintinterval) + 7
	end if
	
	apstrDate = dateadd("d",-cint(apintCnt),cdate(apstrDate))	
	
	afGetChangeSyucd = format(apstrDate,"yyyy/mm/dd")
	
end function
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
'*  更新履歴  : 2010/03/03 Rev 10.3.3 新規作成  by 宮本
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xJdx
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L	'企業CDL
	Dim xstrItemKigyoNM_L	'企業名称L
	Dim xstrItemKigyoDisp_R	'企業名称R
	Dim xstrItemTenpoNM		'店舗名称
	Dim xlngJskTenpoCnt
	Dim xarrJskTenpoTbl()
	
	Dim xnumY_KyakusuSG		'予算客数総合計
	Dim xnumY_KingakuSG		'予算金額総合計
	Dim xnumJ_KyakusuSG		'実績客数総合計
	Dim xnumJ_KingakuSG		'実績金額総合計
	Dim xnumZJ_KyakusuSG	'前年客数総合計
	Dim xnumZJ_KingakuSG	'前年金額総合計
	Dim xnumYosanDaySG		'予算日数総合計
	Dim xnumJissekiDaySG	'実績日数総合計
	Dim xnumZennenDaySG		'前年日数総合計
		
	Dim xjudgeFlg			'インサート処理の有無を判断する
	
	afInsertWkData = False

On Error Resume Next
	
	'総合計変数初期化
	xnumY_KyakusuSG  = 0
	xnumY_KingakuSG  = 0
	xnumJ_KyakusuSG  = 0
	xnumJ_KingakuSG  = 0
	xnumZJ_KyakusuSG = 0
	xnumZJ_KingakuSG = 0
	xnumYosanDaySG   = 0
	xnumJissekiDaySG = 0
	xnumZennenDaySG  = 0
			
	'カウンタ初期化
	agDataNon = 0

	'▽▽▽▽ 企業毎ループここから ▽▽▽▽
	For xJdx = 0 To apintKigyoCdLoopCnt - 1
		
		'ﾌﾗｸﾞ初期化
		xjudgeFlg = 0
		
		'処理対象企業CD
		apstrKigyoCdLoop = aparrKigyoLoopDataTbl(xJdx)
		If Right(Session("PROCID"),1) <> "0" Then
			'処理対象店舗CD
			apstrTenpoCdCSVLoop = aparrTenpoCSVLoopDataTbl(xJdx)
		End If
		
		'----------------------------------------------
		'　帳票表示設定を取得
		'----------------------------------------------
		If Not cfGetRptDispConf(aglngKigyoCd, apstrTenpoCd, apstrKigyoKbn, "M_店舗", "企業CD", "店舗CD" _
							, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
							, xstrItemTenpoNM, False) Then
			'エラー
			apintError = 99
			Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gar230")
			Exit Function
		End If
	
		'----------------------------------------------
		'　対象データを取得
		'　　※ 同時に帳票表示名称も取得
		'　　※ 同時に閉店店舗も除外（実績・前年実績があるものは除外しない）
		'----------------------------------------------
		xSql = ""
		xSql = xSql & "SELECT A.* "
		xSql = xSql & "FROM ("		
		xSql = xSql & "SELECT M_店舗.企業CD"
		xSql = xSql & "     , M_店舗.店舗CD"
		xSql = xSql & "     , " & xstrItemTenpoNM     & " AS 店舗名称"
		xSql = xSql & "     , " & xstrItemKigyoCD_L   & " AS 企業CDL"
		xSql = xSql & "     , " & xstrItemKigyoNM_L   & " AS 企業名称L"
		xSql = xSql & "     , " & xstrItemKigyoDisp_R & " AS 企業名称R"
		'ソート順：SELECT
		If agintSort = 1 Then
			xSql = xSql & "     , M_店舗.業態CD"
			xSql = xSql & "     , M_業態.業態名称"
		Else
			xSql = xSql & "     , M_店舗.地区CD"
			xSql = xSql & "     , M_地区.地区名称"
		End If
		xSql = xSql & "     , CASE WHEN 予算.客数 IS NULL THEN 0 ELSE 予算.客数 END AS 予算客数"
		xSql = xSql & "     , CASE WHEN 予算.金額 IS NULL THEN 0 ELSE 予算.金額 END AS 予算金額"
		xSql = xSql & "     , CASE WHEN 予算.客単価 IS NULL THEN 0 ELSE 予算.客単価 END AS 予算客単価"
		xSql = xSql & "     , CASE WHEN 予算.日数 IS NULL THEN 0 ELSE 予算.日数 END AS 予算日数"
		xSql = xSql & "     , CASE WHEN 実績.客数 IS NULL THEN 0 ELSE 実績.客数 END AS 実績客数"
		xSql = xSql & "     , CASE WHEN 実績.金額 IS NULL THEN 0 ELSE 実績.金額 END AS 実績金額"
		xSql = xSql & "     , CASE WHEN 実績.客単価 IS NULL THEN 0 ELSE 実績.客単価 END AS 実績客単価"
		xSql = xSql & "     , CASE WHEN 実績.日数 IS NULL THEN 0 ELSE 実績.日数 END AS 実績日数"
		xSql = xSql & "     , CASE WHEN 前年.客数 IS NULL THEN 0 ELSE 前年.客数 END AS 前年客数"
		xSql = xSql & "     , CASE WHEN 前年.金額 IS NULL THEN 0 ELSE 前年.金額 END AS 前年金額"
		xSql = xSql & "     , CASE WHEN 前年.客単価 IS NULL THEN 0 ELSE 前年.客単価 END AS 前年客単価"
		xSql = xSql & "     , CASE WHEN 前年.日数 IS NULL THEN 0 ELSE 前年.日数 END AS 前年日数"
		xSql = xSql & "  FROM M_店舗"
		xSql = xSql & "  LEFT JOIN (SELECT 企業CD"
		xSql = xSql & "					 , 店舗CD"
		xSql = xSql & "					 , COUNT(企業CD) AS 日数"
		xSql = xSql & "					 , SUM(客数) AS 客数"
		xSql = xSql & "					 , SUM(金額) AS 金額"
		xSql = xSql & "					 , CASE WHEN SUM(金額) = 0 THEN 0 ELSE"
		xSql = xSql & "						CASE WHEN SUM(客数) = 0 THEN 0 ELSE"
		xSql = xSql & "						round(SUM(金額)/SUM(客数),0) END"
		xSql = xSql & "					   END AS 客単価"
		'検索条件：予算
		If agintJyoken = 1 Then
			xSql = xSql & "				FROM A_月別売上予算F"
			xSql = xSql & "				WHERE"
			xSql = xSql & "					売上年度 >= '" & agstrDateF & "' AND"
			xSql = xSql & "					売上年度 <= '" & agstrDateT & "'"
		ElseIf agintJyoken = 2 Then
			xSql = xSql & "				FROM A_月別売上予算F"
			xSql = xSql & "				WHERE"
			xSql = xSql & "					売上年月 >= '" & agstrDateF & "' AND"
			xSql = xSql & "					売上年月 <= '" & agstrDateT & "'"
		Else
			xSql = xSql & "				FROM A_日別売上予算F"
			xSql = xSql & "				WHERE"
			xSql = xSql & "					売上日 >= '" & agstrDateF & "' AND"
			xSql = xSql & "					売上日 <= '" & agstrDateT & "'"
		End If
		xSql = xSql & "				GROUP BY 企業CD,店舗CD) AS 予算 ON"
		xSql = xSql & "  M_店舗.企業CD = 予算.企業CD AND"
		xSql = xSql & "  M_店舗.店舗CD = 予算.店舗CD"
		xSql = xSql & "  LEFT JOIN (SELECT 企業CD"
		xSql = xSql & "					 , 店舗CD"
		xSql = xSql & "					 , COUNT(企業CD) AS 日数"
		xSql = xSql & "					 , SUM(客数) AS 客数"
		xSql = xSql & "					 , SUM(" & apstrUriage & ") AS 金額"
		xSql = xSql & "					 , CASE WHEN SUM(" & apstrUriage & ") = 0 THEN 0 ELSE"
		xSql = xSql & "						CASE WHEN SUM(客数) = 0 THEN 0 ELSE"
		xSql = xSql & "						round(SUM(" & apstrUriage & ")/SUM(客数),0) END"
		xSql = xSql & "					   END AS 客単価"
		'検索条件：実績
		If agintJyoken = 1 Then
			xSql = xSql & "				FROM A_月別売上F"
			xSql = xSql & "				WHERE"
			xSql = xSql & "					売上年度 >= '" & agstrDateF & "' AND"
			xSql = xSql & "					売上年度 <= '" & agstrDateT & "'"
		ElseIf agintJyoken = 2 Then
			xSql = xSql & "				FROM A_月別売上F"
			xSql = xSql & "				WHERE"
			xSql = xSql & "					売上年月 >= '" & agstrDateF & "' AND"
			xSql = xSql & "					売上年月 <= '" & agstrDateT & "'"
		Else
			xSql = xSql & "				FROM A_日別売上F"
			xSql = xSql & "				WHERE"
			xSql = xSql & "					売上日 >= '" & agstrDateF & "' AND"
			xSql = xSql & "					売上日 <= '" & agstrDateT & "'"
		End If
		xSql = xSql & "				GROUP BY 企業CD,店舗CD) AS 実績 ON"
		xSql = xSql & "  M_店舗.企業CD = 実績.企業CD AND"
		xSql = xSql & "  M_店舗.店舗CD = 実績.店舗CD"
		xSql = xSql & "  LEFT JOIN (SELECT 企業CD"
		xSql = xSql & "					 , 店舗CD"
		xSql = xSql & "					 , COUNT(企業CD) AS 日数"
		xSql = xSql & "					 , SUM(客数) AS 客数"
		xSql = xSql & "					 , SUM(" & apstrUriage & ") AS 金額"
		xSql = xSql & "					 , CASE WHEN SUM(" & apstrUriage & ") = 0 THEN 0 ELSE"
		xSql = xSql & "						CASE WHEN SUM(客数) = 0 THEN 0 ELSE"
		xSql = xSql & "						round(SUM(" & apstrUriage & ")/SUM(客数),0) END"
		xSql = xSql & "					   END AS 客単価"
		'検索条件：前年
		If agintJyoken = 1 Then
			xSql = xSql & "				FROM A_月別売上F"
			xSql = xSql & "				WHERE"
			xSql = xSql & "					売上年度 >= '" & agstrDateZF & "' AND"
			xSql = xSql & "					売上年度 <= '" & agstrDateZt & "'"
		ElseIf agintJyoken = 2 Then
			xSql = xSql & "				FROM A_月別売上F"
			xSql = xSql & "				WHERE"
			xSql = xSql & "					売上年月 >= '" & agstrDateZF & "' AND"
			xSql = xSql & "					売上年月 <= '" & agstrDateZt & "'"
		Else
			xSql = xSql & "				FROM A_日別売上F"
			xSql = xSql & "				WHERE"
			xSql = xSql & "					売上日 >= '" & agstrDateZF & "' AND"
			xSql = xSql & "					売上日 <= '" & agstrDateZt & "'"
		End If
		xSql = xSql & "				GROUP BY 企業CD,店舗CD) AS 前年 ON"
		xSql = xSql & "  M_店舗.企業CD = 前年.企業CD AND"
		xSql = xSql & "  M_店舗.店舗CD = 前年.店舗CD"
		'ソート順：FROM
		If agintSort = 1 Then
			xSql = xSql & "  LEFT JOIN M_業態 ON"
			xSql = xSql & "  M_店舗.企業CD = M_業態.企業CD AND"
			xSql = xSql & "  M_店舗.業態CD = M_業態.業態CD"
		Else
			xSql = xSql & "  LEFT JOIN M_地区 ON"
			xSql = xSql & "  M_店舗.企業CD = M_地区.企業CD AND"
			xSql = xSql & "  M_店舗.地区CD = M_地区.地区CD"
		End If
		xSql = xSql &    xstrJoinSql
		xSql = xSql & "	 INNER JOIN (SELECT M_店舗.企業CD"
		xSql = xSql & "			          , M_店舗.店舗CD"
		xSql = xSql & "				 FROM M_店舗"
		xSql = xSql & "				 LEFT JOIN M_店舗詳細"
		xSql = xSql & "				  ON M_店舗.企業CD = M_店舗詳細.企業CD"
		xSql = xSql & "				  AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xSql = xSql & "				 LEFT JOIN M_企業修正"
		xSql = xSql & "				  ON M_店舗.企業CD = M_企業修正.企業CD"
		xSql = xSql & "				 WHERE M_店舗.企業CD = " & apstrKigyoCdLoop  
		If Right(Session("PROCID"),1) <> "0" Then
			xSql = xSql & "				 AND M_店舗.店舗CD IN (" & apstrTenpoCdCSVLoop & ")"
		End If
		xSql = xSql & "				  AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xSql = xSql & "				       THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql & "					   ELSE '9999/99/99' END) >= '" & apstrKitenbi & "'"
		xSql = xSql & "				) WK_TBL"
		xSql = xSql & "	 ON WK_TBL.企業CD = WK_店舗.企業CD"
		xSql = xSql & "	 AND WK_TBL.店舗CD = WK_店舗.店舗CD"
		xSql = xSql & "	 WHERE"
		xSql = xSql & "		M_店舗.企業CD = CONVERT(varchar," & apstrKigyoCdLoop & ") AND M_店舗.店舗区分 = 0"
		If Right(Session("PROCID"),1) <> "0" Then
			xSql = xSql & "		AND M_店舗.店舗CD IN (" & apstrTenpoCdCSVLoop & ")"
		End If
		
		'----------------------------------------------
		'　閉店店舗で実績・前年実績があるものを取得
		'----------------------------------------------

		xSql = xSql & " UNION " 
		xSql = xSql & "SELECT M_店舗.企業CD"
		xSql = xSql & "     , M_店舗.店舗CD"
		xSql = xSql & "     , " & xstrItemTenpoNM     & " AS 店舗名称"
		xSql = xSql & "     , " & xstrItemKigyoCD_L   & " AS 企業CDL"
		xSql = xSql & "     , " & xstrItemKigyoNM_L   & " AS 企業名称L"
		xSql = xSql & "     , " & xstrItemKigyoDisp_R & " AS 企業名称R"
		'ソート順：SELECT
		If agintSort = 1 Then
			xSql = xSql & "     , M_店舗.業態CD"
			xSql = xSql & "     , M_業態.業態名称"
		Else
			xSql = xSql & "     , M_店舗.地区CD"
			xSql = xSql & "     , M_地区.地区名称"
		End If
		xSql = xSql & "     , CASE WHEN 予算.客数 IS NULL THEN 0 ELSE 予算.客数 END AS 予算客数"
		xSql = xSql & "     , CASE WHEN 予算.金額 IS NULL THEN 0 ELSE 予算.金額 END AS 予算金額"
		xSql = xSql & "     , CASE WHEN 予算.客単価 IS NULL THEN 0 ELSE 予算.客単価 END AS 予算客単価"
		xSql = xSql & "     , CASE WHEN 予算.日数 IS NULL THEN 0 ELSE 予算.日数 END AS 予算日数"
		xSql = xSql & "     , CASE WHEN 実績.客数 IS NULL THEN 0 ELSE 実績.客数 END AS 実績客数"
		xSql = xSql & "     , CASE WHEN 実績.金額 IS NULL THEN 0 ELSE 実績.金額 END AS 実績金額"
		xSql = xSql & "     , CASE WHEN 実績.客単価 IS NULL THEN 0 ELSE 実績.客単価 END AS 実績客単価"
		xSql = xSql & "     , CASE WHEN 実績.日数 IS NULL THEN 0 ELSE 実績.日数 END AS 実績日数"
		xSql = xSql & "     , CASE WHEN 前年.客数 IS NULL THEN 0 ELSE 前年.客数 END AS 前年客数"
		xSql = xSql & "     , CASE WHEN 前年.金額 IS NULL THEN 0 ELSE 前年.金額 END AS 前年金額"
		xSql = xSql & "     , CASE WHEN 前年.客単価 IS NULL THEN 0 ELSE 前年.客単価 END AS 前年客単価"
		xSql = xSql & "     , CASE WHEN 前年.日数 IS NULL THEN 0 ELSE 前年.日数 END AS 前年日数"
		xSql = xSql & "  FROM M_店舗"
		xSql = xSql & "  LEFT JOIN (SELECT 企業CD"
		xSql = xSql & "					 , 店舗CD"
		xSql = xSql & "					 , COUNT(企業CD) AS 日数"
		xSql = xSql & "					 , SUM(客数) AS 客数"
		xSql = xSql & "					 , SUM(金額) AS 金額"
		xSql = xSql & "					 , CASE WHEN SUM(金額) = 0 THEN 0 ELSE"
		xSql = xSql & "						CASE WHEN SUM(客数) = 0 THEN 0 ELSE"
		xSql = xSql & "						round(SUM(金額)/SUM(客数),0) END"
		xSql = xSql & "					   END AS 客単価"
		'検索条件：予算
		If agintJyoken = 1 Then
			xSql = xSql & "				FROM A_月別売上予算F"
			xSql = xSql & "				WHERE"
			xSql = xSql & "					売上年度 >= '" & agstrDateF & "' AND"
			xSql = xSql & "					売上年度 <= '" & agstrDateT & "'"
		ElseIf agintJyoken = 2 Then
			xSql = xSql & "				FROM A_月別売上予算F"
			xSql = xSql & "				WHERE"
			xSql = xSql & "					売上年月 >= '" & agstrDateF & "' AND"
			xSql = xSql & "					売上年月 <= '" & agstrDateT & "'"
		Else
			xSql = xSql & "				FROM A_日別売上予算F"
			xSql = xSql & "				WHERE"
			xSql = xSql & "					売上日 >= '" & agstrDateF & "' AND"
			xSql = xSql & "					売上日 <= '" & agstrDateT & "'"
		End If
		xSql = xSql & "				GROUP BY 企業CD,店舗CD) AS 予算 ON"
		xSql = xSql & "  M_店舗.企業CD = 予算.企業CD AND"
		xSql = xSql & "  M_店舗.店舗CD = 予算.店舗CD"
		xSql = xSql & "  LEFT JOIN (SELECT 企業CD"
		xSql = xSql & "					 , 店舗CD"
		xSql = xSql & "					 , COUNT(企業CD) AS 日数"
		xSql = xSql & "					 , SUM(客数) AS 客数"
		xSql = xSql & "					 , SUM(" & apstrUriage & ") AS 金額"
		xSql = xSql & "					 , CASE WHEN SUM(" & apstrUriage & ") = 0 THEN 0 ELSE"
		xSql = xSql & "						CASE WHEN SUM(客数) = 0 THEN 0 ELSE"
		xSql = xSql & "						round(SUM(" & apstrUriage & ")/SUM(客数),0) END"
		xSql = xSql & "					   END AS 客単価"
		'検索条件：実績
		If agintJyoken = 1 Then
			xSql = xSql & "				FROM A_月別売上F"
			xSql = xSql & "				WHERE"
			xSql = xSql & "					売上年度 >= '" & agstrDateF & "' AND"
			xSql = xSql & "					売上年度 <= '" & agstrDateT & "'"
		ElseIf agintJyoken = 2 Then
			xSql = xSql & "				FROM A_月別売上F"
			xSql = xSql & "				WHERE"
			xSql = xSql & "					売上年月 >= '" & agstrDateF & "' AND"
			xSql = xSql & "					売上年月 <= '" & agstrDateT & "'"
		Else
			xSql = xSql & "				FROM A_日別売上F"
			xSql = xSql & "				WHERE"
			xSql = xSql & "					売上日 >= '" & agstrDateF & "' AND"
			xSql = xSql & "					売上日 <= '" & agstrDateT & "'"
		End If
		xSql = xSql & "				GROUP BY 企業CD,店舗CD) AS 実績 ON"
		xSql = xSql & "  M_店舗.企業CD = 実績.企業CD AND"
		xSql = xSql & "  M_店舗.店舗CD = 実績.店舗CD"
		xSql = xSql & "  LEFT JOIN (SELECT 企業CD"
		xSql = xSql & "					 , 店舗CD"
		xSql = xSql & "					 , COUNT(企業CD) AS 日数"
		xSql = xSql & "					 , SUM(客数) AS 客数"
		xSql = xSql & "					 , SUM(" & apstrUriage & ") AS 金額"
		xSql = xSql & "					 , CASE WHEN SUM(" & apstrUriage & ") = 0 THEN 0 ELSE"
		xSql = xSql & "						CASE WHEN SUM(客数) = 0 THEN 0 ELSE"
		xSql = xSql & "						round(SUM(" & apstrUriage & ")/SUM(客数),0) END"
		xSql = xSql & "					   END AS 客単価"
		'検索条件：前年
		If agintJyoken = 1 Then
			xSql = xSql & "				FROM A_月別売上F"
			xSql = xSql & "				WHERE"
			xSql = xSql & "					売上年度 >= '" & agstrDateZF & "' AND"
			xSql = xSql & "					売上年度 <= '" & agstrDateZt & "'"
		ElseIf agintJyoken = 2 Then
			xSql = xSql & "				FROM A_月別売上F"
			xSql = xSql & "				WHERE"
			xSql = xSql & "					売上年月 >= '" & agstrDateZF & "' AND"
			xSql = xSql & "					売上年月 <= '" & agstrDateZt & "'"
		Else
			xSql = xSql & "				FROM A_日別売上F"
			xSql = xSql & "				WHERE"
			xSql = xSql & "					売上日 >= '" & agstrDateZF & "' AND"
			xSql = xSql & "					売上日 <= '" & agstrDateZt & "'"
		End If
		xSql = xSql & "				GROUP BY 企業CD,店舗CD) AS 前年 ON"
		xSql = xSql & "  M_店舗.企業CD = 前年.企業CD AND"
		xSql = xSql & "  M_店舗.店舗CD = 前年.店舗CD"
		'ソート順：FROM
		If agintSort = 1 Then
			xSql = xSql & "  LEFT JOIN M_業態 ON"
			xSql = xSql & "  M_店舗.企業CD = M_業態.企業CD AND"
			xSql = xSql & "  M_店舗.業態CD = M_業態.業態CD"
		Else
			xSql = xSql & "  LEFT JOIN M_地区 ON"
			xSql = xSql & "  M_店舗.企業CD = M_地区.企業CD AND"
			xSql = xSql & "  M_店舗.地区CD = M_地区.地区CD"
		End If
		xSql = xSql &    xstrJoinSql
		xSql = xSql & "	 INNER JOIN (SELECT M_店舗.企業CD"
		xSql = xSql & "			          , M_店舗.店舗CD"
		xSql = xSql & "				 FROM M_店舗"
		xSql = xSql & "				 LEFT JOIN M_店舗詳細"
		xSql = xSql & "				  ON M_店舗.企業CD = M_店舗詳細.企業CD"
		xSql = xSql & "				  AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xSql = xSql & "				 LEFT JOIN M_企業修正"
		xSql = xSql & "				  ON M_店舗.企業CD = M_企業修正.企業CD"
		xSql = xSql & "				 WHERE M_店舗.企業CD = " & apstrKigyoCdLoop  
		If Right(Session("PROCID"),1) <> "0" Then
			xSql = xSql & "				 AND M_店舗.店舗CD IN (" & apstrTenpoCdCSVLoop & ")"
		End If
		xSql = xSql & "				  AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xSql = xSql & "				       THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql & "					   ELSE '9999/99/99' END) < '" & apstrKitenbi & "'"
		xSql = xSql & "				) WK_TBL"
		xSql = xSql & "	 ON WK_TBL.企業CD = WK_店舗.企業CD"
		xSql = xSql & "	 AND WK_TBL.店舗CD = WK_店舗.店舗CD"
		xSql = xSql & "	 WHERE"
		xSql = xSql & "		M_店舗.企業CD = CONVERT(varchar," & apstrKigyoCdLoop & ") AND M_店舗.店舗区分 = 0"
		If Right(Session("PROCID"),1) <> "0" Then
			xSql = xSql & "		AND M_店舗.店舗CD IN (" & apstrTenpoCdCSVLoop & ")"
		End If
		xSql = xSql & "	 AND (実績.客数 <> 0 or 実績.金額 <> 0 or 前年.客数 <> 0 or 前年.金額 <> 0)"
		xSql = xSql & ") A"
		xSql = xSql & "	 ORDER BY"
		'ソート順：ORDER
		If agintSort = 1 Then
			xSql = xSql & " A.業態CD,A.店舗CD"
		Else
			xSql = xSql & " A.地区CD,A.店舗CD"
		End If
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xlngJskTenpoCnt, xarrJskTenpoTbl, False)
			Case SQL_NG
				'エラー
			    apintError = 99
				Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar230")
				Exit Function
			Case SQL_DATA_NONE,SQL_DATA_DEL
				'データなしカウンタカウントアップ
				agDataNon = agDataNon + 1
				'検索データが全件データなしかチェック
				if agDataNon = apintKigyoCdLoopCnt then
					'実績データ無し
					apintError = SQL_DATA_NONE
					afInsertWkData = false
					Exit Function
				else
					afInsertWkData = True
					xjudgeFlg = 1
				end if
		End Select
		
		'データが無い場合はインサート処理をスキップ
		if xjudgeFlg = 0 then
			'----------------------------------------------
			'　SVA_店舗別予算実績表を作成する
			'  ※見出し、小計、総合計は検索時のみ作成する
			'----------------------------------------------
			Dim xnumY_KyakusuG		'予算客数小計
			Dim xnumY_KingakuG		'予算金額小計
			Dim xnumJ_KyakusuG		'実績客数小計
			Dim xnumJ_KingakuG		'実績金額小計
			Dim xnumZJ_KyakusuG		'前年客数小計
			Dim xnumZJ_KingakuG		'前年金額小計
			Dim xnumYosanDayG		'予算日数小計
			Dim xnumJissekiDayG		'実績日数小計
			Dim xnumZennenDayG		'前年日数小計
		
			Dim xWKSortcd			'SortCD
			Dim xWKSortNM			'SortNM

			'検索時のみ作成
			If agintEditFlg = 1 Then
				'----------------------------------------------
				'　見出しデータを登録
				'----------------------------------------------
				'SQL作成
				xSql = ""
				xSql = xSql & "INSERT INTO SVA_店舗別予算実績表"
				xSql = xSql & "     ( SESSIONID"
				xSql = xSql & "     , 作成日時" 
				xSql = xSql & "     , 企業CD"
				xSql = xSql & "     , 企業CDL"
				xSql = xSql & "     , 企業名称L"
				xSql = xSql & "     , 店舗CD"
				xSql = xSql & "     , 店舗名称"
				xSql = xSql & "     , 企業名称R"
				xSql = xSql & "     , 集計ﾌﾗｸﾞ"
				xSql = xSql & "     , SortCD"
				xSql = xSql & "     , SortNM"
				xSql = xSql & "     , 予算客数"
				xSql = xSql & "     , 予算金額"
				xSql = xSql & "     , 予算客単価"
				xSql = xSql & "     , 予算日数"
				xSql = xSql & "     , 実績客数"
				xSql = xSql & "     , 実績金額"
				xSql = xSql & "     , 実績客単価"
				xSql = xSql & "     , 実績日数"
				xSql = xSql & "     , 前年客数"
				xSql = xSql & "     , 前年金額"
				xSql = xSql & "     , 前年客単価"
				xSql = xSql & "     , 前年日数"
				xSql = xSql & "     , 対象日"
				xSql = xSql & ") VALUES ("
				xSql = xSql & "       '" & Session.SessionID & "'"
				xSql = xSql & "     , '" & agstrSysDate & "'"
				xSql = xSql & "     ,  " & xarrJskTenpoTbl(0, 0)
				If (xarrJskTenpoTbl(3, 0) <> "") Then
					xSql = xSql & "     ,  " & xarrJskTenpoTbl(3, 0)
					xSql = xSql & "     , '" & xarrJskTenpoTbl(4, 0) & "'"
				Else
					xSql = xSql & "     , NULL"
					xSql = xSql & "     , NULL"
				End If
				xSql = xSql & "     ,  " & xarrJskTenpoTbl(1, 0)
				xSql = xSql & "     , '見出し'"
				If (xarrJskTenpoTbl(5, 0) <> "") Then
					xSql = xSql & "     , '" & xarrJskTenpoTbl(5, 0) & "'"
				Else
					xSql = xSql & "     , NULL"
				End If
				xSql = xSql & "     , 0"
				xSql = xSql & "     ,  " & xarrJskTenpoTbl(6, 0)
				xSql = xSql & "     , '" & xarrJskTenpoTbl(7, 0) & "'"
				xSql = xSql & "     , 0"
				xSql = xSql & "     , 0"
				xSql = xSql & "     , 0"
				xSql = xSql & "     , 0"
				xSql = xSql & "     , 0"
				xSql = xSql & "     , 0"
				xSql = xSql & "     , 0"
				xSql = xSql & "     , 0"
				xSql = xSql & "     , 0"
				xSql = xSql & "     , 0"
				xSql = xSql & "     , 0"
				xSql = xSql & "     , 0"
				xSql = xSql & "     , '" & agstrHeader & "'"
				xSql = xSql & ")"
				'SQL実行
				objConn.EXECUTE xSql
				If err <> 0 Then
					'エラー
				    apintError = 99
					Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar230")
					Exit Function
				End If

				'小計変数初期化
				xnumY_KyakusuG   = 0
				xnumY_KingakuG   = 0
				xnumJ_KyakusuG   = 0
				xnumJ_KingakuG   = 0
				xnumZJ_KyakusuG  = 0
				xnumZJ_KingakuG  = 0
				xnumYosanDayG    = 0
				xnumJissekiDayG  = 0
				xnumZennenDayG   = 0
		

				'SortCD、SortNMを変数に格納
				xWKSortcd = xarrJskTenpoTbl(6, 0)
				xWKSortNM = xarrJskTenpoTbl(7, 0)

			End If
						
			'データ件数分ループ
			For xIdx = 0 To xlngJskTenpoCnt -1
						
				'検索時SortCDキーブレイクチェック
				If  (CINT(xarrJskTenpoTbl(6, xIdx)) <> CINT(xWKSortcd)) AND agintEditFlg = 1 Then
			'----------------------------------------------
			'　小計データを登録
			'----------------------------------------------
					'SQL作成
					xSql = ""
					xSql = xSql & "INSERT INTO SVA_店舗別予算実績表"
					xSql = xSql & "     ( SESSIONID"
					xSql = xSql & "     , 作成日時" 
					xSql = xSql & "     , 企業CD"
					xSql = xSql & "     , 企業CDL"
					xSql = xSql & "     , 企業名称L"
					xSql = xSql & "     , 店舗CD"
					xSql = xSql & "     , 店舗名称"
					xSql = xSql & "     , 企業名称R"
					xSql = xSql & "     , 集計ﾌﾗｸﾞ"
					xSql = xSql & "     , SortCD"
					xSql = xSql & "     , SortNM"
					xSql = xSql & "     , 予算客数"
					xSql = xSql & "     , 予算金額"
					xSql = xSql & "     , 予算客単価"
					xSql = xSql & "     , 予算日数"
					xSql = xSql & "     , 実績客数"
					xSql = xSql & "     , 実績金額"
					xSql = xSql & "     , 実績客単価"
					xSql = xSql & "     , 実績日数"
					xSql = xSql & "     , 前年客数"
					xSql = xSql & "     , 前年金額"
					xSql = xSql & "     , 前年客単価"
					xSql = xSql & "     , 前年日数"
					xSql = xSql & "     , 対象日"
					xSql = xSql & ") VALUES ("
					xSql = xSql & "       '" & Session.SessionID & "'"
					xSql = xSql & "     , '" & agstrSysDate & "'"
					xSql = xSql & "     ,  " & xarrJskTenpoTbl(0, xIdx)
					If (xarrJskTenpoTbl(3, xIdx) <> "") Then
						xSql = xSql & "     ,  " & xarrJskTenpoTbl(3, xIdx)
						xSql = xSql & "     , '" & xarrJskTenpoTbl(4, xIdx) & "'"
					Else
						xSql = xSql & "     , NULL"
						xSql = xSql & "     , NULL"
					End IF
					xSql = xSql & "     , 0"
					xSql = xSql & "     , '小計'"
					If (xarrJskTenpoTbl(5, xIdx) <> "") Then
						xSql = xSql & "     , '" & xarrJskTenpoTbl(5, xIdx) & "'"
					Else
						xSql = xSql & "     , NULL"
					End IF
					xSql = xSql & "     , 2"
					xSql = xSql & "     ,  " & xWKSortcd
					xSql = xSql & "     , '" & xWKSortNM & "'"
					xSql = xSql & "     ,  " & xnumY_KyakusuG
					xSql = xSql & "     ,  " & xnumY_KingakuG
					xSql = xSql & "     , 0"
					xSql = xSql & "     ,  " & xnumYosanDayG
					xSql = xSql & "     ,  " & xnumJ_KyakusuG
					xSql = xSql & "     ,  " & xnumJ_KingakuG
					xSql = xSql & "     , 0"
					xSql = xSql & "     ,  " & xnumJissekiDayG
					xSql = xSql & "     ,  " & xnumZJ_KyakusuG
					xSql = xSql & "     ,  " & xnumZJ_KingakuG
					xSql = xSql & "     , 0"
					xSql = xSql & "     ,  " & xnumZennenDayG
					xSql = xSql & "     , '" & agstrHeader & "'"
					xSql = xSql & ")"
					'SQL実行
					objConn.EXECUTE xSql
					If err <> 0 Then
						'エラー
					    apintError = 99
						Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar230")
						Exit Function
					End If
						
			'----------------------------------------------
			'　見出しデータを登録
			'----------------------------------------------
					'SQL作成
					xSql = ""
					xSql = xSql & "INSERT INTO SVA_店舗別予算実績表"
					xSql = xSql & "     ( SESSIONID"
					xSql = xSql & "     , 作成日時" 
					xSql = xSql & "     , 企業CD"
					xSql = xSql & "     , 企業CDL"
					xSql = xSql & "     , 企業名称L"
					xSql = xSql & "     , 店舗CD"
					xSql = xSql & "     , 店舗名称"
					xSql = xSql & "     , 企業名称R"
					xSql = xSql & "     , 集計ﾌﾗｸﾞ"
					xSql = xSql & "     , SortCD"
					xSql = xSql & "     , SortNM"
					xSql = xSql & "     , 予算客数"
					xSql = xSql & "     , 予算金額"
					xSql = xSql & "     , 予算客単価"
					xSql = xSql & "     , 予算日数"
					xSql = xSql & "     , 実績客数"
					xSql = xSql & "     , 実績金額"
					xSql = xSql & "     , 実績客単価"
					xSql = xSql & "     , 実績日数"
					xSql = xSql & "     , 前年客数"
					xSql = xSql & "     , 前年金額"
					xSql = xSql & "     , 前年客単価"
					xSql = xSql & "     , 前年日数"
					xSql = xSql & "     , 対象日"
					xSql = xSql & ") VALUES ("
					xSql = xSql & "       '" & Session.SessionID & "'"
					xSql = xSql & "     , '" & agstrSysDate & "'"
					xSql = xSql & "     ,  " & xarrJskTenpoTbl(0, xIdx)
					If (xarrJskTenpoTbl(3, xIdx) <> "") Then
						xSql = xSql & "     ,  " & xarrJskTenpoTbl(3, xIdx)
						xSql = xSql & "     , '" & xarrJskTenpoTbl(4, xIdx) & "'"
					Else
						xSql = xSql & "     , NULL"
						xSql = xSql & "     , NULL"
					End If
					xSql = xSql & "     ,  " & xarrJskTenpoTbl(1, xIdx)
					xSql = xSql & "     , '見出し'"
					If (xarrJskTenpoTbl(5, xIdx) <> "") Then
						xSql = xSql & "     , '" & xarrJskTenpoTbl(5, xIdx) & "'"
					Else
						xSql = xSql & "     , NULL"
					End IF
					xSql = xSql & "     , 0"
					xSql = xSql & "     ,  " & xarrJskTenpoTbl(6, xIdx)
					xSql = xSql & "     , '" & xarrJskTenpoTbl(7, xIdx) & "'"
					xSql = xSql & "     , 0"
					xSql = xSql & "     , 0"
					xSql = xSql & "     , 0"
					xSql = xSql & "     , 0"
					xSql = xSql & "     , 0"
					xSql = xSql & "     , 0"
					xSql = xSql & "     , 0"
					xSql = xSql & "     , 0"
					xSql = xSql & "     , 0"
					xSql = xSql & "     , 0"
					xSql = xSql & "     , 0"
					xSql = xSql & "     , 0"
					xSql = xSql & "     , '" & agstrHeader & "'"
					xSql = xSql & ")"
					'SQL実行
					objConn.EXECUTE xSql
					If err <> 0 Then
						'エラー
					    apintError = 99
						Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar230")
						Exit Function
					End If
						
					'小計変数初期化
					xnumY_KyakusuG   = 0
					xnumY_KingakuG   = 0
					xnumJ_KyakusuG   = 0
					xnumJ_KingakuG   = 0
					xnumZJ_KyakusuG  = 0
					xnumZJ_KingakuG  = 0
					xnumYosanDayG    = 0
					xnumJissekiDayG  = 0
					xnumZennenDayG   = 0

					'SortCD、SortNMを変数に格納
					xWKSortcd = xarrJskTenpoTbl(6, xIdx)
					xWKSortNM = xarrJskTenpoTbl(7, xIdx)

	'☆☆☆　Satus表示　☆☆☆☆
			call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆

				End If
		
			'----------------------------------------------
			'　明細データを登録
			'----------------------------------------------
				'SQL作成
				xSql = ""
				xSql = xSql & "INSERT INTO SVA_店舗別予算実績表"
				xSql = xSql & "     ( SESSIONID"
				xSql = xSql & "     , 作成日時" 
				xSql = xSql & "     , 企業CD"
				xSql = xSql & "     , 企業CDL"
				xSql = xSql & "     , 企業名称L"
				xSql = xSql & "     , 店舗CD"
				xSql = xSql & "     , 店舗名称"
				xSql = xSql & "     , 企業名称R"
				xSql = xSql & "     , 集計ﾌﾗｸﾞ"
				xSql = xSql & "     , SortCD"
				xSql = xSql & "     , SortNM"
				xSql = xSql & "     , 予算客数"
				xSql = xSql & "     , 予算金額"
				xSql = xSql & "     , 予算客単価"
				xSql = xSql & "     , 予算日数"
				xSql = xSql & "     , 実績客数"
				xSql = xSql & "     , 実績金額"
				xSql = xSql & "     , 実績客単価"
				xSql = xSql & "     , 実績日数"
				xSql = xSql & "     , 前年客数"
				xSql = xSql & "     , 前年金額"
				xSql = xSql & "     , 前年客単価"
				xSql = xSql & "     , 前年日数"
				xSql = xSql & "     , 対象日"
				xSql = xSql & ") VALUES ("
				xSql = xSql & "       '" & Session.SessionID & "'"
				xSql = xSql & "     , '" & agstrSysDate & "'"
				xSql = xSql & "     ,  " & xarrJskTenpoTbl(0, xIdx)
				If (xarrJskTenpoTbl(3, xIdx) <> "") Then
					xSql = xSql & "     ,  " & xarrJskTenpoTbl(3, xIdx)
					xSql = xSql & "     , '" & xarrJskTenpoTbl(4, xIdx) & "'"
				Else
					xSql = xSql & "     , NULL"
					xSql = xSql & "     , NULL"
				End If
				xSql = xSql & "     ,  " & xarrJskTenpoTbl(1, xIdx)
				xSql = xSql & "     , '" & xarrJskTenpoTbl(2, xIdx) & "'"
				If (xarrJskTenpoTbl(5, xIdx) <> "") Then
					xSql = xSql & "     , '" & xarrJskTenpoTbl(5, xIdx) & "'"
				Else
					xSql = xSql & "     , NULL"
				End If
				xSql = xSql & "     , 1"
				xSql = xSql & "     ,  " & xarrJskTenpoTbl(6, xIdx)
				xSql = xSql & "     , '" & xarrJskTenpoTbl(7, xIdx) & "'"
				xSql = xSql & "     ,  " & xarrJskTenpoTbl(8, xIdx)
				xSql = xSql & "     ,  " & xarrJskTenpoTbl(9, xIdx)
				xSql = xSql & "     ,  " & xarrJskTenpoTbl(10, xIdx)
				xSql = xSql & "     ,  " & xarrJskTenpoTbl(11, xIdx)
				xSql = xSql & "     ,  " & xarrJskTenpoTbl(12, xIdx)
				xSql = xSql & "     ,  " & xarrJskTenpoTbl(13, xIdx)
				xSql = xSql & "     ,  " & xarrJskTenpoTbl(14, xIdx)
				xSql = xSql & "     ,  " & xarrJskTenpoTbl(15, xIdx)
				xSql = xSql & "     ,  " & xarrJskTenpoTbl(16, xIdx)
				xSql = xSql & "     ,  " & xarrJskTenpoTbl(17, xIdx)
				xSql = xSql & "     ,  " & xarrJskTenpoTbl(18, xIdx)
				xSql = xSql & "     ,  " & xarrJskTenpoTbl(19, xIdx)
				xSql = xSql & "     , '" & agstrHeader & "'"
				xSql = xSql & ")"
				'SQL実行
				objConn.EXECUTE xSql
				If err <> 0 Then
					'エラー
				    apintError = 99
					Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar230")
					Exit Function
				End If
				
				'検索時のみ作成
				If agintEditFlg = 1 Then
					'小計加算
					'予算客数小計
					xnumY_KyakusuG = CLNG(xnumY_KyakusuG) + CLNG(xarrJskTenpoTbl(8, xIdx))
					'予算金額小計
					xnumY_KingakuG = CCUR(xnumY_KingakuG) + CCUR(xarrJskTenpoTbl(9, xIdx))
					'実績客数小計
					xnumJ_KyakusuG = CLNG(xnumJ_KyakusuG) + CLNG(xarrJskTenpoTbl(12, xIdx))
					'実績金額小計
					xnumJ_KingakuG = CCUR(xnumJ_KingakuG) + CCUR(xarrJskTenpoTbl(13, xIdx))
					'前年客数小計
					xnumZJ_KyakusuG = CLNG(xnumZJ_KyakusuG) + CLNG(xarrJskTenpoTbl(16, xIdx))
					'前年金額小計
					xnumZJ_KingakuG = CCUR(xnumZJ_KingakuG) + CCUR(xarrJskTenpoTbl(17, xIdx))
		
					'総合計加算
					'予算客数総合計
					xnumY_KyakusuSG = CLNG(xnumY_KyakusuSG) + CLNG(xarrJskTenpoTbl(8, xIdx))
					'予算金額総合計
					xnumY_KingakuSG = CCUR(xnumY_KingakuSG) + CCUR(xarrJskTenpoTbl(9, xIdx))
					'実績客数総合計
					xnumJ_KyakusuSG = CLNG(xnumJ_KyakusuSG) + CLNG(xarrJskTenpoTbl(12, xIdx))
					'実績金額総合計
					xnumJ_KingakuSG = CCUR(xnumJ_KingakuSG) + CCUR(xarrJskTenpoTbl(13, xIdx))
					'前年客数総合計
					xnumZJ_KyakusuSG = CLNG(xnumZJ_KyakusuSG) + CLNG(xarrJskTenpoTbl(16, xIdx))
					'前年金額総合計
					xnumZJ_KingakuSG = CCUR(xnumZJ_KingakuSG) + CCUR(xarrJskTenpoTbl(17, xIdx))
				End If
				
			Next
		
			'検索時のみ作成
			If agintEditFlg = 1 Then
			
				'----------------------------------------------
				'　小計データを登録
				'----------------------------------------------
				'SQL作成
				xSql = ""
				xSql = xSql & "INSERT INTO SVA_店舗別予算実績表"
				xSql = xSql & "     ( SESSIONID"
				xSql = xSql & "     , 作成日時" 
				xSql = xSql & "     , 企業CD"
				xSql = xSql & "     , 企業CDL"
				xSql = xSql & "     , 企業名称L"
				xSql = xSql & "     , 店舗CD"
				xSql = xSql & "     , 店舗名称"
				xSql = xSql & "     , 企業名称R"
				xSql = xSql & "     , 集計ﾌﾗｸﾞ"
				xSql = xSql & "     , SortCD"
				xSql = xSql & "     , SortNM"
				xSql = xSql & "     , 予算客数"
				xSql = xSql & "     , 予算金額"
				xSql = xSql & "     , 予算客単価"
				xSql = xSql & "     , 予算日数"
				xSql = xSql & "     , 実績客数"
				xSql = xSql & "     , 実績金額"
				xSql = xSql & "     , 実績客単価"
				xSql = xSql & "     , 実績日数"
				xSql = xSql & "     , 前年客数"
				xSql = xSql & "     , 前年金額"
				xSql = xSql & "     , 前年客単価"
				xSql = xSql & "     , 前年日数"
				xSql = xSql & "     , 対象日"
				xSql = xSql & ") VALUES ("
				xSql = xSql & "       '" & Session.SessionID & "'"
				xSql = xSql & "     , '" & agstrSysDate & "'"
				xSql = xSql & "     ,  " & xarrJskTenpoTbl(0, xIdx - 1)
				If (xarrJskTenpoTbl(3, xIdx - 1) <> "") Then
					xSql = xSql & "     ,  " & xarrJskTenpoTbl(3, xIdx - 1)
					xSql = xSql & "     , '" & xarrJskTenpoTbl(4, xIdx - 1) & "'"
				Else
					xSql = xSql & "     , NULL"
					xSql = xSql & "     , NULL"
				End If
				xSql = xSql & "     , 0"
				xSql = xSql & "     , '小計'"
				If (xarrJskTenpoTbl(5, xIdx - 1) <> "") Then
					xSql = xSql & "     , '" & xarrJskTenpoTbl(5, xIdx - 1) & "'"
				Else
					xSql = xSql & "     , NULL"
				End If
				xSql = xSql & "     , 2"
				xSql = xSql & "     ,  " & xWKSortcd
				xSql = xSql & "     , '" & xWKSortNM & "'"
				xSql = xSql & "     ,  " & xnumY_KyakusuG
				xSql = xSql & "     ,  " & xnumY_KingakuG
				xSql = xSql & "     , 0"
				xSql = xSql & "     ,  " & xnumYosanDayG
				xSql = xSql & "     ,  " & xnumJ_KyakusuG
				xSql = xSql & "     ,  " & xnumJ_KingakuG
				xSql = xSql & "     , 0"
				xSql = xSql & "     ,  " & xnumJissekiDayG
				xSql = xSql & "     ,  " & xnumZJ_KyakusuG
				xSql = xSql & "     ,  " & xnumZJ_KingakuG
				xSql = xSql & "     , 0"
				xSql = xSql & "     ,  " & xnumZennenDayG
				xSql = xSql & "     , '" & agstrHeader & "'"
				xSql = xSql & ")"
				'SQL実行
				objConn.EXECUTE xSql
				If err <> 0 Then
					'エラー
				    apintError = 99
					Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar230")
					Exit Function
				End If
		
			End If
		
		End If
	Next
	'△△△△ 企業毎ループここまで △△△△
	
	'検索時のみ作成
	If agintEditFlg = 1 Then
		'----------------------------------------------
		'　総合計データを登録
		'----------------------------------------------
		'SQL作成
		xSql = ""
		xSql = xSql & "INSERT INTO SVA_店舗別予算実績表"
		xSql = xSql & "     ( SESSIONID"
		xSql = xSql & "     , 作成日時" 
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , 企業CDL"
		xSql = xSql & "     , 企業名称L"
		xSql = xSql & "     , 店舗CD"
		xSql = xSql & "     , 店舗名称"
		xSql = xSql & "     , 企業名称R"
		xSql = xSql & "     , 集計ﾌﾗｸﾞ"
		xSql = xSql & "     , SortCD"
		xSql = xSql & "     , SortNM"
		xSql = xSql & "     , 予算客数"
		xSql = xSql & "     , 予算金額"
		xSql = xSql & "     , 予算客単価"
		xSql = xSql & "     , 予算日数"
		xSql = xSql & "     , 実績客数"
		xSql = xSql & "     , 実績金額"
		xSql = xSql & "     , 実績客単価"
		xSql = xSql & "     , 実績日数"
		xSql = xSql & "     , 前年客数"
		xSql = xSql & "     , 前年金額"
		xSql = xSql & "     , 前年客単価"
		xSql = xSql & "     , 前年日数"
		xSql = xSql & "     , 対象日"
		xSql = xSql & ") VALUES ("
		xSql = xSql & "       '" & Session.SessionID & "'"
		xSql = xSql & "     , '" & agstrSysDate & "'"
	'	xSql = xSql & "     ,  " & xarrJskTenpoTbl(0, xIdx - 1)
		xSql = xSql & "     , 0"
	'	If (xarrJskTenpoTbl(3, xIdx - 1) <> "") Then
	'		xSql = xSql & "     ,  " & xarrJskTenpoTbl(3, xIdx - 1)
	'		xSql = xSql & "     , '" & xarrJskTenpoTbl(4, xIdx - 1) & "'"
	'	Else
			xSql = xSql & "     , NULL"
			xSql = xSql & "     , NULL"
	'	End If
		xSql = xSql & "     , 99999"
		xSql = xSql & "     , '総合計'"
	'	If (xarrJskTenpoTbl(5, xIdx - 1) <> "") Then
	'		xSql = xSql & "     , '" & xarrJskTenpoTbl(5, xIdx - 1) & "'"
	'	Else
			xSql = xSql & "     , NULL"
	'	End If
		xSql = xSql & "     , 3"
	'	xSql = xSql & "     ,  " & xWKSortcd
	'	xSql = xSql & "     , '" & xWKSortNM & "'"
		xSql = xSql & "     , 99999"
		xSql = xSql & "     , 0"
		xSql = xSql & "     ,  " & xnumY_KyakusuSG
		xSql = xSql & "     ,  " & xnumY_KingakuSG
		xSql = xSql & "     , 0"
		xSql = xSql & "     ,  " & xnumYosanDaySG
		xSql = xSql & "     ,  " & xnumJ_KyakusuSG
		xSql = xSql & "     ,  " & xnumJ_KingakuSG
		xSql = xSql & "     , 0"
		xSql = xSql & "     ,  " & xnumJissekiDaySG
		xSql = xSql & "     ,  " & xnumZJ_KyakusuSG
		xSql = xSql & "     ,  " & xnumZJ_KingakuSG
		xSql = xSql & "     , 0"
		xSql = xSql & "     ,  " & xnumZennenDaySG
		xSql = xSql & "     , '" & agstrHeader & "'"
		xSql = xSql & ")"
		'SQL実行
		objConn.EXECUTE xSql
		If err <> 0 Then
			'エラー
		    apintError = 99
			Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar230")
			Exit Function
		End If
	End If

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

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
'*  更新履歴　: 2010/03/03 Rev 10.3.3 新規作成 by 宮本
'************************************************************************
	Dim xSql
	Dim xstrTitle
	
	afInsertWkData_Graph = False

On Error Resume Next
	
	'タイトルの設定
	xstrTitle = ""
	xstrTitle = xstrTitle & "予算実績表（店舗別）"
	select case agintjyoken
		case 1		'年度指定
		If  CStr(agstrNengetuFrom) = CStr(agstrNengetuTo) Then
			'同じ年度の場合
			xstrTitle = xstrTitle & CStr(agstrFY) & "年度"
		Else
			xstrTitle = xstrTitle & CStr(agstrFY) & "年度～" & CStr(agstrTY) & "年度"
		End If
	case 2		'月度指定
		If  CStr(agstrNengetuFrom) = CStr(agstrNengetuTo) Then
			'同じ年月度の場合
			xstrTitle = xstrTitle & CStr(agstrFY) & "年" & CStr(agstrFM) & "月度"
		Else
			xstrTitle = xstrTitle & CStr(agstrFY) & "年" & CStr(agstrFM) & "月度～" & CStr(agstrTY) & "年" & CStr(agstrTM) & "月度"
		End If
	case 3		'日指定
		If  CStr(agstrNengetuFrom) = CStr(agstrNengetuTo) Then
			'同じ年月日度の場合
			xstrTitle = xstrTitle & CStr(agstrFY) & "年" & CStr(agstrFM) & "月" & CStr(agstrFD) & "日度" 
		Else
			xstrTitle = xstrTitle & CStr(agstrFY) & "年" & CStr(agstrFM) & "月" & CStr(agstrFD) & "日度～" & CStr(agstrTY) & "年" & CStr(agstrTM) & "月" & CStr(agstrTD) & "日度" 
		End If
	end select
	Select Case agintSort
		Case 1
			xstrTitle = xstrTitle & "（業態別）"
		Case 2
			xstrTitle = xstrTitle & "（地区別）"
	End Select
	
	'SQL作成
	xSql = ""
	xSql = xSql & "INSERT INTO SVA_G店舗別予算実績表"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , タイトル"
	xSql = xSql & "     , 改頁区分"
	xSql = xSql & "     , SortCD"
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
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , '" & xstrTitle & "'"
	xSql = xSql & "     , (ROW_NUMBER() OVER (ORDER BY"
	xSql = xSql & "		  SortCD ASC"
	xSql = xSql & "		, 店舗CD ASC"
	xSql = xSql & "       ) - 1) / " & CStr(apintDayPerPage)
	xSql = xSql & "		, SortCD"
	xSql = xSql & "     , SUM(予算客数) AS 予算客数"
	xSql = xSql & "     , SUM(予算金額) AS 予算金額"
	xSql = xSql & "     , SUM(実績客数) AS 実績客数"
	xSql = xSql & "     , SUM(実績金額) AS 実績金額"
	xSql = xSql & "     , SUM(前年客数) AS 前年客数"
	xSql = xSql & "     , SUM(前年金額) AS 前年金額"
	xSql = xSql & "  FROM SVA_店舗別予算実績表"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & agstrSysDate & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , SortCD"
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintError = 99
		Call csOutputLogTxt(err.number, "afInsertWkData_Graph(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar230")
		Exit Function
	End If

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	afInsertWkData_Graph = True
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
'*  更新履歴　: 2010/03/03 Rev 10.3.3 新規作成 by 宮本
'************************************************************************
	Dim xSql
	Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afReportHTML = False
	
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT *"
	If Right(Session("PROCID"), 1) = 1 Then
		xSql = xSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) AS 改ページキー"
	End If
	xSql = xSql & "  FROM SVA_店舗別予算実績表"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrSysDate & "'"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "   SVA_店舗別予算実績表.SortCD,SVA_店舗別予算実績表.店舗CD"
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, True)
		Case SQL_NG
			'SQLエラー
			apintError = 99
			Call csOutputLogTxt(err.number, "afReportHTML(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar230")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			apintError = SQL_DATA_NONE
			Exit Function
	End Select
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gar230.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'直接設定
	'xobjSvf.AddItemAssign "対象日"     , agstrHeader
	If agintjyoken = 3 Then
		xobjSvf.AddItemAssign "前年対象日"     , agstrHeaderZ
	End If
	Select Case agintSort
		Case 1
			xobjSvf.AddItemAssign "順番名", "業態別"
		Case 2
			xobjSvf.AddItemAssign "順番名", "地区別"
	End Select

	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, agstrSakuseiDate)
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
Function afGraphHTML()
'************************************************************************
'*  関数名　　: Function afGraphHTML() 
'*  版数　　　: 001
'*  機能概要　: グラフ表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/03 Rev 10.3.3 新規作成 by 宮本
'************************************************************************
	Dim xSql
	Dim xobjSvf		'帳票エンジン
	Dim xlngGraphDataCnt
	Dim xarrGraphDataTbl()
	
On Error Resume Next
	
	afGraphHTML = False
	
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'グラフデータ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "     , (SELECT MAX(DATALENGTH(CONVERT(VARCHAR,店舗名称))) FROM SVA_店舗別予算実績表) AS 店舗名称最大バイト数"
	xSql = xSql & "  FROM SVA_G店舗別予算実績表"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrSysDate & "'"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "	  改頁区分,SortCD,店舗CD"
	
	'グラフデータの存在チェック
	Select Case csIsReportDataExist(xSql, True)
		Case SQL_NG
			'SQLエラー
			apintError = 99
			Call csOutputLogTxt(err.number, "afGraphHTML(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar230")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			apintError = SQL_DATA_NONE
			Exit Function
	End Select
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xlngGraphDataCnt, xarrGraphDataTbl, True)
		Case SQL_NG
			'エラー
		    apintError = 99
			Call csOutputLogTxt(err.number, "afGraphHTML(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar230")
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し
			apintError = SQL_DATA_NONE
			Exit Function
	End Select

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'店舗名称のバイト数によって使用するグラフを変更する
	If xarrGraphDataTbl(12,0) > 20 Then
		'レイアウトファイル名
		xobjSvf.pLayoutFileName = "gar230g_1.xml"
	ELSE
		'レイアウトファイル名
		xobjSvf.pLayoutFileName = "gar230g_2.xml"
	End If
	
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
		Call cfSrchWriteEndLog(True, agstrSakuseiDate)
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
sub asPreKensaku()
'************************************************************************
'*  関数名　　: function asPreKensaku() 
'*  版数　　　: 001
'*  機能概要　: SQL文作成(検索時)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/05 Ver 001 版数を001とする  by 宮城
'*  更新履歴　: 2010/03/03 Rev 10.3.3 取得先テーブル変更 by 宮本
'************************************************************************
Dim apintidx
Dim apTotal
	
	'企業CD
	if Request("hidKigyoCdLoop") <> "" then
		agstrKigyoCd = Request("hidKigyoCdLoop")
	else
		agstrKigyoCd = apstrKigyoCdLoop
	end if
	
	'店舗CD
	If Right(Session("PROCID"),1) <> "0" Then
		if Request("hidTenpoCdCSVLoop") <> "" then
			agstrTenpoCd = Request("hidTenpoCdCSVLoop")
		else
			agstrTenpoCd = apstrTenpoCdCSVLoop
		end if
	End If
	
	'件数の取得
	agstrSql = "select 企業CD from SVA_店舗別予算実績表 where 集計ﾌﾗｸﾞ = 1"	
	agstrSql = agstrSql & " AND SESSIONID='" & Session.SessionID & "'"
	agstrSql = agstrSql & " AND 作成日時='" & agstrSysDate & "'"
	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(agstrSql,apTotal,agstrTblData,True)
	select case agblnResultFlg
	case SQL_NG
		call csOutputLogTxt(err.number, "asPreKensaku(crw.asp):" & err.Description & "【SQL】" & agstrSql, "Error",Session("PROCID"))
		exit sub
	end select
	
'	agstrSql = "select 店舗CD,店舗名称,集計ﾌﾗｸﾞ,Sortcd,sortNM,予算客数," 
'	agstrSql = agstrSql & " 予算金額,予算客単価,実績客数,実績金額,実績客単価,前年客数,前年金額,前年客単価,企業CD " 
'	agstrSql = agstrSql & " from SVA_店舗別予算実績表"
'	agstrSql = agstrSql & " WHERE SESSIONID='" & Session.SessionID & "'"
'	agstrSql = agstrSql & " AND 作成日時='" & agstrSysDate & "'"
'	agstrSql = agstrSql & "  order by sortcd,集計ﾌﾗｸﾞ,店舗CD"

	'別企業での同業態・同地区対策：企業ごとにデータを作成しているため企業が異なる同業態・同地区の
	'見出しと小計が複数できるので集計している（単価は、明細行以外は表示する時に算出しているため問題なし）
	'閉店店舗ﾘﾝｸなし処理追加
	agstrSql = "SELECT A.店舗CD" 
	agstrSql = agstrSql & " ,A.店舗名称"
	agstrSql = agstrSql & " ,A.集計ﾌﾗｸﾞ"
	agstrSql = agstrSql & " ,A.Sortcd"
	agstrSql = agstrSql & " ,A.sortNM"
	agstrSql = agstrSql & " ,A.予算客数"
	agstrSql = agstrSql & " ,A.予算金額"
	agstrSql = agstrSql & " ,A.予算客単価"
	agstrSql = agstrSql & " ,A.実績客数"
	agstrSql = agstrSql & " ,A.実績金額"
	agstrSql = agstrSql & " ,A.実績客単価"
	agstrSql = agstrSql & " ,A.前年客数"
	agstrSql = agstrSql & " ,A.前年金額"
	agstrSql = agstrSql & " ,A.前年客単価"
	agstrSql = agstrSql & " ,A.企業CD"
	agstrSql = agstrSql & " ,(CASE WHEN B.店舗CD IS NULL THEN 0 ELSE 1 END) AS 閉店店舗"
	agstrSql = agstrSql & "  FROM("
	agstrSql = agstrSql & "		SELECT 店舗CD"
	agstrSql = agstrSql & "		  ,店舗名称"
	agstrSql = agstrSql & "		  ,集計ﾌﾗｸﾞ"
	agstrSql = agstrSql & "		  ,Sortcd"
	agstrSql = agstrSql & "		  ,sortNM"
	agstrSql = agstrSql & "		  ,予算客数"
	agstrSql = agstrSql & "		  ,予算金額"
	agstrSql = agstrSql & "		  ,予算客単価"
	agstrSql = agstrSql & "		  ,実績客数"
	agstrSql = agstrSql & "		  ,実績金額"
	agstrSql = agstrSql & "		  ,実績客単価"
	agstrSql = agstrSql & "		  ,前年客数"
	agstrSql = agstrSql & "		  ,前年金額"
	agstrSql = agstrSql & "		  ,前年客単価"
	agstrSql = agstrSql & "		  ,企業CD " 
	agstrSql = agstrSql & "	   FROM SVA_店舗別予算実績表"
	agstrSql = agstrSql & "	   WHERE SESSIONID='" & Session.SessionID & "'"
	agstrSql = agstrSql & "		AND 作成日時='" & agstrSysDate & "'"
	agstrSql = agstrSql & "		AND 集計ﾌﾗｸﾞ IN(1,3)"
	agstrSql = agstrSql & "	   UNION ALL"
	agstrSql = agstrSql & "		SELECT MAX(店舗CD) AS 店舗CD"
	agstrSql = agstrSql & "		  ,MAX(店舗名称) AS 店舗名称"
	agstrSql = agstrSql & "		  ,集計ﾌﾗｸﾞ"
	agstrSql = agstrSql & "		  ,Sortcd"
	agstrSql = agstrSql & "		  ,sortNM"
	agstrSql = agstrSql & "		  ,SUM(予算客数) AS 予算客数"
	agstrSql = agstrSql & "		  ,SUM(予算金額) AS 予算金額"
	agstrSql = agstrSql & "		  ,MAX(予算客単価) AS 予算客単価"
	agstrSql = agstrSql & "		  ,SUM(実績客数) AS 実績客数"
	agstrSql = agstrSql & "		  ,SUM(実績金額) AS 実績金額"
	agstrSql = agstrSql & "		  ,MAX(実績客単価) AS 実績客単価"
	agstrSql = agstrSql & "		  ,SUM(前年客数) AS 前年客数"
	agstrSql = agstrSql & "		  ,SUM(前年金額) AS 前年金額"
	agstrSql = agstrSql & "		  ,MAX(前年客単価) AS 前年客単価"
	agstrSql = agstrSql & "		  ,MAX(企業CD) AS 企業CD " 
	agstrSql = agstrSql & "	   FROM SVA_店舗別予算実績表"
	agstrSql = agstrSql & "	   WHERE SESSIONID='" & Session.SessionID & "'"
	agstrSql = agstrSql & "		AND 作成日時='" & agstrSysDate & "'"
	agstrSql = agstrSql & "		AND 集計ﾌﾗｸﾞ IN(0,2)"
	agstrSql = agstrSql & "		GROUP BY"
	agstrSql = agstrSql & "		 集計ﾌﾗｸﾞ"
	agstrSql = agstrSql & "		,sortcd"
	agstrSql = agstrSql & "		,sortNM"
	agstrSql = agstrSql & "	) A"
	agstrSql = agstrSql & "	 LEFT JOIN (SELECT M_店舗.企業CD"
	agstrSql = agstrSql & "			          , M_店舗.店舗CD"
	agstrSql = agstrSql & "				 FROM M_店舗"
	agstrSql = agstrSql & "				 LEFT JOIN M_店舗詳細"
	agstrSql = agstrSql & "				  ON M_店舗.企業CD = M_店舗詳細.企業CD"
	agstrSql = agstrSql & "				  AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	agstrSql = agstrSql & "			 LEFT JOIN M_企業修正"
	agstrSql = agstrSql & "				  ON M_店舗.企業CD = M_企業修正.企業CD"
	agstrSql = agstrSql & "				 WHERE M_店舗.企業CD = " & agstrKigyoCd  
	If Right(Session("PROCID"),1) <> "0" Then
		agstrSql = agstrSql & "				 AND M_店舗.店舗CD IN (" & agstrTenpoCd & ")"
	End If
	agstrSql = agstrSql & "				  AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	agstrSql = agstrSql & "				       THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	agstrSql = agstrSql & "					   ELSE '9999/99/99' END) < '" & apstrKitenbi & "'"
	agstrSql = agstrSql & "				) B"
	agstrSql = agstrSql & "	 ON A.企業CD = B.企業CD"
	agstrSql = agstrSql & "	 AND A.店舗CD = B.店舗CD"
	agstrSql = agstrSql & "  ORDER BY A.sortcd,A.企業CD,A.集計ﾌﾗｸﾞ,A.店舗CD"
	
	'検索データの取得
	aglngRcdNum = Request("hidRcdNumber")
	agblnResultFlg = cfMkSearchTbl(agstrSql,Request("hidKensakuHoukou"),HYOUJI_KENSU,aglngRcdNum,aglngTotalData,agstrTblData,true)
	select case agblnResultFlg
	case SQL_NG
		call csOutputLogTxt(err.number, "asPreKensaku(crw.asp):" & err.Description & "【SQL】" & agstrSql, "Error",Session("PROCID"))
		exit sub
	end select
	
	'件数セット(ページ数用＆対象件数)
	aglngPageTotal = aglngTotalData
	aglngTotalData = apTotal
	
end sub

Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/05 Ver 001 版数を001とする  by 宮城
'*  更新履歴　: 2010/03/03 Rev 10.3.3 asErrorHTMLより引数削除 by 宮本
'************************************************************************
	'HTML作成
	Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
	Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用

	call asPreKensaku
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理 
		call asErrorHTML()
		exit sub
	case SQL_NG
	'エラー
		call asErrorHTML()
		exit sub
	end select	
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

	'ページ判定処理
	select case agblnResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
		apblnNextBtn = ""
		apblnBackBtn = "<input type=button value='前ページ' name=btnBack onclick='frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();'>"
	case BUTTON_BOTH
	'途中のページのときの処理
		apblnNextBtn = "<input type=button value='次ページ' name=btnNext onclick='frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();'>"
		apblnBackBtn = "<input type=button value='前ページ' name=btnBack onclick='frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();'>"
	case BUTTON_NEXT
	'最初のページのときの処理
		apblnNextBtn = "<input type=button value='次ページ' name=btnNext onclick='frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();'>"
		apblnBackBtn = ""
	end select
	if agintJyoken = 3 then
		agstrHeaderZ = "前年対象日付  " & cstr(agstrHeaderZ)
	end if
	%>
	<table width=100% height=100% align=center>
	<tr><td width=350px>
	<div id="Layer_Left" style="position:absolute; width:100%; height:100%; z-index:1; left: 5px; top: 5px;">
	<table WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0  height ="25px">
		<tr>
			<td NOWRAP align=center height=15px valign=middle width="20%">
			<%=apblnBackBtn%></td>
			<td align=center WIDTH=60%>
			<table  ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=2>
			<tr>
			<td width=100% height=15px align=center bgcolor=<%=SELL_TABLE_TITLE%>>
				<font color=white>件数：</font>
				<font color=white><STRONG><% = aglngTotalData %></STRONG></font>
				<font color=white>件（<% = aglngRcdNum/HYOUJI_KENSU+1 %> / <% = (aglngPageTotal+HYOUJI_KENSU-1)\HYOUJI_KENSU %>ページ）</FONT></td></tr></table></td>
			<td NOWRAP align=center height=15px valign=middle width="20%">
			<%=apblnNextBtn%></td>
	</tr></table>
	<%	
		'結果表示	
		call asListHTML_Main
	%>
	</body>
	</html>
<%
end sub
%>

<%
Sub asListHTML_Main()
'************************************************************************
'*  関数名　　: Sub asListHTML_Main() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/06 Ver 001 版数を001とする  by 宮城
'*  更新履歴　: 2010/03/03 Rev 10.3.3 FCｼﾞｰ・SVR対応、hiddenに基点日を格納 by 宮本
'************************************************************************
	Dim apintidx			'ループカウンタ
	Dim apstrlinkHtml_H
	Dim asstrPara1

	
	%>
	<table WIDTH="350px" height="18px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<form action="crw.asp" method="post" name="frmChgPage" target="fraMeisai">
		<tr height=18px>
		    <TD align="center" bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="20%" colspan="1"><FONT color="white">店舗ｺｰﾄﾞ</FONT></TD>
		    <TD align="center" bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="80%" colspan="1"><FONT color="white">店舗</FONT></TD>
				<input type="hidden" name="hidKensakuHoukou">
				<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
				<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
				<INPUT type="hidden" name="hidRecCnt" value="<%=ubound(agstrTblData,2)%>"> <%'表示行数%>
				<input type="hidden" name="rdoJyoken" value="<% = agintJyoken %>">
				<input type="hidden" name="rdoSort" value="<% = agintsort %>">
				<input type="hidden" name="rdoZennen" value="<% = agintZennen %>">
				<input type="hidden" name="rdoUriage" value="<% = Request("rdoUriage") %>">
				<input type="hidden" name="TaisyoTo_Year" value="<% = agstrTY %>">
				<input type="hidden" name="TaisyoTo_Month" value="<% = agstrTM %>">
				<input type="hidden" name="TaisyoTo_Day" value="<% = agstrTD %>">
				<input type="hidden" name="TaisyoFrom_Year" value="<% = agstrFY %>">
				<input type="hidden" name="TaisyoFrom_Month" value="<% = agstrFM %>">
				<input type="hidden" name="TaisyoFrom_Day" value="<% = agstrFD %>">
				<input type="hidden" name="hidEditFlg" value="<% = Request("hidEditFlg") %>">
				<input type="hidden" name="selDayPerPage" value="<% = Request("selDayPerPage") %>">
				<input type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
				<input type="hidden" name="hidSyuS" value="<% = agintSyuS %>">
				<input type="hidden" name="hidSyuY" value="<% = agintSyuY %>">
				<input type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
				<input type="hidden" name="hidNendoFlg" value="<% = agintNendoFlg %>">
				<input type="hidden" name="hidGetudoFlg" value="<% = agintGetudoFlg %>">
				<input type="hidden" name="hidnextpage" value="1">
				<input type="hidden" name="hidWkTime" value="<%=agstrSysDate%>">
				<input type="hidden" name="hidKitenbi" value="<% = apstrKitenbi %>">
				<input type="hidden" name="hidKigyoCdLoop" value="<% = agstrKigyoCd %>">
				<input type="hidden" name="hidTenpoCdCSVLoop" value="<% = agstrTenpoCd %>">
 		</tr>
		<%for apintidx = 0 to ubound(agstrTblData,2)
			%><tr id="trDataRow<%=apintidx %>" height="18px"><%
			select case agstrTblData(2,apintidx)
			case "1" '通常出力%>
					<td nowrap width="20%" align="right" bgcolor="<%=SELL_TABLE_FIELD%>">
					<%
						Select Case Right(Session("PROCID"),1)
						Case "0"
							'★ 通常企業 ★
							'店舗CD
							asstrPara1 = right("0000" & agstrTblData(0,apintidx),4)	
						Case "1","3"
							'★ ｻﾞｰ企業 ★,★ SVR ★
							'企業CD+店舗CD
							asstrPara1 = right("00000000" & agstrTblData(14,apintidx),8) & right("0000" & agstrTblData(0,apintidx),4)
						End Select
					%>
					<%if agstrTblData(15,apintidx) = 0 then '閉店店舗判断処理%>
						<%if agintJyoken = 3 then '日別%>
							<A href="javascript:parent.fraTitle.asOpenWin('<%=asstrPara1%>','<%= agstrTblData(1,apintidx)%>','<%=agstrLinkNendo%>',<%=agintJyoken%>,<%=cint(agintZennen)-1%>,<%=cint(Request("rdoUriage"))-1%>);"><% =agstrTblData(0,apintidx)%></A>
						<%else%>
							<A href="javascript:parent.fraTitle.asOpenWin('<%=asstrPara1%>','<%= agstrTblData(1,apintidx)%>','<%=agstrLinkNendo%>',<%=agintJyoken%>, 0,<%=cint(Request("rdoUriage"))-1%>);"><% =agstrTblData(0,apintidx)%></A>
						<%end if%>
					<%else%>
						<% =agstrTblData(0,apintidx)%>
					<%end if%>
					</td>
					<td NOWRAP width="80%" ALIGN="left" bgcolor="<%=SELL_TABLE_FIELD%>">
						<font id="idTenpoNM<%=apintidx %>"><% = cstr(cfSetSpace(agstrTblData(1,apintidx)))%></font>
					</td>
			<%case "0" '小見出し%>
					<td NOWRAP width="100%" ALIGN="left" bgcolor="lightsalmon" colspan="2">
						<font id="idTenpoNM<%=apintidx %>" color="black"><% = cstr(agstrTblData(3,apintidx)) & "　　" & cstr(cfSetSpace(agstrTblData(4,apintidx)))%></font>
					</td>
			<%case "2" '小計%>
					<td NOWRAP width="100%" ALIGN="left" bgcolor="lightsalmon" colspan="2">
						<font id="idTenpoNM<%=apintidx %>" color="black"><% = cstr(cfSetSpace(agstrTblData(4,apintidx))) & "　　" %>合計</font>
					</td>
			<%case "3" '総合計%>
				<td NOWRAP width="100%" ALIGN="center" bgcolor="lightcoral" colspan="2">
					<font id="idTenpoNM<%=apintidx %>" color="black">総合計</font>
				</td>
			<%end select		 
			%></tr>
<%		next%>
	</table></div></td></form>

<%
	'画面右側のHTML作成
	call asListHTML_right
end sub
%>

<%
Sub asListHTML_right()
'************************************************************************
'*  関数名　　: Sub asListHTML_right() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/06 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apintidx			'ループカウンタ
	Dim apstrEigyoshoNm		'営業所名
	Dim Fcolor
	Dim Mcolor
	Dim YosanhiKyaku
	Dim YosanhiKingaku
	Dim ZennenhiKyaku
	Dim ZennenhiKingaku
	
	
%>
	<!--明細-->
	<td>
	<div id="Layer_Right" style="position:absolute; width:100%; height:100%; overflow: auto;z-index:1; left: 354px; top: 0px;">
	<table height=30px><tr><td width="900px" nowrap></td>
			<td width="200px" nowrap><font  style="font-size:10pt"><%=cstr(agstrHeaderZ)%>&nbsp;</font></td></tr></table>
	<table WIDTH="1060px" height="18px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<!--ﾍｯﾀﾞｰ部-->
		<tr height=18px>
			<TD align=center bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="90px"><font color="white">予算客数</font></TD>
			<TD align=center bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="70px"><font color="white">予算客単価</font></TD>
			<TD align=center bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="100px"><font color="white">予算金額</font></TD>
			<TD align=center bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="90px"><font color="white">実績客数</font></TD>
			<TD align=center bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="70px"><font color="white">予算比</font></TD>

			<TD align=center bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="70px"><font color="white">実績客単価</font></TD>
			<TD align=center bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="100px"><font color="white">実績金額</font></TD>
			<TD align=center bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="70px"><font color="white">予算比</font></TD>
			<TD align=center bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="90px"><font color="white">前年客数</font></TD>
			<TD align=center bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="70px"><font color="white">前年比</font></TD>
			
			<TD align=center bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="70px"><font color="white">前年客単価</font></TD>
			<TD align=center bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="100px"><font color="white">前年金額</font></TD>
			<TD align=center bgColor="<% = SELL_TABLE_TITLE %>" NOWRAP width="70px"><font color="white">前年比</font></TD>
			
		</tr>
		
		<%
		for apintidx = 0 to ubound(agstrTblData,2)
			select case  agstrTblData(2,apintidx) 
			case "1"
				Fcolor = SELL_TABLE_FIELD
				Mcolor = "black"
			case "2","0"
				Fcolor = "lightsalmon"
				Mcolor = "black"
			case "3"
				Fcolor = "lightcoral"
				Mcolor = "black"
			
			end select
			'客単価
			if agstrTblData(2,apintidx)  <> "1" then
				if agstrTblData(5,apintidx) <> "0" and agstrTblData(6,apintidx) <> "0" then
					agstrTblData(7,apintidx) = round(ccur(agstrTblData(6,apintidx)) / ccur(agstrTblData(5,apintidx)),0) '予算客単価
				else
					agstrTblData(7,apintidx) = "0"
				end if
				if agstrTblData(8,apintidx) <> "0" and agstrTblData(9,apintidx) <> "0" then
					agstrTblData(10,apintidx) = round(ccur(agstrTblData(9,apintidx)) / ccur(agstrTblData(8,apintidx)),0) '実績客単価
				else
					agstrTblData(10,apintidx) = "0"
				end if
				if agstrTblData(11,apintidx) <> "0" and agstrTblData(12,apintidx) <> "0" then
					agstrTblData(13,apintidx) = round(ccur(agstrTblData(12,apintidx)) / ccur(agstrTblData(11,apintidx)),0) '前年客単価
				else
					agstrTblData(13,apintidx) = "0"
				end if				
			end if
			'比率
			if agstrTblData(5,apintidx) <> "0" and agstrTblData(8,apintidx) <> "0" then
				YosanhiKyaku = FormatNumber(ccur(agstrTblData(8,apintidx)) / ccur(agstrTblData(5,apintidx)) * 100,1) '客数予算比
			else
				YosanhiKyaku = "0.0"
			end if
			if agstrTblData(6,apintidx) <> "0" and agstrTblData(9,apintidx) <> "0" then
				YosanhiKingaku = FormatNumber(ccur(agstrTblData(9,apintidx)) / ccur(agstrTblData(6,apintidx)) * 100,1) '金額予算比
			else
				YosanhiKingaku = "0.0"
			end if
			if agstrTblData(8,apintidx) <> "0" and agstrTblData(11,apintidx) <> "0" then
				ZennenhiKyaku = FormatNumber(ccur(agstrTblData(8,apintidx)) / ccur(agstrTblData(11,apintidx)) * 100,1) '客数前年比
			else
				ZennenhiKyaku = "0.0"
			end if
			if agstrTblData(9,apintidx) <> "0" and agstrTblData(12,apintidx) <> "0" then
				ZennenhiKingaku = FormatNumber(ccur(agstrTblData(9,apintidx)) / ccur(agstrTblData(12,apintidx)) * 100,1) '金額前年比
			else
				ZennenhiKingaku = "0.0"
			end if
			if agstrTblData(2,apintidx) = "0" then%>
			<tr id="trDataRow<%=apintidx %>" height=18px>
				<td NOWRAP width="90px" ALIGN="right" bgcolor="<% = Fcolor%>"><font id="idKyakuY<%=apintidx %>" color="<%=Mcolor%>">　</font></td>
				<td NOWRAP width="70px" ALIGN="right" bgcolor="<% = Fcolor %>"><font id="idTankaY<%=apintidx %>"color="<%=Mcolor%>">　</font></td>
				<td NOWRAP width="100px" ALIGN="right" bgcolor="<% = Fcolor%>"><font id="idKingakuY<%=apintidx %>" color="<%=Mcolor%>">　</font></td>
				<td NOWRAP width="90px" ALIGN="right" bgcolor="<% = Fcolor %>"><font id="idKyakuJ<%=apintidx %>" color="<%=Mcolor%>">　</font></td>
				<td NOWRAP width="70px" ALIGN="right" bgcolor="<% = Fcolor %>"><font id="idKyakuHiJ<%=apintidx %>" color="<%=Mcolor%>">　</font></td>
				<td NOWRAP width="70px" ALIGN="right" bgcolor="<% = Fcolor %>"><font id="IdTankaJ<%=apintidx %>" color="<%=Mcolor%>">　</font></td>
				<td NOWRAP width="100px" ALIGN="right" bgcolor="<% = Fcolor %>"><font id="idKingakuJ<%=apintidx %>" color="<%=Mcolor%>">　</font></td>
				<td NOWRAP width="70px" ALIGN="right" bgcolor="<% = Fcolor%>"><font id="idKingakuHiZ<%=apintidx %>" color="<%=Mcolor%>">　</font></td>
				<td NOWRAP width="90px" ALIGN="right" bgcolor="<% = Fcolor %>"><font id="idKyakuZ<%=apintidx %>" color="<%=Mcolor%>">　</font></td>
				<td NOWRAP width="70px" ALIGN="right" bgcolor="<% = Fcolor %>"><font id="idKyakuHiZ<%=apintidx %>" color="<%=Mcolor%>">　</font></td>
				<td NOWRAP width="70px" ALIGN="right" bgcolor="<% = Fcolor %>"><font id="idTankaZ<%=apintidx %>" color="<%=Mcolor%>">　</font></td>
				<td NOWRAP width="100px" ALIGN="right" bgcolor="<% = Fcolor %>"><font id="idKingakuZ<%=apintidx %>" color="<%=Mcolor%>">　</font></td>
				<td NOWRAP width="70px" ALIGN="right" bgcolor="<% = Fcolor %>"><font id="idKingakuHiZ<%=apintidx %>" color="<%=Mcolor%>">　</font></td>
			</tr>
			<%else%>
			<tr id="trDataRow<%=apintidx %>" height=18px>
				<td NOWRAP width="90px" ALIGN="right" bgcolor="<% = Fcolor%>"><font id="idKyakuY<%=apintidx %>" color="<%=Mcolor%>"><% =  cfChgKingaku(agstrTblData(5,apintidx)) %></font></td>
				<td NOWRAP width="70px" ALIGN="right" bgcolor="<% = Fcolor %>"><font id="idTankaY<%=apintidx %>" color="<%=Mcolor%>"><% = cfChgKingaku(agstrTblData(7,apintidx)) %></font></td>
				<td NOWRAP width="100px" ALIGN="right" bgcolor="<% = Fcolor%>"><font id="idKingakuY<%=apintidx %>" color="<%=Mcolor%>"><%=cfChgKingaku(agstrTblData(6,apintidx))%></font></td>
				<td NOWRAP width="90px" ALIGN="right" bgcolor="<% = Fcolor %>"><font id="idKyakuJ<%=apintidx %>" color="<%=Mcolor%>"><% = cfChgKingaku(agstrTblData(8,apintidx)) %></font></td>
				<td NOWRAP width="70px" ALIGN="right" bgcolor="<% = Fcolor %>"><font id="idKyakuHiJ<%=apintidx %>" color="<%=Mcolor%>"><% = YosanhiKyaku %>%</font></td>
				<td NOWRAP width="70px" ALIGN="right" bgcolor="<% = Fcolor %>"><font id="IdTankaJ<%=apintidx %>" color="<%=Mcolor%>"><% = cfChgKingaku(agstrTblData(10,apintidx)) %></font></td>
				<td NOWRAP width="100px" ALIGN="right" bgcolor="<% = Fcolor %>"><font id="idKingakuJ<%=apintidx %>" color="<%=Mcolor%>"><% = cfChgKingaku(agstrTblData(9,apintidx)) %></font></td>
				<td NOWRAP width="70px" ALIGN="right" bgcolor="<% = Fcolor%>"><font id="idKingakuHiZ<%=apintidx %>" color="<%=Mcolor%>"><%=YosanhiKingaku%>%</font></td>
				<td NOWRAP width="90px" ALIGN="right" bgcolor="<% = Fcolor %>"><font id="idKyakuZ<%=apintidx %>" color="<%=Mcolor%>"><% = cfChgKingaku(agstrTblData(11,apintidx)) %></font></td>
				<td NOWRAP width="70px" ALIGN="right" bgcolor="<% = Fcolor %>"><font id="idKyakuHiZ<%=apintidx %>" color="<%=Mcolor%>"><% = ZennenhiKyaku %>%</font></td>
				<td NOWRAP width="70px" ALIGN="right" bgcolor="<% = Fcolor %>"><font id="idTankaZ<%=apintidx %>" color="<%=Mcolor%>"><% = cfChgKingaku(agstrTblData(13,apintidx)) %></font></td>
				<td NOWRAP width="100px" ALIGN="right" bgcolor="<% = Fcolor %>"><font id="idKingakuZ<%=apintidx %>" color="<%=Mcolor%>"><% = cfChgKingaku(agstrTblData(12,apintidx)) %></font></td>
				<td NOWRAP width="70px" ALIGN="right" bgcolor="<% = Fcolor %>"><font id="idKingakuHiZ<%=apintidx %>" color="<%=Mcolor%>"><% =  ZennenhiKingaku %>%</font></td>
			</tr>
			<%end if%>
<%		next%>
	</table></div>
	</td></tr></table>
<%
end sub

sub asSetFont(apstrNm,apintSize,apblnBold)
'************************************************************************
'*  関数名　　: sub asSetFont()
'*  版数　　　: 001
'*  機能概要　: グラフのフォントの設定
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/09/26 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim Font

	Set Font = apstrNm 
	Font.Name = "ＭＳ Ｐゴシック"
	Font.Charset = 128 '日本語を設定
	Font.Size = apintSize
	Font.Bold = apblnBold

end sub

function afRoundNumber(apcurNumber)
'************************************************************************
'*  関数名　　: function afRoundNumber()
'*  版数　　　: 001
'*  機能概要　: 小数第2位を四捨五入する
'*  引数　　　: apcurNumber(in) 変換対象数値
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: 2001/10/11 Ver 001 版数を001とする  by 中本
'************************************************************************
Dim aplngRate		'桁数
Dim apResult		'変換後数値
Dim apResultInt

	if apcurNumber = 0 then 
		afRoundNumber = apcurNumber
	end if

	apcurNumber = ccur(apcurNumber) * 100
	apcurNumber = clng(apcurNumber)
	
	if clng(Right(cstr(apcurNumber),1)) >= 5 then
		apcurNumber = apcurNumber + 10
	end if	
	
	apcurNumber = clng(ccur(apcurNumber) / 10)	
	
	'数値設定
	apcurNumber = ccur(apcurNumber) / 10
	afRoundNumber = FormatNumber(apcurNumber,1,-1)	
	
end function

Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError(IN):SQL_DATA_NONE･･･ﾃﾞｰﾀ無し・SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/24 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

	'エラー分別
	select case apintError
		case SQL_DATA_NONE
			apstrMsg = "検索データはありませんでした"
			
			'操作監視履歴(検索終了)
			if PG_KANSHI="ON" then
				call cfSrchWriteEndLog(true,agstrSakuseiDate)
			end if
					
		case SQL_NG
			apstrMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
		case SQL_DATA_DEL
			apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		case 10
			apstrMsg = "決算日が設定されていません"
		case 11
			apstrMsg = "月度ﾌﾗｸﾞが設定されていません"
		case else
			apstrMsg = "WKテーブルの作成に失敗しました"
'		case else
'			apstrMsg = apintError
	end select
	
	'HTML作成
%>
<%	if (agintEditFlg = 3) then %>
		<body><!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
<%	else%>
		<body>
<%	end if%>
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
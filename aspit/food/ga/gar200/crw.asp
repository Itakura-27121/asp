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
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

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
	parent.fraCommand.imgPreview.removeAttribute("disabled");
	parent.fraCommand.imgPreview.src="../images/preview.gif";
	parent.fraCommand.imgGraph.removeAttribute("disabled");
	parent.fraCommand.imgGraph.src="../images/graph.gif";
}
-->
</script>
<%
'■変数宣言
Dim apstrKigyoCd				'企業CD
Dim apstrTenpoCd				'店舗CD
Dim apstrKigyoKbn				'企業区分
Dim apstrSysDate				'システム日付
Dim apblnFlgOutputSumKigyo		'企業総合計出力フラグ
Dim apblnFlgOutputSumTenpo		'店舗総合計出力フラグ
Dim apblnFlgTenpoNoSelect		'店舗選択無しフラグ
Dim apblnFlgTenpoMultiSelect	'店舗複数選択フラグ
'出力対象期間
Dim apstrDateF					'対象日FROM
Dim apstrDateT					'対象日TO
Dim apstrDateF_Zen				'対象日FROM(前年)
Dim apstrDateT_Zen				'対象日TO(前年)
Dim apstrSyuSyonichi_Cal		'週初日（暦上）
'ループ処理用変数
Dim apstrKigyoCdLoop			'ﾙｰﾌﾟ処理内企業CD
Dim apstrTenpoCdCSVLoop			'ﾙｰﾌﾟ処理内店舗CDCSV
Dim apintKigyoCdLoopCnt			'企業CDﾙｰﾌﾟの回数 - 1
Dim aparrKigyoLoopDataTbl		'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoCSVLoopDataTbl	'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列
'企業マスタ設定値
Dim apstrKessanM				'決算月
Dim apstrKessanD				'決算日
Dim apintNendoFlg				'年度ﾌﾗｸﾞ
Dim apintGetudoFlg				'月度ﾌﾗｸﾞ
Dim apstrSyu_Syonichi			'週初日
Dim apintSyu_Yobi				'週初曜日

Dim apstrDate					'対象期間
Dim apintBHolidayFlg			'休前日集計ﾌﾗｸﾞ

dim agstrSysDate
Dim aglngKigyoCd				'所属企業コード
Dim agintJyoken					'検索条件
Dim agstrNengetu				'対象年月
Dim agstrTenponm				'店舗名
Dim agstrTenpoData				'店舗選択ﾃﾞｰﾀ(一次元配列)
Dim agstrDateF					'対象日FROM
Dim agstrDateT					'対象日TO
Dim agstrHeader					'対象日ﾍｯﾀﾞ
Dim agstrMeisaiTenpo			'店舗ｺｰﾄﾞｽﾄｱﾄﾞ用
Dim agintSort					'ｿｰﾄ順
Dim apstrUriage					'表示金額(1:純売上 2:総売上)
Dim agstrSql					'SQL文
Dim agintNendoFlg				'年度ﾌﾗｸﾞ
Dim agintGetudoFlg				'月度ﾌﾗｸﾞ
Dim agintGoukeiFLG				'合計ﾌﾗｸﾞ
Dim agintEditFlg				'表示方法
Dim aglngTotalData
Dim agstrTblData()
Const agHYOJI_GRAPH   = "1"		'検索結果表示：グラフ
Const agHYOJI_PREVIEW = "2"		'検索結果表示：プレビュー
const apintTHISYEAR = 0
const apintLASTYEAR = 1

Dim apintError					'ｴﾗｰｺｰﾄﾞ	
'---ins-sta Rev 1.2.0 by にしむら
dim agstrGrfTitle				'グラフタイトル
'---ins-end Rev 1.2.0


call asMain

Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/22 Ver 001 版数を001とする  by 宮城
'*          　: 2010/02/13 Ver 002 FCジー・SVF化　機能追加 by 弓山
'*　　　　　　: 2011/02/10 Rev 11.2.10 総売上表示対応 by 神田
'************************************************************************
	
	Dim apintIndex		'ﾙｰﾌﾟｶｳﾝﾀ	
	
	Dim xIdx			'ﾙｰﾌﾟｶｳﾝﾀ
	Dim xTempFromDate		'一時保存用変数(対象日From)
	Dim xTempEndDate		'一時保存用変数(対象日To)
	
	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub

'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆

	'データベース接続
	if not cfConnectDatabase() then exit sub

	'表示方法	
	agintEditFlg		= Request("hidEditFlg")	

	if (agintEditFlg = agHYOJI_PREVIEW) then 
		'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
'		call csClrRPTSTATUS()
		'帳票作成処理開始ﾒｯｾｰｼﾞ表示
'		call csSetRPTSTATUS()
	end if	
	
	'----------------------------------------------
	'　セッション値・前画面での入力値を取得
	'----------------------------------------------
	apstrKigyoCd		= Trim(CStr(Session("wk_ComCD")))				'企業CD
	apstrTenpoCd		= Trim(CStr(Session("wk_BrcCD")))				'店舗CD
	apstrKigyoKbn       = Trim(CStr(Session("wk_ComType")))				'企業区分
	
	'企業CD
	aglngKigyoCd		= Request("hidKigyoCd")
	'ｿｰﾄ順
	agintSort			= Request("rdoSort")
	'表示金額
	apstrUriage			= Cstr(Cint(Trim(Request("rdoUriage"))))
	'対象年月
	agstrNengetu		= Request("TaisyoYear") & "/" & Request("TaisyoMonth")
		
	'作成日時ｾｯﾄ
	agstrSysDate = cfSetDatetime()
	apstrSysDate = agstrSysDate

	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,agstrSysDate)
	end if

	'----------------------------------------------
	'　処理対象企業、店舗の設定
	'----------------------------------------------
	If Not afSetOutputKigyoTenpo() Then
		Call asErrorHTML()
		Exit Sub
	End If


	'----------------------------------------------
	'　企業毎ループでワーク登録処理実行
	'----------------------------------------------
	'▽▽▽▽ 企業毎ループここから ▽▽▽▽
	For xIdx = 0 To (apintKigyoCdLoopCnt - 1)
		
		'処理対象企業CD、店舗CDのセット
		apstrKigyoCdLoop = aparrKigyoLoopDataTbl(xIdx)
		apstrTenpoCdCSVLoop = aparrTenpoCSVLoopDataTbl(xIdx)
		
		'処理対象店舗がある場合のみ以降の処理を行う
		If apstrTenpoCdCSVLoop <> "" Then
		
			'企業マスタ設定取得
			If (afGetKigyoMData = False) Then
				Call cfCloseDatabase
				Call asErrorHTML()
				Exit Sub
			End If
		
			'日付ﾃﾞｰﾀｹﾞｯﾄ
			if  (afGetHiduke=false) then
				Call asErrorHTML
				exit sub
			end if
		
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


	'☆☆☆　Satus表示　☆☆☆☆
			call csSetPGSTATUS_Bar(5)
	'☆☆☆　Satus表示　☆☆☆☆

			'検索結果表示
'			if agintEditFlg = agHYOJI_GRAPH then	
				'「グラフ」押下時
'				if (afGetGraphData=false) then
'					Call cfCloseDatabase
'					Call asErrorHTML
'					exit sub
'				end if
'			else	
				'ワークデータ作成
				if (afSetSQL=false) then 
					Call cfCloseDatabase
					Call asErrorHTML
					exit sub
				end if
'			end if
		end if
	Next
	'△△△△ 企業毎ループここまで △△△△
	
	'----------------------------------------------
	'　グラフデータ・合計データ出力処理
	'----------------------------------------------
	If agintEditFlg = 1 Then
		'『グラフ』押下時、グラフ用データの出力
'		If (apintKigyoCdLoopCnt = 0) Or apblnFlgOutputSumKigyo Then
			'出力対象企業が一つだけ、または複数でも企業計出力が可能な場合のみデータを作成
			If (afInsertWkData_Graph() = False) Then
				Call cfCloseDatabase
				Call asErrorHTML
				Exit Sub
			End If
'		End If
	Else
		'『プレビュー』押下時、合計データの登録
		If apblnFlgOutputSumKigyo Or apblnFlgOutputSumTenpo Then
			'合計データ出力フラグが立っている場合のみ
			If (afInsertWkDataSummary() = False) Then
				Call cfCloseDatabase
				Call asErrorHTML
				Exit Sub
			End If
		End If
	End If
	
	'データベース切断
	call cfCloseDatabase
	
	'----------------------------------------------
	'　帳票出力処理
	'----------------------------------------------
	If agintEditFlg = agHYOJI_GRAPH Then
		'「グラフ」押下時
		If (afGraphHTML = False) Then
			Call asErrorHTML
			Exit Sub
		End If
	Else
		'「プレビュー」押下時
		If (afReportHTML = False) Then
			Call asErrorHTML
			Exit Sub
		End If

	End If
	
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
	
	'前画面入力値を取得
	xstrReqSelKigyoCSV = Replace(CStr(Request("selKigyo")), " ", "")
	xstrReqSelTenpoCSV = Replace(CStr(Request("selTenpo")), " ", "")
	'店舗選択無しの場合、全店舗分のCSV文字列を取得する
	If InStr(xstrReqSelTenpoCSV, "NOSELECT") <> 0 Then
		apblnFlgTenpoNoSelect  = True
		If Not cfGetTenpoCSV(apstrKigyoCd, Session("LogonId"), 0, Right(Session("PROCID"),1), xstrReqSelTenpoCSV, True, True, "", False) Then
			Call csOutputLogTxt(err.number, "asMain(crw.asp):店舗CSV取得ｴﾗｰ", "Error", "gar200")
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
			Call csOutputLogTxt(err.number, "afSetOutputKigyoTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar200")
			apintError = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			apintError = SQL_DATA_NONE
			Exit Function
		Case SQL_DATA_DEL
			apintError = SQL_DATA_DEL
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
	xSql = xSql & " WHERE 企業CD = " & apstrKigyoCdLoop
	Select Case cfMkArraySearchData(xSql,xintKensu,xstrData,False)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetKigyoMData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar200")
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
	
	xstrHikaku = Request("TaisyoYear") & "/" & Request("TaisyoMonth")
	Call csGetGetudoDate(xstrHikaku,apstrKessanD,apintGetudoFlg,xstrDateF,xstrDateT)
		
	'対象日FROM
	apstrDateF = left(xstrDateF,4) & "/" & mid(xstrDateF,6,2) & "/" & right("00" & xstrDateF,2)
	'対象日TO
	apstrDateT = left(xstrDateT,4) & "/" & mid(xstrDateT,6,2) & "/" & right("00" & xstrDateT,2)

	afGetHiduke = True
End Function

function afSetSQL
'************************************************************************
'*  関数名　　: function afSetSQL() 
'*  版数　　　: 001
'*  機能概要　: SQL文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/22 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim agvalTblData
Dim agvalTblCnt
Dim apstrSelTenpo
Dim apstrSelTenpo_Array
Dim apintIdx
	
	afSetSQL = false
	
	'明細ｾｯﾄ
	apstrSelTenpo	= replace(Request("selTenpo")," ","")
	apstrSelTenpo_Array  = split(cstr(apstrSelTenpo),",",-1,1)

	agstrMeisaiTenpo = ""
	agintGoukeiFLG = 0
	if apstrSelTenpo="" then
		agstrMeisaiTenpo = right("0000" & Request("hidTenpoData"),4)	
	ELSE
		if apstrSelTenpo_Array(0) = "0" then
			agstrMeisaiTenpo = "NOSELECT"
			agintGoukeiFLG = 1	'合計ﾌﾗｸﾞｾｯﾄ
		else		
			for apintIdx = 0 to ubound(apstrSelTenpo_Array)
				agstrMeisaiTenpo = agstrMeisaiTenpo & right("0000" & apstrSelTenpo_Array(apintIdx),4)
			next
		end if	
	end if
	
	'------------------------------------------------------------------------	
	'該当ﾃﾞｰﾀをWKﾃｰﾌﾞﾙに登録
	'------------------------------------------------------------------------	
	if afMkWkTbl(agintGoukeiFLG,agstrSysDate) = false then exit function	
		
	afSetSQL = true
end function

function afMkWkTbl(apintGoukeiFLG,apstrSysDate)
'************************************************************************
'*  関数名　　: function afMkWkTbl() 
'*  版数　　　: 001
'*  機能概要　: WKﾃｰﾌﾞﾙ作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/23 Ver 001 版数を001とする  by 宮城
'*  更新履歴  : 2008/06/23 Rev 8.6.20 休前日対応  by M.Iiduka
'*  更新履歴  : 2010/02/15 Rev 10.2.15 SVF対応  by 弓山
'************************************************************************
dim apstrSql				'検索SQL文
dim apstrSql_GK				'検索SQL文
Dim apintErr				'ｴﾗｰｺｰﾄﾞ
Dim apobjCommand			'ｺﾏﾝﾄﾞ
Dim apstrTenpoData			'指定店舗を0編集してつなげたもの

Dim apstrSelTenpo			'指定店舗
Dim apstrSelTenpo_Array		'指定店舗
Dim apintIdx				'ﾙｰﾌﾟｶｳﾝﾀ
'---ins-sta Rev 1.2.0 by にしむら 日付ﾌｫｰﾏｯﾄ修正
dim apstrZenDate
dim apstrZenMm
dim apstrZenDd
'---ins-end Rev 1.2.0

Dim apstrSort               '出力順


	afMkWkTbl = false

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	'対象期間
	apstrDate = Request("TaisyoYear") & "年" & Request("TaisyoMonth") & "月度   "
	apstrDate = apstrDate & left(apstrDateF,4) & "年" & mid(apstrDateF,6,2) & "月" & right(apstrDateF,2) & "日 ～ "
	apstrDate = apstrDate & left(apstrDateT,4) & "年" & mid(apstrDateT,6,2) & "月" & right(apstrDateT,2) & "日"
	'出力順
	select case agintSort
	case 1
		apstrSort = "曜日順    "
	case 2
		apstrSort = "金額順    "
	case 3
		apstrSort = "客数順    "
	end select
	'休前日集計ﾌﾗｸﾞ
	if request("chkBHoliday") = "on" then
		apintBHolidayFlg = 1
	else
		apintBHolidayFlg = 0
	end if


	'前年対象日From
		if datepart("m",dateadd("yyyy",-1,apstrDateF)) < 10 then
			apstrZenMm = "0" + cstr(datepart("m",dateadd("yyyy",-1,apstrDateF)))
		else
			apstrZenMm = cstr(datepart("m",dateadd("yyyy",-1,apstrDateF)))
		end if
		if datepart("d",dateadd("yyyy",-1,apstrDateF)) < 10 then
			apstrZenDd = "0" + cstr(datepart("d",dateadd("yyyy",-1,apstrDateF)))
		else
			apstrZenDd = cstr(datepart("d",dateadd("yyyy",-1,apstrDateF)))
		end if
		apstrDateF_Zen = cstr(datepart("yyyy",dateadd("yyyy",-1,apstrDateF))) + "/" + apstrZenMm + "/" + apstrZenDd
	'前年対象日To
		if datepart("m",dateadd("yyyy",-1,apstrDateT)) < 10 then
			apstrZenMm = "0" + cstr(datepart("m",dateadd("yyyy",-1,apstrDateT)))
		else
			apstrZenMm = cstr(datepart("m",dateadd("yyyy",-1,apstrDateT)))
		end if
		if datepart("d",dateadd("yyyy",-1,apstrDateT)) < 10 then
			apstrZenDd = "0" + cstr(datepart("d",dateadd("yyyy",-1,apstrDateT)))
		else
			apstrZenDd = cstr(datepart("d",dateadd("yyyy",-1,apstrDateT)))
		end if
		apstrDateT_Zen = cstr(datepart("yyyy",dateadd("yyyy",-1,apstrDateT))) + "/" + apstrZenMm + "/" + apstrZenDd


	'ワークデータ作成
	If (afInsertWkData() = False) Then
		'Call cfCloseDatabase
		Call asErrorHTML
		Exit function
	End If
		
	afMkWkTbl = true
	
end function




Function afInsertWkData()
'************************************************************************
'*  関数名　　: function afInsertWkData() 
'*  版数　　　: 001
'*  機能概要　: WKデータ作成
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: 2010/02/15 Ver 001 版数を001とする by 弓山
'*　更新履歴　: 2011/02/10 Rev 11/2/10 総売上表示 by 神田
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
	
	dim agstrWHERE
	dim agstrWHERE_YOSAN
	dim agstrWHERE_ZEN
	dim agstrJOIN_BHOLIDAY
	
	dim xintTempDateCnt
	Dim xUriage			'表示金額(1:純売上 2:総売上)
	
	afInsertWkData = False

On Error Resume Next

	'----------------------------------------------
	'　表示する金額を設定
	'----------------------------------------------
	If apstrUriage = "2" Then
		xUriage = "総売上"
	Else
		xUriage = "純売上"
	End If
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(apstrKigyoCd, apstrTenpoCd, apstrKigyoKbn, "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		apintError = 99
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gar200")
		Exit Function
	End If

	'----------------------------------------------
	'　対象期間に実績/予算データを持つ店舗CDを取得
	'　　※ 同時に帳票表示名称も取得
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT WK_TBL.企業CD"
	xSql = xSql & "     , " & xstrItemKigyoCD_L   & " AS 企業CDL"
	xSql = xSql & "     , " & xstrItemKigyoNM_L   & " AS 企業名称L"
	xSql = xSql & "     , WK_TBL.店舗CD"
	xSql = xSql & "     , " & xstrItemTenpoNM     & " AS 店舗名称"
	xSql = xSql & "     , " & xstrItemKigyoDisp_R & " AS 企業名称R"
	xSql = xSql & "  FROM (SELECT DISTINCT"
	xSql = xSql & "               A_日別売上F.企業CD"
	xSql = xSql & "             , A_日別売上F.店舗CD"
	xSql = xSql & "          FROM A_日別売上F"
	xSql = xSql & "         WHERE A_日別売上F.企業CD =   " & apstrKigyoCdLoop
	xSql = xSql & "           AND A_日別売上F.店舗CD IN (" & apstrTenpoCdCSVLoop & ")"
	xSql = xSql & "           AND A_日別売上F.売上日 >= '" & apstrDateF & "'"
	xSql = xSql & "           AND A_日別売上F.売上日 <= '" & apstrDateT & "'"
	xSql = xSql & "         UNION "
	xSql = xSql & "        SELECT DISTINCT"
	xSql = xSql & "               A_日別売上予算F.企業CD"
	xSql = xSql & "             , A_日別売上予算F.店舗CD"
	xSql = xSql & "          FROM A_日別売上予算F"
	xSql = xSql & "         WHERE A_日別売上予算F.企業CD =   " & apstrKigyoCdLoop
	xSql = xSql & "           AND A_日別売上予算F.店舗CD IN (" & apstrTenpoCdCSVLoop & ")"
	xSql = xSql & "           AND A_日別売上予算F.売上日 >= '" & apstrDateF & "'"
	xSql = xSql & "           AND A_日別売上予算F.売上日 <= '" & apstrDateT & "'"
	xSql = xSql & "         UNION "
	xSql = xSql & "        SELECT DISTINCT"
	xSql = xSql & "               A_日別売上F.企業CD"
	xSql = xSql & "             , A_日別売上F.店舗CD"
	xSql = xSql & "          FROM A_日別売上F"
	xSql = xSql & "         WHERE A_日別売上F.企業CD =   " & apstrKigyoCdLoop
	xSql = xSql & "           AND A_日別売上F.店舗CD IN (" & apstrTenpoCdCSVLoop & ")"
	xSql = xSql & "           AND A_日別売上F.売上日 >= '" & apstrDateF_Zen & "'"
	xSql = xSql & "           AND A_日別売上F.売上日 <= '" & apstrDateT_Zen & "'"
	xSql = xSql & "       ) WK_TBL"
	xSql = xSql & xstrJoinSql
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xlngJskTenpoCnt, xarrJskTenpoTbl, False)
		Case SQL_NG
			'エラー
		    apintError = 99
			Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar200")
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			'実績データ無し
			afInsertWkData = True
			Exit Function
	End Select


	xintTempDateCnt = 6

	'WKテーブルに曜日区分(1-7)をデフォルトで格納   
	For xIdx = 0 To xintTempDateCnt
		
		'実績を持つ店舗分、日付データを作成
		For xJdx = 0 To UBound(xarrJskTenpoTbl, 2)
			'SQL作成
			xSql = ""
			xSql = xSql & "INSERT INTO SVA_曜日別予算実績表"
			xSql = xSql & "     ( SESSIONID"
			xSql = xSql & "     , 作成日時" 
			xSql = xSql & "     , 企業CD"
			xSql = xSql & "     , 企業CDL"
			xSql = xSql & "     , 企業名称L"
			xSql = xSql & "     , 店舗CD"
			xSql = xSql & "     , 店舗名称"
			xSql = xSql & "     , 企業名称R"
			xSql = xSql & "     , 休日ﾌﾗｸﾞ"
			xSql = xSql & "     , 曜日区分"
			xSql = xSql & "     , 対象期間"
			xSql = xSql & ") VALUES ("
			xSql = xSql & "       '" & Session.SessionID & "'"
			xSql = xSql & "     , '" & apstrSysDate & "'"
			xSql = xSql & "     ,  " & xarrJskTenpoTbl(0, xJdx)
			If (xarrJskTenpoTbl(1, xJdx) <> "") Then
				xSql = xSql & "     ,  " & xarrJskTenpoTbl(1, xJdx)
				xSql = xSql & "     , '" & xarrJskTenpoTbl(2, xJdx) & "'"
			Else
				xSql = xSql & "     , NULL"
				xSql = xSql & "     , NULL"
			End If
			xSql = xSql & "     ,  " & xarrJskTenpoTbl(3, xJdx)
			xSql = xSql & "     ,  '" & xarrJskTenpoTbl(4, xJdx) & "'"
			If (xarrJskTenpoTbl(5, xJdx) <> "") Then
				xSql = xSql & "     , '" & xarrJskTenpoTbl(5, xJdx) & "'"
			Else
				xSql = xSql & "     , NULL"
			End If
			xSql = xSql & "     , 0 "
			xSql = xSql & "     , " & xIdx + 1
			xSql = xSql & "     , '" & apstrDate & "'"
			xSql = xSql & ")"
			'SQL実行
			objConn.EXECUTE xSql
			If err <> 0 Then
				'エラー
			    apintError = 99
				Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar200")
				Exit Function
			End If
		Next
	Next
	
	IF apintBHolidayFlg = 0 THEN 
		xintTempDateCnt = 2 
	ELSE 
		xintTempDateCnt = 3 
	END IF
	
	'WKテーブルに曜日区分(休日区分)をデフォルトで格納   
	For xIdx = 0 To xintTempDateCnt
		
		'実績を持つ店舗分、データを作成
		For xJdx = 0 To UBound(xarrJskTenpoTbl, 2)
			'SQL作成
			xSql = ""
			xSql = xSql & "INSERT INTO SVA_曜日別予算実績表"
			xSql = xSql & "     ( SESSIONID"
			xSql = xSql & "     , 作成日時" 
			xSql = xSql & "     , 企業CD"
			xSql = xSql & "     , 企業CDL"
			xSql = xSql & "     , 企業名称L"
			xSql = xSql & "     , 店舗CD"
			xSql = xSql & "     , 店舗名称"
			xSql = xSql & "     , 企業名称R"
			xSql = xSql & "     , 休日ﾌﾗｸﾞ"
			xSql = xSql & "     , 曜日区分"
			xSql = xSql & "     , 対象期間"
			xSql = xSql & ") VALUES ("
			xSql = xSql & "       '" & Session.SessionID & "'"
			xSql = xSql & "     , '" & apstrSysDate & "'"
			xSql = xSql & "     ,  " & xarrJskTenpoTbl(0, xJdx)
			If (xarrJskTenpoTbl(1, xJdx) <> "") Then
				xSql = xSql & "     ,  " & xarrJskTenpoTbl(1, xJdx)
				xSql = xSql & "     , '" & xarrJskTenpoTbl(2, xJdx) & "'"
			Else
				xSql = xSql & "     , NULL"
				xSql = xSql & "     , NULL"
			End If
			xSql = xSql & "     ,  " & xarrJskTenpoTbl(3, xJdx)
			xSql = xSql & "     ,  '" & xarrJskTenpoTbl(4, xJdx) & "'"
			If (xarrJskTenpoTbl(5, xJdx) <> "") Then
				xSql = xSql & "     , '" & xarrJskTenpoTbl(5, xJdx) & "'"
			Else
				xSql = xSql & "     , NULL"
			End If
			xSql = xSql & "     , 1 "
			IF xIdx=3 then
			xSql = xSql & "     , 9 "
			ELSE
			xSql = xSql & "     , " & xIdx
			END IF
			xSql = xSql & "     , '" & apstrDate & "'"
			xSql = xSql & ")"
			'SQL実行
			objConn.EXECUTE xSql
			If err <> 0 Then
				'エラー
			    apintError = 99
				Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar200")
				Exit Function
			End If
		Next
	Next
		
		
	'----------------------------------------------
	'　実績/予算データを登録
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "UPDATE SVA_曜日別予算実績表"
	xSql = xSql & "   SET 予算客数  = IsNull(WK_実績.予算客数, 0)"
	xSql = xSql & "     , 予算金額  = IsNull(WK_実績.予算金額, 0)"
	xSql = xSql & "     , 予算営業日数  = IsNull(WK_実績.予算営業日数, 0)"
	xSql = xSql & "     , 実績客数  = IsNull(WK_実績.実績客数, 0)"
	xSql = xSql & "     , 実績金額  = IsNull(WK_実績.実績金額, 0)"
	xSql = xSql & "     , 実績営業日数  = IsNull(WK_実績.実績営業日数, 0)"
	xSql = xSql & "  FROM SVA_曜日別予算実績表"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT WK_TBL.企業CD"
	xSql = xSql & "             , WK_TBL.店舗CD"
	xSql = xSql & "             , WK_TBL.休日ﾌﾗｸﾞ"
	xSql = xSql & "             , WK_TBL.曜日区分"
	xSql = xSql & "             , SUM(WK_TBL.予算客数) AS 予算客数"
	xSql = xSql & "             , SUM(WK_TBL.予算金額) AS 予算金額"
	xSql = xSql & "             , SUM(WK_TBL.予算営業日数) AS 予算営業日数"
	xSql = xSql & "             , SUM(WK_TBL.実績客数) AS 実績客数"
	xSql = xSql & "             , SUM(WK_TBL.実績金額) AS 実績金額"
	xSql = xSql & "             , SUM(WK_TBL.実績営業日数) AS 実績営業日数"
	xSql = xSql & "					FROM (SELECT "
	xSql = xSql & "				 	   A_日別売上F.企業CD "
	xSql = xSql & "				     , A_日別売上F.店舗CD "
	xSql = xSql & "					 , 0 AS 休日ﾌﾗｸﾞ "
	xSql = xSql & "					 , A_日別売上F.曜日区分 "
	xSql = xSql & "					 , 0 AS 予算客数 "
	xSql = xSql & "					 , 0 AS 予算金額 "
	xSql = xSql & "					 , 0 AS 予算営業日数 "
	xSql = xSql & "					 , sum(A_日別売上F.客数) AS 実績客数 "
	xSql = xSql & "					 , sum(A_日別売上F." & xUriage & ") AS 実績金額 "
	xSql = xSql & "					 , sum(1) AS 実績営業日数 "
	xSql = xSql & "					FROM A_日別売上F " 
	xSql = xSql & "                WHERE A_日別売上F.売上日 >= '" & apstrDateF & "'"
	xSql = xSql & "                  AND A_日別売上F.売上日 <= '" & apstrDateT & "'"
	xSql = xSql & "                GROUP BY"
	xSql = xSql & "					     A_日別売上F.企業CD "                
	xSql = xSql & "					   , A_日別売上F.店舗CD "					 
	xSql = xSql & "					   , A_日別売上F.曜日区分 " 
	xSql = xSql & "                 UNION"
	xSql = xSql & "                SELECT A_日別売上予算F.企業CD"
	xSql = xSql & "                     , A_日別売上予算F.店舗CD"
	xSql = xSql & "					    , 0 AS 休日ﾌﾗｸﾞ "
	xSql = xSql & "                     , DATEPART(weekday,A_日別売上予算F.売上日) AS 曜日区分"
	xSql = xSql & "                     , sum(A_日別売上予算F.客数) AS 予算客数"
	xSql = xSql & "                     , sum(A_日別売上予算F.金額) AS 予算金額"
	xSql = xSql & "					    , sum(1) AS 予算営業日数 "
	xSql = xSql & "                     , 0 AS 実績客数"
	xSql = xSql & "                     , 0 AS 実績金額"
	xSql = xSql & "					    , 0 AS 実績営業日数 "
	xSql = xSql & "                  FROM A_日別売上予算F"
	xSql = xSql & "                 WHERE A_日別売上予算F.売上日 >= '" & apstrDateF & "'"
	xSql = xSql & "                   AND A_日別売上予算F.売上日 <= '" & apstrDateT & "'"
	xSql = xSql & "                GROUP BY"
	xSql = xSql & "					     A_日別売上予算F.企業CD "                
	xSql = xSql & "					   , A_日別売上予算F.店舗CD "					 
	xSql = xSql & "					   , DATEPART (WEEKDAY, A_日別売上予算F.売上日 ) "
	xSql = xSql & "               ) AS WK_TBL"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               WK_TBL.企業CD"
	xSql = xSql & "             , WK_TBL.店舗CD"
	xSql = xSql & "             , WK_TBL.休日ﾌﾗｸﾞ"
	xSql = xSql & "             , WK_TBL.曜日区分"
	xSql = xSql & "       ) WK_実績"
	xSql = xSql & "    ON SVA_曜日別予算実績表.企業CD = WK_実績.企業CD"
	xSql = xSql & "   AND SVA_曜日別予算実績表.店舗CD = WK_実績.店舗CD"
	xSql = xSql & "   AND SVA_曜日別予算実績表.休日ﾌﾗｸﾞ = WK_実績.休日ﾌﾗｸﾞ"
	xSql = xSql & "   AND SVA_曜日別予算実績表.曜日区分 = WK_実績.曜日区分"
	xSql = xSql & " WHERE SVA_曜日別予算実績表.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND SVA_曜日別予算実績表.作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & "   AND SVA_曜日別予算実績表.企業CD =   " & apstrKigyoCdLoop
	
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintError = 99
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar200")
		Exit Function
	End If	
		
	'----------------------------------------------
	'　前年度データを登録
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "UPDATE SVA_曜日別予算実績表"
	xSql = xSql & "   SET 前年客数  = IsNull(WK_実績.実績客数, 0)"
	xSql = xSql & "     , 前年金額  = IsNull(WK_実績.実績金額, 0)"
	xSql = xSql & "     , 前年営業日数  = IsNull(WK_実績.実績営業日数, 0)"
	xSql = xSql & "  FROM SVA_曜日別予算実績表"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT WK_TBL.企業CD"
	xSql = xSql & "             , WK_TBL.店舗CD"
	xSql = xSql & "             , WK_TBL.休日ﾌﾗｸﾞ"
	xSql = xSql & "             , WK_TBL.曜日区分"
	xSql = xSql & "             , SUM(WK_TBL.実績客数) AS 実績客数"
	xSql = xSql & "             , SUM(WK_TBL.実績金額) AS 実績金額"
	xSql = xSql & "             , SUM(WK_TBL.実績営業日数) AS 実績営業日数"
	xSql = xSql & "					FROM (SELECT "
	xSql = xSql & "				 	   A_日別売上F.企業CD "
	xSql = xSql & "				     , A_日別売上F.店舗CD "
	xSql = xSql & "					 , 0 AS 休日ﾌﾗｸﾞ "
	xSql = xSql & "					 , A_日別売上F.曜日区分 "
	xSql = xSql & "					 , sum(A_日別売上F.客数) AS 実績客数 "
	xSql = xSql & "					 , sum(A_日別売上F." & xUriage & ") AS 実績金額 "
	xSql = xSql & "					 , sum(1) AS 実績営業日数 "
	xSql = xSql & "					FROM A_日別売上F "
	xSql = xSql & "                WHERE A_日別売上F.売上日 >= '" & apstrDateF_Zen & "'"
	xSql = xSql & "                  AND A_日別売上F.売上日 <= '" & apstrDateT_Zen & "'" 
	xSql = xSql & "                GROUP BY"
	xSql = xSql & "					     A_日別売上F.企業CD "                
	xSql = xSql & "					   , A_日別売上F.店舗CD "
	xSql = xSql & "					   , A_日別売上F.曜日区分 " 				 
	xSql = xSql & "               ) AS WK_TBL"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               WK_TBL.企業CD"
	xSql = xSql & "             , WK_TBL.店舗CD"
	xSql = xSql & "             , WK_TBL.休日ﾌﾗｸﾞ"
	xSql = xSql & "             , WK_TBL.曜日区分"
	xSql = xSql & "       ) WK_実績"
	xSql = xSql & "    ON SVA_曜日別予算実績表.企業CD = WK_実績.企業CD"
	xSql = xSql & "   AND SVA_曜日別予算実績表.店舗CD = WK_実績.店舗CD"
	xSql = xSql & "   AND SVA_曜日別予算実績表.休日ﾌﾗｸﾞ = WK_実績.休日ﾌﾗｸﾞ"
	xSql = xSql & "   AND SVA_曜日別予算実績表.曜日区分 = WK_実績.曜日区分"
	xSql = xSql & " WHERE SVA_曜日別予算実績表.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND SVA_曜日別予算実績表.作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & "   AND SVA_曜日別予算実績表.企業CD =   " & apstrKigyoCdLoop
	
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintError = 99
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar200")
		Exit Function
	End If	
		
	
	'----------------------------------------------
	'　平均の情報を登録
	'----------------------------------------------
	'SQL作成
	xSql = ""
	xSql = xSql & "INSERT INTO SVA_曜日別予算実績表"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時" 
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , 企業名称R"
	xSql = xSql & "     , 休日ﾌﾗｸﾞ"
	xSql = xSql & "     , 曜日区分"
	xSql = xSql & "     , 対象期間"
	xSql = xSql & "     , 予算客数"
	xSql = xSql & "     , 予算金額"
	xSql = xSql & "     , 予算営業日数"
	xSql = xSql & "     , 実績客数"
	xSql = xSql & "     , 実績金額"
	xSql = xSql & "     , 実績営業日数"
	xSql = xSql & "     , 前年客数"
	xSql = xSql & "     , 前年金額"
	xSql = xSql & "     , 前年営業日数"
	xSql = xSql & ") "
	xSql = xSql & " SELECT "
	xSql = xSql & "       SESSIONID"
	xSql = xSql & "     , 作成日時" 
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , 企業名称R"
	xSql = xSql & "     , 0 AS 休日ﾌﾗｸﾞ"
	xSql = xSql & "     , 8 AS 曜日区分"
	xSql = xSql & "     , 対象期間"
	xSql = xSql & "     , sum(予算客数) as 予算客数 "
	xSql = xSql & "     , sum(予算金額) as 予算金額 " 
	xSql = xSql & "     , sum(予算営業日数) as 予算営業日数 "
	xSql = xSql & "     , sum(実績客数) as 実績客数 " 
	xSql = xSql & "     , sum(実績金額) as 実績金額 " 
	xSql = xSql & "     , sum(実績営業日数) as 実績営業日数 "
	xSql = xSql & "     , sum(前年客数) as 前年客数 " 
	xSql = xSql & "     , sum(前年金額) as 前年金額 " 
	xSql = xSql & "     , sum(前年営業日数) as 前年営業日数 "
	xSql = xSql & " FROM SVA_曜日別予算実績表 "
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & "   AND 企業CD =   " & apstrKigyoCdLoop
	xSql = xSql & " GROUP BY "
	xSql = xSql & "       SESSIONID"
	xSql = xSql & "     , 作成日時" 
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , 企業名称R"
	xSql = xSql & "     , 対象期間"
			
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintError = 99
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar200")
		Exit Function
	End If

	'----------------------------------------------
	'　平日・土・日祭日の情報(休日区分別)を登録  
	'----------------------------------------------
'WHERE句(休前日取得)作成


	agstrWHERE = "WHERE A_日別売上F.企業CD =   " & apstrKigyoCdLoop & _
	             "  AND A_日別売上F.売上日 >= '" & apstrDateF & "'" & _
	             "  AND A_日別売上F.売上日 <= '" & apstrDateT & "'"
	
	agstrWHERE_YOSAN = " WHERE A_日別売上予算F.企業CD =   " & apstrKigyoCdLoop & _
					   "   AND A_日別売上予算F.売上日 >= '" & apstrDateF & "'" & _
					   "   AND A_日別売上予算F.売上日 <= '" & apstrDateT & "'"
	
	
	agstrWHERE_ZEN = " WHERE A_日別売上F.企業CD =   " & apstrKigyoCdLoop & _
					 "   AND A_日別売上F.売上日 >= '" & apstrDateF_Zen & "'" & _
					 "   AND A_日別売上F.売上日 <= '" & apstrDateT_Zen & "'" 


'JOIN句(休前日取得)作成 

	agstrJOIN_BHOLIDAY = " LEFT JOIN (SELECT CONVERT(varchar,DATEPART(yyyy,Dateadd(day,-1,年月日))) + '/' + " & _
						 " right('00' + CONVERT(varchar,DATEPART(mm,Dateadd(day,-1,年月日))),2) + '/' + " & _
						 " right('00' + CONVERT(varchar,DATEPART(dd,Dateadd(day,-1,年月日))),2) as 休前日 FROM M_祝祭日) M_休前日"

	xSql = ""
	xSql = xSql & "UPDATE SVA_曜日別予算実績表"
	xSql = xSql & "   SET 予算客数  = IsNull(WK_実績.予算客数, 0)"
	xSql = xSql & "     , 予算金額  = IsNull(WK_実績.予算金額, 0)"
	xSql = xSql & "     , 予算営業日数  = IsNull(WK_実績.予算営業日数, 0)"
	xSql = xSql & "     , 実績客数  = IsNull(WK_実績.実績客数, 0)"
	xSql = xSql & "     , 実績金額  = IsNull(WK_実績.実績金額, 0)"
	xSql = xSql & "     , 実績営業日数  = IsNull(WK_実績.実績営業日数, 0)"
	xSql = xSql & "     , 前年客数  = IsNull(WK_実績.前年客数, 0)"
	xSql = xSql & "     , 前年金額  = IsNull(WK_実績.前年金額, 0)"
	xSql = xSql & "     , 前年営業日数  = IsNull(WK_実績.前年営業日数, 0)"
	xSql = xSql & "  FROM SVA_曜日別予算実績表"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & " (SELECT "
	xSql = xSql & "       企業CD "
	xSql = xSql & "     , 店舗CD "
	xSql = xSql & "     , 1 AS 休日ﾌﾗｸﾞ "	
	xSql = xSql & "     , 休日区分 "
	xSql = xSql & "     , sum(予算客数) AS 予算客数 "
	xSql = xSql & "     , sum(予算金額) AS 予算金額 "
	xSql = xSql & "     , sum(予算営業日数) AS 予算営業日数 "
	xSql = xSql & "     , sum(実績客数) AS 実績客数 "
	xSql = xSql & "     , sum(実績金額) AS 実績金額 "
	xSql = xSql & "     , sum(実績営業日数) AS 実績営業日数 "
	xSql = xSql & "     , sum(前年客数) AS 前年客数 "
	xSql = xSql & "     , sum(前年金額) AS 前年金額 "
	xSql = xSql & "     , sum(前年営業日数) AS 前年営業日数 "
	xSql = xSql & " FROM ( "
	xSql = xSql & "  SELECT A_日別売上F.売上日 "
	xSql = xSql & "       , A_日別売上F.企業CD "
	xSql = xSql & "       , A_日別売上F.店舗CD "

IF apintBHolidayFlg = 0 then
	xSql = xSql & "        , A_日別売上F.休日区分 as 休日区分 "
ELSE
	xSql = xSql & "        , CASE WHEN A_日別売上F.休日区分= 2 THEN 2 ELSE "
	xSql = xSql & "         (CASE WHEN A_日別売上F.休日区分= 1 AND ISNULL(M_休前日.休前日, '0' )= '0'  THEN 1 ELSE "
	xSql = xSql & "         (CASE WHEN ISNULL(M_休前日.休前日, '0' )<> '0' OR A_日別売上F.曜日区分 = 6 THEN 9 ELSE 0 END) END) END as 休日区分 "
END IF

	xSql = xSql & "        , 0 as 予算客数 "
	xSql = xSql & "        , 0 as 予算金額 " 
    xSql = xSql & "        , A_日別売上F.客数 as 実績客数 "
    xSql = xSql & "        , A_日別売上F." & xUriage & " as 実績金額 "			
    xSql = xSql & "        , 0 as 前年客数 "
    xSql = xSql & "        , 0 as 前年金額 "
    xSql = xSql & "        , 0 as 予算営業日数 "
    xSql = xSql & "        , 1 as 実績営業日数 "
    xSql = xSql & "        , 0 as 前年営業日数 " 
    xSql = xSql & "  FROM A_日別売上F "
IF apintBHolidayFlg = 0 then
	
ELSE
	xSql = xSql + agstrJOIN_BHOLIDAY
	xSql = xSql & "  ON A_日別売上F.売上日 = M_休前日.休前日 "
END IF

    xSql = xSql + agstrWHERE  
	xSql = xSql & "  union " 
	xSql = xSql & "  select A_日別売上予算F.売上日 "
	xSql = xSql & "       , A_日別売上予算F.企業CD "
	xSql = xSql & "  	  , A_日別売上予算F.店舗CD "

IF apintBHolidayFlg = 0 then
	xSql = xSql & "       , case WHEN M_祝祭日.年月日 is null then CASE DATEPART(WEEKDAY,A_日別売上予算F.売上日) WHEN  1 THEN 2 WHEN 7 THEN 1 ELSE 0 END ELSE 2 end as 休日区分, " 
ELSE
	xSql = xSql & "       , CASE WHEN M_祝祭日.年月日 is not null OR DATEPART(weekday, A_日別売上予算F.売上日) = 1 THEN 2 ELSE "
	xSql = xSql & "        (CASE WHEN DATEPART(weekday, A_日別売上予算F.売上日) = 7 AND ISNULL(M_休前日.休前日,'0') = '0' THEN 1 ELSE "
	xSql = xSql & "        (CASE WHEN ISNULL(M_休前日.休前日, '0' ) <> '0' OR DATEPART(weekday, A_日別売上予算F.売上日) = 6 THEN 9 ELSE 0 END) END) END as 休日区分, "
END IF

	xSql = xSql & "    A_日別売上予算F.客数 AS 予算客数 "
	xSql = xSql & "  , A_日別売上予算F.金額 AS 予算金額 "
	xSql = xSql & "  , 0 as 実績客数 "
	xSql = xSql & "  , 0 as 実績金額 "
	xSql = xSql & "  , 0 as 前年客数 "
	xSql = xSql & "  , 0 as 前年金額 "
	xSql = xSql & "  , 1 as 予算日数 "
	xSql = xSql & "  , 0 as 実績日数 "
	xSql = xSql & "  , 0 as 前年日数 "
	xSql = xSql & " from A_日別売上予算F LEFT JOIN M_祝祭日 "
	xSql = xSql & " ON A_日別売上予算Ｆ.売上日 =  M_祝祭日.年月日 "

IF apintBHolidayFlg = 0 then
	
ELSE
	xSql = xSql +agstrJOIN_BHOLIDAY 
	xSql = xSql & "  ON A_日別売上予算F.売上日 = M_休前日.休前日 "
END IF

	xSql = xSql + agstrWHERE_YOSAN 
	xSql = xSql & " union " 
	xSql = xSql & " SELECT  A_日別売上F.売上日 "
	xSql = xSql & "       , A_日別売上F.企業CD "
	xSql = xSql & "       , A_日別売上F.店舗CD "

IF apintBHolidayFlg = 0 then
	xSql = xSql & "       , A_日別売上F.休日区分 as 休日区分 "
ELSE
	xSql = xSql & "       , CASE WHEN A_日別売上F.休日区分 = 2 THEN 2 ELSE "
	xSql = xSql & "        (CASE WHEN A_日別売上F.休日区分 = 1 AND ISNULL(M_休前日.休前日, '0' ) = '0' THEN 1 ELSE "
	xSql = xSql & "        (CASE WHEN ISNULL(M_休前日.休前日, '0') <> '0' OR A_日別売上F.曜日区分 = 6 THEN 9 ELSE 0 END) END) END as 休日区分 "
END IF

	xSql = xSql & "       , 0 as 予算客数, 0 as 予算金額 " 
	xSql = xSql & "       , 0 as 実績客数,0 as 実績金額 "
	xSql = xSql & "       , A_日別売上F.客数 as 前年客数 "
	xSql = xSql & "       , A_日別売上F." & xUriage & " as 前年金額 "
	xSql = xSql & "       , 0 as 予算日数 "
	xSql = xSql & "       , 0 as 実績日数 "
	xSql = xSql & "       , 1 as 前年日数 " 
	xSql = xSql & " FROM A_日別売上F "

IF apintBHolidayFlg = 0 then
	
ELSE
	xSql = xSql + agstrJOIN_BHOLIDAY 
	xSql = xSql & " ON A_日別売上F.売上日 = M_休前日.休前日 "
END IF 

	xSql = xSql + agstrWHERE_ZEN  
	xSql = xSql & " ) as a "
	xSql = xSql & " group by a.店舗CD,a.企業CD,a.休日区分 "
	xSql = xSql & "       ) WK_実績"
	xSql = xSql & "    ON SVA_曜日別予算実績表.企業CD = WK_実績.企業CD"
	xSql = xSql & "   AND SVA_曜日別予算実績表.店舗CD = WK_実績.店舗CD"
	xSql = xSql & "   AND SVA_曜日別予算実績表.休日ﾌﾗｸﾞ = WK_実績.休日ﾌﾗｸﾞ"
	xSql = xSql & "   AND SVA_曜日別予算実績表.曜日区分 = WK_実績.休日区分"
	xSql = xSql & " WHERE SVA_曜日別予算実績表.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND SVA_曜日別予算実績表.作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & "   AND SVA_曜日別予算実績表.企業CD =   " & apstrKigyoCdLoop
	xSql = xSql & "   AND SVA_曜日別予算実績表.休日ﾌﾗｸﾞ = 1"

	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintError = 99
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar200")
		Exit Function
	End If

	'正常終了
	afInsertWkData = True
	
End Function


Function afInsertWkData_Graph()
'************************************************************************
'*  関数名　　: Function afInsertWkData_Graph() 
'*  版数　　　: 001
'*  機能概要　: WKデータ作成(グラフ)
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: 2010/03/12 Ver 001 版数を001とする by 弓山
'************************************************************************
	Dim xSql
	Dim xstrTitle
	
	afInsertWkData_Graph = False

On Error Resume Next
	
	'タイトルの設定
	xstrTitle = ""
	xstrTitle = xstrTitle & "予算実績表（曜日別）"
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
	'xstrTitle = xstrTitle & CStr(apintYear) & "年" & CStr(apintMonth) & "月度"
	'xstrTitle = xstrTitle & apstrDate
	'Select Case agintSort
	'	Case 1
	'		xstrTitle = xstrTitle & "（曜日順)"
	'	Case 2
	'		xstrTitle = xstrTitle & "（金額順)"
	'	Case 3
	'		xstrTitle = xstrTitle & "（客数順)"
	'End Select
	
	'データ登録
	'SQL作成
	xSql = ""
	xSql = xSql & "INSERT INTO SVA_G曜日別予算実績表"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , タイトル"
	xSql = xSql & "     , 休日ﾌﾗｸﾞ"
	xSql = xSql & "     , 曜日区分"
	xSql = xSql & "     , 予算客数"
	xSql = xSql & "     , 予算金額"
	xSql = xSql & "     , 予算営業日数"
	xSql = xSql & "     , 実績客数"
	xSql = xSql & "     , 実績金額"
	xSql = xSql & "     , 実績営業日数"
	xSql = xSql & "     , 前年客数"
	xSql = xSql & "     , 前年金額"
	xSql = xSql & "     , 前年営業日数 ) "
	xSql = xSql & "SELECT SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , '" & xstrTitle & "'"
	xSql = xSql & "     , 休日ﾌﾗｸﾞ"
	xSql = xSql & "     , 曜日区分"
	xSql = xSql & "     , SUM(予算客数) AS 予算客数"
	xSql = xSql & "     , SUM(予算金額) AS 予算金額"
	xSql = xSql & "     , SUM(予算営業日数) AS 予算営業日数"
	xSql = xSql & "     , SUM(実績客数) AS 実績客数"
	xSql = xSql & "     , SUM(実績金額) AS 実績金額"
	xSql = xSql & "     , SUM(実績営業日数) AS 実績営業日数"
	xSql = xSql & "     , SUM(前年客数) AS 前年客数"
	xSql = xSql & "     , SUM(前年金額) AS 前年金額"
	xSql = xSql & "     , SUM(前年営業日数) AS 前年営業日数"
	xSql = xSql & "  FROM SVA_曜日別予算実績表"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & "   AND 休日ﾌﾗｸﾞ = 0 "
	xSql = xSql & "   AND 曜日区分 < 8 "
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 休日ﾌﾗｸﾞ"
	xSql = xSql & "     , 曜日区分"
	If (Not apblnFlgTenpoNoSelect) And (Not apblnFlgTenpoMultiSelect) Then
		xSql = xSql & "     , 店舗名称"
	End If
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintError = 99
		Call csOutputLogTxt(err.number, "afInsertWkData_Graph(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar200")
		Exit Function
	End If
	
	afInsertWkData_Graph = True
End Function


Function afInsertWkDataSummary()
'************************************************************************
'*  関数名　　: Function afInsertWkDataSummary() 
'*  版数　　　: 001
'*  機能概要　: WKデータ作成(総合計)
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: 2010/02/02 Ver 001 版数を001とする by 弓山
'************************************************************************
	Dim xSql
	
	afInsertWkDataSummary = False

On Error Resume Next
	
	'----------------------------------------------
	'　総合計の情報を登録
	'----------------------------------------------
	'SQL作成
	xSql = ""
	xSql = xSql & "INSERT INTO SVA_曜日別予算実績表"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時" 
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , 企業名称R"
	xSql = xSql & "     , 休日ﾌﾗｸﾞ"
	xSql = xSql & "     , 曜日区分"
	xSql = xSql & "     , 対象期間"
	xSql = xSql & "     , 予算客数"
	xSql = xSql & "     , 予算金額"
	xSql = xSql & "     , 予算営業日数"
	xSql = xSql & "     , 実績客数"
	xSql = xSql & "     , 実績金額"
	xSql = xSql & "     , 実績営業日数"
	xSql = xSql & "     , 前年客数"
	xSql = xSql & "     , 前年金額"
	xSql = xSql & "     , 前年営業日数"
	xSql = xSql & ") "
	xSql = xSql & " SELECT "
	xSql = xSql & "       SESSIONID"
	xSql = xSql & "     , 作成日時" 
	xSql = xSql & "     , 99999999"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 99999 as 店舗CD " 
	xSql = xSql & "     , '' as 店舗名称"
	If apblnFlgOutputSumKigyo Then
		'企業Rを非表示
		xSql = xSql & "     , NULL"
	Else
		'企業Rを通常表示
		xSql = xSql & "     , 企業名称R"
	End If
	xSql = xSql & "     , 休日ﾌﾗｸﾞ"	
	xSql = xSql & "     , 曜日区分"
	xSql = xSql & "     , 対象期間"	
	xSql = xSql & "     , sum(予算客数)"
	xSql = xSql & "     , sum(予算金額)"
	xSql = xSql & "     , sum(予算営業日数)"
	xSql = xSql & "     , sum(実績客数)"
	xSql = xSql & "     , sum(実績金額)"
	xSql = xSql & "     , sum(実績営業日数)"
	xSql = xSql & "     , sum(前年客数)"
	xSql = xSql & "     , sum(前年金額)"
	xSql = xSql & "     , sum(前年営業日数)"
	xSql = xSql & " FROM SVA_曜日別予算実績表 "
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & " GROUP BY "
	xSql = xSql & "       SESSIONID"
	xSql = xSql & "     , 作成日時" 
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 休日ﾌﾗｸﾞ"	
	xSql = xSql & "     , 曜日区分"
	xSql = xSql & "     , 対象期間"
	If apblnFlgOutputSumKigyo Then
	Else
		xSql = xSql & "     , 企業名称R"
	End If
		
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintError = 99
		Call csOutputLogTxt(err.number, "afInsertWkDataSummary(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar200")
		Exit Function
	End If
	
	afInsertWkDataSummary = True
End Function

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
	xSql = xSql & "     , case when 曜日区分= 8 then 0 else ( case when 実績営業日数 = 0 then 0 else round(実績客数 / 実績営業日数,0) end ) end as 実績客数平均 "
	xSql = xSql & "     , case when 曜日区分= 8 then 0 else ( case when 実績営業日数 = 0 then 0 else round(実績金額 / 実績営業日数,0) end ) end as 実績金額平均 "
	xSql = xSql & "  FROM SVA_G曜日別予算実績表"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       休日ﾌﾗｸﾞ "
	Select Case agintSort
		Case 1	'曜日順
		Case 2	'金額順
			xSql = xSql & ", 実績金額平均 DESC" 
		Case 3	'客数順
			xSql = xSql & ", 実績客数平均 DESC"
			 
	End Select	
	xSql = xSql & "     , 曜日区分 ASC"
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, True)
		Case SQL_NG
			'SQLエラー
			apintError = 99
			Call csOutputLogTxt(err.number, "afGraphHTML(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar200")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			apintError = SQL_DATA_NONE
			Exit Function
	End Select
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gar200g.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	xobjSvf.AddItemAssign "表示金額",apstrUriage
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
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

Function afReportHTML()
'************************************************************************
'*  関数名　　: Function afReportHTML() 
'*  版数　　　: 001
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/02/15 Ver 001 版数を001とする by 弓山
'*　更新履歴　: 2011/02/10 Rev 11.2.10 自企業CDを優先して表示するように修正 by 神田
'************************************************************************
	Dim xSql
	Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afReportHTML = False
	
	
	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー"
	xSql = xSql & "     , case when 曜日区分= 8 or 休日ﾌﾗｸﾞ=1 then 0 else ( case when 実績営業日数 = 0 then 0 else round(実績客数 / 実績営業日数,0) end ) end as 実績客数平均 "
	xSql = xSql & "     , case when 曜日区分= 8 or 休日ﾌﾗｸﾞ=1 then 0 else ( case when 実績営業日数 = 0 then 0 else round(実績金額 / 実績営業日数,0) end ) end as 実績金額平均 "
	xSql = xSql & "     , case when 企業CD=" & apstrKigyoCd & " then 0 else 企業CD end as SORT企業CD "
	xSql = xSql & "  FROM SVA_曜日別予算実績表"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY"
'	xSql = xSql & "       企業CD"
	xSql = xSql & "       SORT企業CD"
	xSql = xSql & "     , 店舗CD ,休日ﾌﾗｸﾞ "
	
	Select Case agintSort
		Case 1	'曜日順
		Case 2	'金額順
			xSql = xSql & ", 実績金額平均 DESC" 
		Case 3	'客数順
			xSql = xSql & ", 実績客数平均 DESC"
			 
	End Select	
	xSql = xSql & "     , 曜日区分 ASC"
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, True)
		Case SQL_NG
			'SQLエラー
			apintError = 99
			Call csOutputLogTxt(err.number, "afReportHTML(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar200")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			apintError = SQL_DATA_NONE
			Exit Function
	End Select
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gar200.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	'xobjSvf.AddItemAssign "対象年月"     , apintYear & "年" & apintMonth & "月度"
	xobjSvf.AddItemAssign "表示金額",apstrUriage
	Select Case agintSort
		Case 1
			xobjSvf.AddItemAssign "順番名", "曜日順"
		Case 2
			xobjSvf.AddItemAssign "順番名", "金額順"
		Case 3
			xobjSvf.AddItemAssign "順番名", "客数順"
	End Select
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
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

function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: ﾚﾎﾟｰﾄ表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/22 Ver 001 版数を001とする  by 宮城
'*  更新履歴  : 2008/06/23 Rev 8.6.20 休前日対応  by M.Iiduka
'************************************************************************
Dim xSql
	
	'ワーク抽出ＳＱＬ
	xSql = "select * "
	xSql = xSql & ",case when 実績営業日数 = 0 then 0 else round(実績客数 / 実績営業日数,0) end as 実績客数平均 "
	xSql = xSql & ",case when 実績営業日数 = 0 then 0 else round(実績金額 / 実績営業日数,0) end as 実績金額平均 "
	xSql = xSql & " from WA_曜日別予算実績表"
	xSql = xSql & " where SESSIONID = '" & SESSION.SessionID & "'"
	xSql = xSql & " and 作成日時 = '" & agstrSysDate & "'"	
	xSql = xSql & " order by 店舗CD "
	
	select case agintSort
	case 1
		xSql = xSql & ",休日ﾌﾗｸﾞ,順位,曜日区分 "
	case 2
		xSql = xSql & ",休日ﾌﾗｸﾞ,順位,実績金額平均 desc,曜日区分 "
	case 3
		xSql = xSql & ",休日ﾌﾗｸﾞ,順位,実績客数平均 desc,曜日区分 "
	end select

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(5)
'☆☆☆　Satus表示　☆☆☆☆
	
	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	Set rptServer = server.CreateObject(AR2_COMMON & ".RptServer")

	'デバッグ用のログを出力します。
	rptServer.Debugging = false
	rptServer.RPXName = ("gar200.rpx")
	rptServer.SQL=xSql
	rptServer.CommandTime = RPT_TIMEOUT
	rptServer.ConnectString = DB_CONNECTSTRING_ARPT
	rptServer.RptPath = RPT_OUTPUT_PATH
	rptServer.RpxPath = RPX_PATH
	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・指定日・日付指定・出力区分)
	rptServer.PagePtn = Request("hidPage")
	rptServer.DatePtn = Request("hidDate")
	rptServer.TimePtn = Request("hidTime")
	'WebサーバーにRDFファイルを保存し、ファイル名を取得します。
	fname = rptServer.SaveToRDFFile()
		
	'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_F()
		call csClsPGSTATUS()
	'☆☆☆　Satus表示　☆☆☆☆
	
	If fname<> "" Then ' 成功
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(False, agstrSysDate)
		end if
			
		'ActiveX Controlのコードを作成します。
		Call SendActiveXHTML2(false,"parent.fraCommand.afPreview();")
		Call asEditHTML_Preview
			
	Else '<!-- rptServer.RunReport() 失敗 -->
		
		Call SendRunReportError()
	End If
			
	Set rptServer = Nothing

	Call CloseAndCleanup()


	'★★★★ここまで★★★★★

	afOpenRpt = SQL_SUCCESS

end function

function afGetGraphData()
'************************************************************************
'*  関数名　　: function afGetGraphData() 
'*  版数　　　: 001
'*  機能概要　: グラフデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/26 Ver 001 版数を001とする  by 宮城
'*  更新履歴  : 2008/06/23 Rev 8.6.20 休前日対応  by M.Iiduka
'************************************************************************
	Dim apintErr				'ｴﾗｰｺｰﾄﾞ
	Dim apobjCommand			'ｺﾏﾝﾄﾞ
	Dim apstrTenpoData			'指定店舗を0編集してつなげたもの
	Dim apstrSelTenpo			'指定店舗
	Dim apstrSelTenpo_Array		'指定店舗
	Dim apintIdx				'ﾙｰﾌﾟｶｳﾝﾀ
	'Dim apstrSysDate			'ｼｽﾃﾑ日付

	afGetGraphData = false

	'作成日時ｾｯﾄ
'	apstrSysDate = cfSetDatetime()
	apstrSysDate = agstrSysDate
	'明細ｾｯﾄ
	apstrSelTenpo	= replace(Request("selTenpo")," ","")
	apstrSelTenpo_Array  = split(cstr(apstrSelTenpo),",",-1,1)

	agstrMeisaiTenpo = ""
	agintGoukeiFLG = 0
	if apstrSelTenpo="" then
		agstrMeisaiTenpo = right("0000" & Request("hidTenpoData"),4)	
	ELSE
'-------- Del 2001/11/29 Hayashida -S-
'		for apintIdx = 0 to ubound(apstrSelTenpo_Array)
'			agstrMeisaiTenpo = agstrMeisaiTenpo & right("0000" & apstrSelTenpo_Array(apintIdx),4)
'		next
'-------- Del 2001/11/29 Hayashida -E-

'-------- Ins 2001/11/29 Hayashida -S-
		if apstrSelTenpo_Array(0) = "0" then
			agstrMeisaiTenpo = "NOSELECT"
			agintGoukeiFLG = 1	'合計ﾌﾗｸﾞｾｯﾄ
		else		
			for apintIdx = 0 to ubound(apstrSelTenpo_Array)
				agstrMeisaiTenpo = agstrMeisaiTenpo & right("0000" & apstrSelTenpo_Array(apintIdx),4)
			next
			
			'複数店舗選択のとき、複数店舗を加算したものを表示する
			if ubound(apstrSelTenpo_Array) > 0 then
				agintGoukeiFLG = 1	'合計ﾌﾗｸﾞｾｯﾄ
			end if
			
		end if	
'-------- Ins 2001/11/29 Hayashida -E-

	end if
	
'-------- Del 2001/11/29 Hayashida -S-
	'agintGoukeiFLG = 0
'-------- Del 2001/11/29 Hayashida -E-
	
	'------------------------------------------------------------------------	
	'該当ﾃﾞｰﾀをWKﾃｰﾌﾞﾙに登録
	'------------------------------------------------------------------------	
	if afMkWkTbl(agintGoukeiFLG,apstrSysDate) = false then exit function	

	'------------------------------------------------------------------------	
	'WKﾃｰﾌﾞﾙより該当ﾃﾞｰﾀ取得
	'------------------------------------------------------------------------	

'-------- Ins 2001/11/29 Hayashida -S-

	if agintGoukeiFLG = 1 then
	
		'総合計用グラフ	
		agstrSql = "select 1,'1',曜日区分," & _
		           "case when sum(予算営業日数) = 0 then 0 else round(sum(予算客数)/sum(予算営業日数),0) end as 予算客数平均," & _
		           "case when sum(予算営業日数) = 0 then 0 else round(sum(予算金額)/sum(予算営業日数),0) end as 予算金額平均," & _
		           "sum(予算営業日数) as 予算営業日数," & _
		           "case when sum(実績営業日数) = 0 then 0 else round(sum(実績客数)/sum(実績営業日数),0) end as 実績客数平均," & _
		           "case when sum(実績営業日数) = 0 then 0 else round(sum(実績金額)/sum(実績営業日数),0) end as 実績金額平均," & _
		           "sum(実績営業日数) as 実績営業日数," & _
		           "case when sum(前年営業日数) = 0 then 0 else round(sum(前年実績客数)/sum(前年営業日数),0) end as 前年実績客数平均," & _
		           "case when sum(前年営業日数) = 0 then 0 else round(sum(前年実績金額)/sum(前年営業日数),0) end as 前年実績金額平均," & _
		           "sum(前年営業日数) as 前年営業日数 " & _
		           "from WA_曜日別予算実績表 where 休日ﾌﾗｸﾞ = 0 and 曜日区分<>8 " & _
				   "and SESSIONID = '" & SESSION.SessionID & "' and 作成日時 = '" & apstrSysDate & "' " & _
		           "group by 曜日区分 "

	else

		'通常のグラフ	
		agstrSql = "select 店舗CD,店舗名称,曜日区分," & _
				   "case when 予算営業日数 = 0 then 0 else round(予算客数/予算営業日数,0) end as 予算客数平均," & _
				   "case when 予算営業日数 = 0 then 0 else round(予算金額 /予算営業日数,0) end as 予算金額平均,予算営業日数," & _
				   "case when 実績営業日数 = 0 then 0 else round(実績客数 / 実績営業日数,0) end as 実績客数平均," & _
			       "case when 実績営業日数 = 0 then 0 else round(実績金額 / 実績営業日数,0) end as 実績金額平均,実績営業日数," & _
				   "case when 前年営業日数 = 0 then 0 else round(前年実績客数/前年営業日数,0) end as 前年実績客数平均," & _
				   "case when 前年営業日数 = 0 then 0 else round(前年実績金額/前年営業日数,0) end as 前年実績金額平均,前年営業日数 " & _
				   "from WA_曜日別予算実績表 where 休日ﾌﾗｸﾞ = 0 and 曜日区分<>8 and 店舗CD = " & agstrMeisaiTenpo & " " & _
				   "and SESSIONID = '" & SESSION.SessionID & "' and 作成日時 = '" & apstrSysDate & "' " 

	end if

'-------- Ins 2001/11/29 Hayashida -E-

	select case agintSort
	case 1
		agstrSql = agstrSql & "order by 曜日区分 asc"
	case 2
		agstrSql = agstrSql & "order by 実績金額平均 desc,曜日区分 asc"
	case 3
		agstrSql = agstrSql & "order by 実績客数平均 desc,曜日区分 asc"
	end select
	
	'検索データの取得
	apintError = cfMkArraySearchData(agstrSql,aglngTotalData,agstrTblData,false)
	
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(5)
'☆☆☆　Satus表示　☆☆☆☆

	select case apintError	
	case SQL_DATA_NONE,SQL_DATA_DEL,SQL_NG
	'該当データ無し時、他ユーザからのデータ削除時、エラー時の処理
		call csOutputLogTxt(err.number, "afGetGraphData(crw.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gar200")
		exit function
	case else
	'HTML文作成
		call csChartColorChange
		call asEditHTML_Graph
	end select

	afGetGraphData = true
	
end function

Sub asEditHTML_Preview()
'************************************************************************
'*  関数名　　: Sub asEditHTML_Preview() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/06/23 Rev 8.6.20 新規作成  by M.Iiduka
'************************************************************************
%>
	</body>
<script Language="JavaScript">
<!--
	//2重クリック解除
	parent.fraCommand.afDisableOff();
-->
</script>
	</html>
	
<%
end sub

Sub asEditHTML_Graph()
'************************************************************************
'*  関数名　　: Sub asEditHTML_Graph() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/26  Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apintIdx			'ループカウンタ
	Dim apintIdxs			'ループカウンタ2
	Dim apstrColor			'bgcolor
	Dim aplngMaxCnt			'週数
	Dim Chart
	Dim Font
	Dim Toolbar
	
	'-------------------- ins-sta Rev 1.2.0 by にしむら --------------------
	dim apstrSelTenpo
	dim apstrSelTenpo_Array
	
	'グラフタイトル(店舗名称)設定
	apstrSelTenpo	= replace(Request("selTenpo")," ","")
	'(店舗起動)
	if apstrSelTenpo="" then
		apstrSelTenpo	= Session("wk_BrcCD")
	end if 
	apstrSelTenpo_Array  = split(cstr(apstrSelTenpo),",",-1,1)
	
	'(全店舗選択)
	if apstrSelTenpo = "0" or left(apstrSelTenpo,2) = "0," then
		agstrGrfTitle = " 【全店舗合計】"
	'(複数店舗選択)
	elseif ubound(apstrSelTenpo_Array) > 0 then
		agstrGrfTitle = " 【合計】"
	else
		'店舗名称取得
		if (afGetTenpo(apstrSelTenpo)=false) then
			exit sub
		end if
		if agstrGrfTitle <> "" and isnull(agstrGrfTitle) = false then
			agstrGrfTitle = " 【" + agstrGrfTitle + "】"
		end if 
	end if 
	
	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteEndLog(false,agstrSysDate)
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

	'-------------------------- ins-end Rev 1.2.0 -------------------------
	aplngMaxCnt = ubound(agstrTblData,2)
	
	'HTML文作成
	%>
	<body>
	<center>
	
	<table width="90%">	
	<tr><td align="left">
		<font color="black">Ｘ軸：</font><font color="brown">売上曜日</font>
		<font color="black">　　Ｙ軸：</font><font color="blue">売上金額</font>
		<font color="black">　　Ｙ２軸：</font><font color="green">客数</font>
	</td>
	<td  align=right>	
		<input type=button name=viewbtn value="モノクロ"  style="HEIGHT: 22px; WIDTH: 70px" 
			onclick="csChartColorChange(0,2)">
	</td></tr>
	</table>
		
	<%

	Set Chart = Server.CreateObject("ChartFX.WebServer")

	'チャートの背景色を設定
	chart.RgbBk = RGB(255,255,255)
	chart.Rgb2DBk = RGB(255,255,255)
	
	'3Dモード=False
	Chart.Chart3D = False
	'グラフの種類を設定
	Chart.AxesStyle = CAS_FLATFRAME

	'◆右クリックのメニュー【True：表示 False：非表示】◆
	chart.ContextMenus = false
	'Propertiesﾀﾞｲｱﾛｸﾞを表示しない
	chart.DblClk 2,0
	'表示ｴﾘｱのResizeを禁止
	chart.AllowResize = false
	'ﾁｬｰﾄﾃﾞｰﾀの編集を禁止
	Chart.AllowDrag = False
	'ﾏｰｶのﾄﾞﾗｯｸﾞ機能を無効に設定
	Chart.AllowEdit = False	
	'General Settings
	Chart.CylSides = 32
	
	'ToolBar表示（Copy to clipboard,Zoom,Print Preview,Print機能）
	Chart.ToolBar = true
	Set Toolbar = Chart.ToolbarObj
	Toolbar.RemoveItems 2,0	
	Toolbar.RemoveItems 14,1	
	Toolbar.RemoveItems 2,4	
	
	'スクロール（True:スクロール有り）
	chart.Scrollable = True

	'------------------------------------------------------------------------------------------
	'通信チャネルOPEN ダイナミックデータを転送
	'------------------------------------------------------------------------------------------
	Chart.OpenDataEx COD_VALUES,6,aplngMaxCnt + 1	'項目数=客層数、系列数=6（金額（予算・実績・前年実績）、客数（予算・実績・前年実績））

	'Y軸、Y2軸を設定	※データの転送まえに行う  
	Chart.Series(0).YAxis = AXIS_Y
	Chart.Series(1).YAxis = AXIS_Y
	Chart.Series(2).YAxis = AXIS_Y
	Chart.Series(3).YAxis = AXIS_Y2
	Chart.Series(4).YAxis = AXIS_Y2
	Chart.Series(5).YAxis = AXIS_Y2
	
	for apintIdx = 0 to aplngMaxCnt
		'第1データ系列（予算金額）
		Chart.ValueEx(0,apintIdx) = cfsetzero(agstrTblData(4,apintIdx))
		'第2データ系列（実績金額）
		Chart.ValueEx(1,apintIdx) = cfsetzero(agstrTblData(7,apintIdx))
		'第3データ系列（前年実績金額）
		Chart.ValueEx(2,apintIdx) = cfsetzero(agstrTblData(10,apintIdx))
		'第4データ系列（予算客数）
		Chart.ValueEx(3,apintIdx) = cfsetzero(agstrTblData(3,apintIdx))
		'第5データ系列（実績客数）
		Chart.ValueEx(4,apintIdx) = cfsetzero(agstrTblData(6,apintIdx))
		'第6データ系列（前年実績客数）
		Chart.ValueEx(5,apintIdx) = cfsetzero(agstrTblData(9,apintIdx))
	next
	
	'------------------------------------------------------------------------------------------
	'通信チャネルCLOSE
	'------------------------------------------------------------------------------------------
	Chart.CloseData COD_VALUES

	'グラフの設定
	Chart.Series(0).Gallery = BAR
	Chart.Series(1).Gallery = BAR
	Chart.Series(2).Gallery = BAR
	Chart.Series(3).Gallery = LINES
	Chart.Series(4).Gallery = LINES
	Chart.Series(5).Gallery = LINES
	'ｸﾞﾗﾌの色
	chart.OpenDataEx COD_COLORS,6,0
	chart.Color(0) = RGB(119,182,10)
	chart.Color(1) = RGB(244,170,41)
	chart.Color(2) = RGB(0,63,113)
	chart.Color(3) = RGB(119,182,10)
	chart.Color(4) = RGB(244,170,41)
	chart.Color(5) = RGB(0,63,113)
	chart.CloseData COD_COLORS
	
	Chart.Series(3).Border = True
	Chart.Series(4).Border = True
	Chart.Series(5).Border = True
	
	'マーカの形状の設定
	Chart.Series(3).MarkerShape = MK_CIRCLE		'●
	Chart.Series(4).MarkerShape = MK_TRIANGLE	'▲
	Chart.Series(5).MarkerShape = MK_RECT		'■
	
	'X軸ラベルを設定
	for apintIdx = 0 to aplngMaxCnt
		Chart.Legend(apintIdx) = cfSetSpace(weekdayname(agstrTblData(2,apintIdx)))
	next
	'X軸、Y軸、Y2軸のﾌｫﾝﾄを変更
	call asSetFont(Chart.Axis(AXIS_X).Font,10,false)
	call asSetFont(Chart.Axis(AXIS_Y).Font,10,false)
	call asSetFont(Chart.Axis(AXIS_Y2).Font,10,false)
	'X軸、Y軸、Y2軸の文字色設定
	Chart.Axis(AXIS_X).TextColor = &H00000080&
	Chart.Axis(AXIS_Y).TextColor = &H00800000&
	Chart.Axis(AXIS_Y2).TextColor = &H00008000&
	'Y軸、Y2軸のFormat設定
	Chart.Axis(AXIS_Y).Format = "#,##0"
	Chart.Axis(AXIS_Y2).Format = "#,##0"
	'Y軸、Y2軸の最小値設定
	Chart.Axis(AXIS_Y).min = 0
	Chart.Axis(AXIS_Y2).min = 0
	
	'データ系列の凡例ボックスを表示
	Chart.SerLegBox = TRUE
	'凡例ボックスを下に表示
	Chart.SerLegBoxObj.Docked = TGFP_BOTTOM
	'データ系列のラベル
	Chart.SerLeg(0) = "予算金額" 
	Chart.SerLeg(1) = "実績金額" 
	Chart.SerLeg(2) = "前年実績金額" 
	Chart.SerLeg(3) = "予算客数" 
	Chart.SerLeg(4) = "実績客数" 
	Chart.SerLeg(5) = "前年実績客数" 

	'データ系列ラベルのフォントを変更
	call asSetFont(Chart.SerLegBoxObj.Font,10,True)

	'グラフタイトルを設定
	'-------------------- ins-sta Rev 1.2.0 by にしむら --------------------
	Chart.Title(CHART_TOPTIT) = "予 算 実 績 表（曜日別）" + agstrGrfTitle
	'Chart.Title(CHART_TOPTIT) = "予 算 実 績 表（曜日別）" 
	'-------------------------- ins-end Rev 1.2.0 -------------------------
	'グラフタイトルのフォントを変更
	call asSetFont(Chart.TopFont,12,True)

%>

<%= chart.GetHtmlTag("90%","90%")  %>

	</center>
	</body>
<script Language="JavaScript">
<!--
	//2重クリック解除
	parent.fraCommand.afDisableOff();
-->
</script>
	</html>
	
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
'*  更新履歴　: 2001/10/24 Ver 001 版数を001とする  by 宮城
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
		case SQL_DATA_NONE
			apstrMsg = "検索データはありませんでした"
		case SQL_NG
			apstrMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
		case SQL_DATA_DEL
			apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		case 10
			apstrMsg = "決算日が設定されていません"
		case 11
			apstrMsg = "月度ﾌﾗｸﾞが設定されていません"
		case ELSE
			apstrMsg = "WKテーブルの作成に失敗しました"
	end select
	
	'HTML作成
%>
<%	if (agintEditFlg = agHYOJI_PREVIEW) then %>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
	<body>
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
<script Language="JavaScript">
<!--
	//2重クリック解除
	parent.fraCommand.afDisableOff();
-->
</script>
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

	afGetTenpo = false

	apstrSql = "SELECT 店舗名称 FROM M_店舗" & _
			   " WHERE 店舗CD=" & pTempcd & " and 企業CD = " & aglngKigyoCd 
 
	Select Case cfGetSearchData(apstrSql,agstrGrfTitle,false)
	case SQL_NG
	'ｴﾗｰ
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "afGetTenpo(crw.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gar200")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	case SQL_SUCCESS
	end select
	
	afGetTenpo = true

End function
%>

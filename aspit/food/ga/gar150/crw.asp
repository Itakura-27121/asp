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
Dim aparrKigyoCdLoopTbl			'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoCdCSVLoopTbl		'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列
'企業マスタ設定値
Dim apstrKessanM				'決算月
Dim apstrKessanD				'決算日
Dim apintNendoFlg				'年度ﾌﾗｸﾞ
Dim apintGetudoFlg				'月度ﾌﾗｸﾞ
Dim apstrSyu_Syonichi			'週初日
Dim apintSyu_Yobi				'週初曜日

Dim apstrDate					'対象期間
Dim apintDayPerPage				'グラフ１ページ表示列数

Dim agstrSessionID				'SESSIONID
Dim agstrSystemDate				'システム日付
dim Fnm
Dim aglngKigyoCd				'所属企業コード
Dim agintJyoken					'検索条件
Dim agstrTenponm				'店舗名
Dim agstrTenpoData				'店舗選択ﾃﾞｰﾀ(一次元配列)
Dim agstrDateF					'対象日FROM
Dim agstrDateT					'対象日TO
Dim agstrHeader					'対象日ﾍｯﾀﾞ
Dim agstrMeisaiTenpo			'店舗ｺｰﾄﾞｽﾄｱﾄﾞ用
Dim agintSort					'ｿｰﾄ順
Dim agstrSql					'SQL文

Dim agstrSearch					'検索条件(グラフタイトル表示)

Dim agintEditFlg				'検索結果表示方法

Const agHYOJI_KENSAKU = "1"		'検索結果表示：通常
Const agHYOJI_GRAPH   = "2"		'検索結果表示：グラフ
Const agHYOJI_PREVIEW = "3"		'検索結果表示：プレビュー

Dim ystr
Dim agstrTblData()				'日別客層検索結果データ
Dim aglngTotalData				'日別客層検索データ総数
const apintTHISYEAR = 0
const apintLASTYEAR = 1

Dim agintYF
Dim agintYT

Dim agstrGrfTitle		
Dim agInsData()                 '登録用データ配列

Dim apintError		'ｴﾗｰｺｰﾄﾞ

call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/19 Ver 001 版数を001とする  by 中本
'*            : 2007/03/12 Ver 7.3.12 Status表示処理追加  by 飯塚
'*          　: 2010/03/03 Ver 002 SVF化　機能追加 by 弓山
'************************************************************************
'	Dim apintError		'ｴﾗｰｺｰﾄﾞ
	Dim apintIndex		'ﾙｰﾌﾟｶｳﾝﾀ
	Dim apintExistFlg	'明細存在ﾌﾗｸﾞ
	Dim apstrDateF_Last	'前年度対象期間開始日
	Dim apstrDateT_Last	'前年度対象期間終了日

	Dim xIdx			'ﾙｰﾌﾟｶｳﾝﾀ
	Dim xTempFromDate		'一時保存用変数(対象日From)
	Dim xTempEndDate		'一時保存用変数(対象日To)

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub

	'データベース接続
	call cfConnectDatabase

'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆

	'■変数値取得■
	agstrSessionID = Session.SessionID				'SESSIONID
	agstrSystemDate = cfSetDatetime()				'システム日付
	apstrSysDate = agstrSystemDate

	'----------------------------------------------
	'　セッション値・前画面での入力値を取得
	'----------------------------------------------
	apstrKigyoCd		= Trim(CStr(Session("wk_ComCD")))				'企業CD
	apstrTenpoCd		= Trim(CStr(Session("wk_BrcCD")))				'店舗CD
	apstrKigyoKbn       = Trim(CStr(Session("wk_ComType")))				'企業区分
	'apintDayPerPage     = CInt(Trim(CStr(Request("selDayPerPage"))))	'1頁表示日数(グラフのみ利用)

	'企業CD
	aglngKigyoCd	= Request("hidKigyoCd")
	'ｿｰﾄ順
	agintSort       = Request("rdoSort")
	'検索条件
	agintJyoken     = Request("rdoJyoken")
	'検索結果表示方法	
	agintEditFlg    = Request("hidEditFlg")	
	
	
	if (agintEditFlg = agHYOJI_PREVIEW) then 
		'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
'		call csClrRPTSTATUS()
		'帳票作成処理開始ﾒｯｾｰｼﾞ表示
'		call csSetRPTSTATUS()
	end if	
	
	' 操作監視履歴テーブルに処理開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(false, agstrSystemDate)
	End If
			
	'----------------------------------------------
	'　企業毎ループでワーク登録処理実行
	'----------------------------------------------
	'処理対象企業CD、店舗の設定
	Call asSetOutputKigyoTenpo
			
	'処理対象企業CD、店舗CDのセット
	apstrKigyoCdLoop = aparrKigyoCdLoopTbl(0)
	apstrTenpoCdCSVLoop = aparrTenpoCdCSVLoopTbl(0)
		
	'処理対象店舗がある場合のみ以降の処理を行う
	If apstrTenpoCdCSVLoop <> "" Then
		
		'企業マスタ設定取得
		If (afGetKigyoMData = False) Then
			Call cfCloseDatabase
			Call asErrorHTML(apintError)
			Exit Sub
		End If
		
		'日付ﾃﾞｰﾀｹﾞｯﾄ
		if  (afGetHiduke=false) then
			call asErrorHTML(apintError)
			exit sub
		end if
		
		if agintEditFlg = agHYOJI_KENSAKU then	
			'「検索」押下時
			apintError = afGetKensakuData
		else 
			if agintEditFlg = agHYOJI_GRAPH then	
				'「グラフ」押下時
				'apintError = afGetGraphData
				apintError = afInsertWkData_Graph
			else	
				'「プレビュー」押下時
				apintError = afOpenRpt
			end if
		end if
	end if
		
    'データベース接続解除
	call cfCloseDatabase
	
	'----------------------------------------------
	'　帳票出力処理
	'----------------------------------------------
	If agintEditFlg = agHYOJI_GRAPH Then
		'「グラフ」押下時
		If (afGraphHTML = False) Then
			Call asErrorHTML(apintError)
			Exit Sub
		End If
	Else
		'「プレビュー」押下時
		If (afReportHTML = False) Then
			Call asErrorHTML(apintError)
			Exit Sub
		End If

	End If
	
end sub
%>

<%
Sub asSetOutputKigyoTenpo()
'************************************************************************
'*  関数名　　: Sub asSetOutputKigyoTenpo() 
'*  版数　　　: 001
'*  機能概要　: 出力対象企業/店舗の設定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/02/15 Ver 001 版数を001とする by 弓山
'************************************************************************
	Dim xIdx
	Dim xJdx
	Dim xarrTempTenpo
	
	'合計出力フラグ、店舗選択フラグを初期化
	apblnFlgOutputSumKigyo = False
	apblnFlgOutputSumTenpo = False
	apblnFlgTenpoNoSelect = False
	apblnFlgTenpoMultiSelect = False
	
	Select Case Right(Trim(CStr(Session("PROCID"))), 1)
		Case "0"	'★ 通常企業 ★
			'自企業のデータのみ出力
			Redim aparrKigyoCdLoopTbl(0)
			Redim aparrTenpoCdCSVLoopTbl(0)
			aparrKigyoCdLoopTbl(0) = apstrKigyoCd
			apintKigyoCdLoopCnt = 0
			
			If (Trim(CStr(Request("selTenpo"))) = "") Then
				'店舗未選択(店舗ログイン)
				aparrTenpoCdCSVLoopTbl(0) = Trim(CStr(Request("hidTenpoData")))
			ElseIf (InStr(Trim(CStr(Request("selTenpo"))), "NOSELECT") <> 0) Then
			'ElseIf (InStr(Trim(CStr(Request("selTenpo"))), "0") <> 0) Then
				'"選択無し"を選択
				aparrTenpoCdCSVLoopTbl(0) = Trim(CStr(Request("hidTenpoData")))
				apblnFlgTenpoNoSelect = True
				apblnFlgOutputSumTenpo = True
			Else
				'一つ以上の店舗を選択
				aparrTenpoCdCSVLoopTbl(0) = Trim(CStr(Request("selTenpo")))
				If InStr(aparrTenpoCdCSVLoopTbl(0), ",") <> 0 Then
					'複数店舗選択
					apblnFlgTenpoMultiSelect = True
				End If
			End If
			
		Case "1"	'★ ｼﾞｰ企業 ★
			If CStr(Request("selKigyo")) <> "0" Then
				'企業選択がある場合、選択企業のみ処理
				Redim aparrKigyoCdLoopTbl(0)
				aparrKigyoCdLoopTbl(0) = CStr(Request("selKigyo"))
				apintKigyoCdLoopCnt = 0
			Else
				'企業選択がない場合、全企業を出力対象とする
				aparrKigyoCdLoopTbl = Split(CStr(Request("hidAllKigyoCd")),",")
				apintKigyoCdLoopCnt = UBound(aparrKigyoCdLoopTbl)
				'対象企業が複数の場合、企業計出力フラグを立てる
				apblnFlgOutputSumKigyo = (apintKigyoCdLoopCnt > 0)
			End If
			
			'店舗選択が"選択無し"かつ企業計出力フラグが立っていない場合、店舗計を出力
			If (InStr(Trim(CStr(Request("selTenpo"))), "NOSELECT") <> 0) And (apblnFlgOutputSumKigyo = False) Then
				apblnFlgOutputSumTenpo = True
			End If
			
			Redim aparrTenpoCdCSVLoopTbl(apintKigyoCdLoopCnt)
			For xIdx = 0 To apintKigyoCdLoopCnt
				aparrTenpoCdCSVLoopTbl(xIdx) = ""
				If InStr(Trim(CStr(Request("selTenpo"))), "NOSELECT") <> 0 Then
					'"選択無し"を選択 ⇒ 全店舗を対象
					xarrTempTenpo = Split(Trim(CStr(Request("hidTenpoData"))), ",")
					apblnFlgTenpoNoSelect = True
				Else
					'一つ以上の店舗を選択 ⇒ 選択店舗を対象
					xarrTempTenpo = Split(Trim(CStr(Request("selTenpo"))), ",", -1, 1)
					If UBound(xarrTempTenpo) > 0 Then
						'複数店舗選択
						apblnFlgTenpoMultiSelect = True
					End If
				End If
				'現在の企業CDの店舗のみ対象とする
				For xJdx = 0 To Ubound(xarrTempTenpo)
					If CLng(aparrKigyoCdLoopTbl(xIdx)) = CLng(Left(xarrTempTenpo(xJdx), 8)) Then
						If aparrTenpoCdCSVLoopTbl(xIdx) <> "" Then
							aparrTenpoCdCSVLoopTbl(xIdx) = aparrTenpoCdCSVLoopTbl(xIdx) & ","
						End If
						aparrTenpoCdCSVLoopTbl(xIdx) = aparrTenpoCdCSVLoopTbl(xIdx) & CStr(CInt(Right(xarrTempTenpo(xJdx), 4)))
					End If
				Next
			Next
			
		Case "3"	'★ SVR ★
			'If InStr(Trim(CStr(Request("selTenpo"))), "NOSELECT") <> 0 Then
			If InStr(Trim(CStr(Request("selTenpo"))), "0") <> 0 Then
				'"選択無し"を選択 ⇒ 全店舗を対象
				xarrTempTenpo = Split(Trim(CStr(Request("hidTenpoData"))), ",")
				apblnFlgTenpoNoSelect = True
			Else
				'一つ以上の店舗を選択 ⇒ 選択店舗を対象
				xarrTempTenpo = Split(Trim(CStr(Request("selTenpo"))), ",", -1, 1)
				If UBound(xarrTempTenpo) > 0 Then
					'複数店舗選択
					apblnFlgTenpoMultiSelect = True
				End If
			End If
			
			'選択店舗を企業別に分類する
			Redim aparrKigyoCdLoopTbl(0)
			apintKigyoCdLoopCnt = 0
			Redim aparrTenpoCdCSVLoopTbl(0)
			aparrKigyoCdLoopTbl(0) = CStr(CLng(Left(Trim(xarrTempTenpo(0)), 8)))
			aparrTenpoCdCSVLoopTbl(0) = ""
			For xIdx = 0 To UBound(xarrTempTenpo)
				If aparrKigyoCdLoopTbl(UBound(aparrKigyoCdLoopTbl)) <> CStr(CLng(Left(Trim(xarrTempTenpo(xIdx)), 8))) Then
					'企業ブレイク
					Redim Preserve aparrKigyoCdLoopTbl(UBound(aparrKigyoCdLoopTbl) + 1)
					Redim Preserve aparrTenpoCdCSVLoopTbl(UBound(aparrTenpoCdCSVLoopTbl) + 1)
					aparrKigyoCdLoopTbl(UBound(aparrKigyoCdLoopTbl)) = CStr(CLng(Left(Trim(xarrTempTenpo(xIdx)), 8)))
					aparrTenpoCdCSVLoopTbl(UBound(aparrTenpoCdCSVLoopTbl)) = ""
					apintKigyoCdLoopCnt = apintKigyoCdLoopCnt + 1
				End If
				
				If aparrTenpoCdCSVLoopTbl(UBound(aparrTenpoCdCSVLoopTbl)) <> "" Then
					aparrTenpoCdCSVLoopTbl(UBound(aparrTenpoCdCSVLoopTbl)) = aparrTenpoCdCSVLoopTbl(UBound(aparrTenpoCdCSVLoopTbl)) + ","
				End If
				aparrTenpoCdCSVLoopTbl(UBound(aparrTenpoCdCSVLoopTbl)) = aparrTenpoCdCSVLoopTbl(UBound(aparrTenpoCdCSVLoopTbl)) + CStr(CLng(Right(Trim(xarrTempTenpo(xIdx)), 4)))
				
			Next
			
	End Select
	
End Sub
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
%>

<%
Function afGetHiduke
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 対象日付・累積日付ｹﾞｯﾄ
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/09/18 Ver 001 版数を001とする  by 中本
'*            : 2007/03/12 Ver 7.3.12 エラーログ出力追加  by 飯塚
'************************************************************************
	Dim apstrKessanD			'決算日
	Dim apstrKessanM			'決算月
	Dim apstrDay				'WK
	Dim apstrHikakuF			'累計対象日FROM
	Dim apstrHikakuT			'累計対象日TO
	Dim apintCount				'対象日FROM～TOの間
	Dim apintYearF				'年
	Dim apintMonthF				'月
	Dim apintDateF				'日
	Dim apintYearT				'年
	Dim apintMonthT				'月
	Dim apintDateT				'日
	Dim apstrSql
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim apintNendoFlg
	Dim apintGetudoFlg
	Dim apstrDateFF
	Dim apstrDateTF
	Dim apstrDateFT
	Dim apstrDateTT
	dim apstrHikakuRuikeiF
	dim apstrHikakuRuikeiT
	
	afGetHiduke = False
	
	apstrSql = "select 月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ from M_企業 where 企業CD = " & aglngKigyoCd
	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "asGetData(crw.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gar150")
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	case SQL_SUCCESS
	end select
	apintNendoFlg  = apstrData(1,0)
	apintGetudoFlg = apstrData(0,0)
		
	apintYearF  = Request("TaisyoFrom_Year")
	apintMonthF = right("00" & Request("TaisyoFrom_Month"),2)
	apintDateF  = right("00" & Request("TaisyoFrom_Day"),2)
	apintYearT  = Request("TaisyoTo_Year")
	apintMonthT = right("00" & Request("TaisyoTo_Month"),2)
	apintDateT  = right("00" & Request("TaisyoTo_Day"),2)

	agintYF = apintYearF
	agintYT = apintYearT

	'決算月・決算日を抽出
	apstrKessanD = Request("hidKessanD")
	apstrKessanM = Request("hidKessanM")
	
	Select Case agintJyoken
	'年度指定
	Case "1"
	call csChangeNendo(apintYearF,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg,apstrDateFF,apstrDateTF)
	call csChangeNendo(apintYearT,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg,apstrDateFT,apstrDateTT)
	
	'対象期間FROM
	agstrDateF = left(apstrDateFF,7) ' apintYearF
		
	'対象期間TO
	agstrDateT = left(apstrDateTT,7) ' apintYearT 
		
	'ﾍｯﾀﾞ
	agstrHeader = "対象年　： " & left(apintYearF,4) & "年度" & _
				  " ～ " & left(apintYearT,4) & "年度" & _
				  "　　" & _
				  left(apstrDateFF,4) & "年" & _
				  mid(apstrDateFF,6,2) & "月" & _
				  right(apstrDateFF,2) & "日" & _
				  " ～ " & _
				  left(apstrDateTT,4) & "年" & _
				  mid(apstrDateTT,6,2) & "月" & _
				  right(apstrDateTT,2) & "日" 
		
	'月度指定
	Case "2"
		apstrHikakuF = apintyearF & "/" & apintMonthF
		apstrHikakuT = apintYearT & "/" & apintMonthT
		call csChangeGetudo(apstrHikakuF,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg,apstrDateFF,apstrDateTF)
		call csChangeGetudo(apstrHikakuT,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg,apstrDateFT,apstrDateTT)
		
		'対象期間FROM
		agstrDateF = apintyearF & "/" & apintMonthF
		'対象期間TO
		agstrDateT = apintyearT & "/" & apintMonthT

		'ﾍｯﾀﾞ
		agstrHeader = "対象月　： " & apintYearF & "年" & _
					  apintMonthF & "月度" & _
					  " ～ " 
					  
		agstrHeader = agstrHeader & _
				  apintYearT & "年" & _
				  apintMonthT & "月度"
		
		agstrHeader = agstrHeader & _
				  "　　" & _
				  left(apintYearF,4) & "年" & _
				  mid(apstrDateFF,6,2) & "月" & _
				  right("00" & apstrDateFF,2) & "日" & _
				  " ～ " & _
				  left(apintYearT,4) & "年" & _
				  mid(apstrDateTT,6,2) & "月" & _
				  right(apstrDateTT,2) & "日"
	'日指定
	Case "3"
		'対象日FROM
		agstrDateF = apintYearF & "/" & apintMonthF & "/" & apintDateF
		'対象日TO
		agstrDateT = apintYearT & "/" & apintMonthT & "/" & apintDateT

		'ﾍｯﾀﾞ
		'FROM～TOが同じ日は、天候も表示する
		if agstrDateF = agstrDateT then
			agstrHeader = "対象日 ： " & left(agstrDateF,4) & "年" & _
						  mid(agstrDateF,6,2) & "月" & _
						  right(agstrDateF,2) & "日"
		else
			agstrHeader = "対象日　：" & left(agstrDateF,4) & "年" & _
						  mid(agstrDateF,6,2) & "月" & _
						  right(agstrDateF,2) & "日" & _
						  " ～ " & _
						  left(agstrDateT,4) & "年" & _
						  mid(agstrDateT,6,2) & "月" & _
						  right(agstrDateT,2) & "日"
		end if

	End Select

'	afGetHiduke = SQL_SUCCESS
	afGetHiduke = True

end Function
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
'*  更新履歴　: 2010/03/03 Ver 001 版数を001とする by 弓山
'************************************************************************
	Dim xSql
	Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afGraphHTML = False
	
	'グラフデータ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "  FROM SVA_G客層別売上"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY "
	
	Select Case agintSort
		Case 1	'コード順
			xSql = xSql & " 客層CD asc, 客層名称 asc "
		Case 2	'組数順
			xSql = xSql & " 組数 desc, 客層CD asc " 
		Case 3	'客数順
			xSql = xSql & " 客数 desc, 客層CD asc "
	End Select	
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, True)
		Case SQL_NG
			'SQLエラー
			apintError = 99
			Call csOutputLogTxt(err.number, "afGraphHTML(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar150")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			apintError = SQL_DATA_NONE
			Exit Function
	End Select
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gar150g.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'直接設定
	Select Case agintSort
	Case 1,2	'コード順・組数順
		xobjSvf.AddItemAssign "縦横軸名称","横軸１：組数　横軸２：構成比　縦軸：客層"
		xobjSvf.AddItemAssign "縦軸名称", "組数（組）"
	Case 3	'客数順
		xobjSvf.AddItemAssign "縦横軸名称","横軸１：客数　横軸２：構成比　縦軸：客層"
		xobjSvf.AddItemAssign "縦軸名称", "客数（人）"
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
'*  更新履歴　: 2010/03/03 Ver 001 版数を001とする by 弓山
'************************************************************************
	Dim xSql
	Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afReportHTML = False
	
	
	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー"
	xSql = xSql & "  FROM SVA_客層別売上"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY 企業CD, 店舗CD"
	
	Select Case agintSort
		Case 1	'コード順
			xSql = xSql & ", 客層CD asc, 客層名称 asc "
		Case 2	'組数順
			xSql = xSql & ", 組数 desc, 客層CD asc " 
		Case 3	'客数順
			xSql = xSql & ", 客数 desc, 客層CD asc "
	End Select	
	
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, True)
		Case SQL_NG
			'SQLエラー
			apintError = 99
			Call csOutputLogTxt(err.number, "afReportHTML(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar150")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			apintError = SQL_DATA_NONE
			Exit Function
	End Select
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gar150.xml"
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
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview(3);")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afReportHTML = True
End Function
%>

<%
function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: ﾚﾎﾟｰﾄ表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/18 Ver 001 版数を001とする  by 中本
'*            : 2007/03/12 Ver 7.3.12 ActiveReportバージョン変更
'*            :                       Status表示処理追加         by 飯塚
'*          　: 2010/03/03 Ver 002 SVF化　機能追加 by 弓山
'************************************************************************
Dim tenpo
Dim tenponm
Dim apstrSql			'検索SQL文
Dim apintGoukeiFLG		'合計ﾌﾗｸﾞ
Dim xTemp
Dim xTemp2
Dim aparyKyakusou()
Dim aparyKyakusouG()
Dim xIdx
Dim xIdx2
Dim agstrDate
Dim apstrTenko
Dim agstrTenpo()
Dim agKouseihiData()    '構成比計算用データ配列
Dim agTotalKouseihi1
Dim agTotalKouseihi2

	'SQL文作成
	apstrSql = afMakeSql()	

	'合計ﾌﾗｸﾞｾｯﾄ
	if agstrTenpoData(0) = "NOSELECT" then
		apintGoukeiFLG = 1
	else
		apintGoukeiFLG = 0
	end if

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(5)
'☆☆☆　Satus表示　☆☆☆☆

	select case cfMkArraySearchData(apstrSql,xTemp,aparyKyakusou,false)
	case SQL_NG
	'エラー時
		call csOutputLogTxt(err.number, "asGetData(crw.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gar150")
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE,SQL_DATA_DEL
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	end select

	'登録用データ配列初期化
	redim agInsData(14,xTemp - 1)
	
	for xIdx = 0 to xTemp - 1
		agstrDate=""
		'対象日の設定
		Select Case cstr(agintJyoken)
		Case "1","2"	'年度指定
			agstrDate = agstrHeader
		Case "3"	'日指定
			if agstrDateF = agstrDateT then
				'天候
				apstrTenko=""
				Select Case CInt(aparyKyakusou(10,xIdx))
				Case 0
				    apstrTenko = " 天候：未入力"
				Case 1
				    apstrTenko = " 天候：晴"
				Case 2
				    apstrTenko = " 天候：曇"
				Case 3
				    apstrTenko = " 天候：雨"
				Case 4
				    apstrTenko = " 天候：雪"
				Case 5
				    apstrTenko = " 天候：その他"
				End Select
				'対象日
				agstrDate = agstrHeader & _
							"（" & weekdayname(CInt(weekday(agstrDateF)),true) & "）" & _
							apstrTenko
			else
				'対象日
				agstrDate = agstrHeader
			end if
		end select
		
		agInsData(0,xIdx) = agstrSessionID                 'ｾｯｼｮﾝID
		agInsData(1,xIdx) = agstrSystemDate                '作成日時
		agInsData(2,xIdx) = aparyKyakusou(0,xIdx)          '企業CD
		agInsData(3,xIdx) = aparyKyakusou(3,xIdx)          '企業CDL
		agInsData(4,xIdx) = aparyKyakusou(4,xIdx)          '企業名称L
		agInsData(5,xIdx) = aparyKyakusou(1,xIdx)          '店舗CD
		agInsData(6,xIdx) = aparyKyakusou(2,xIdx)          '店舗名称
		agInsData(7,xIdx) = agstrDate                      '対象日
		'ｿｰﾄ順
		select case agintsort
		case 1	'コード順
			agInsData(8,xIdx) = "コード順"
		case 2	'組数順
			agInsData(8,xIdx) = "組数順"
		case 3	'客数順
			agInsData(8,xIdx) = "客数順"
		end select	
		agInsData(9,xIdx) = aparyKyakusou(6,xIdx)          '客層CD
		agInsData(10,xIdx) = aparyKyakusou(7,xIdx)         '客層名称
		agInsData(11,xIdx) = aparyKyakusou(8,xIdx)         '組数
		agInsData(12,xIdx) = aparyKyakusou(9,xIdx)         '客数
	next
	
	'構成比計算
	apstrSql = "select 店舗CD " _
	         & ",sum(組数) as 合計組数 " _
	         & ",sum(客数) as 合計客数 "
	         
	apstrSql = apstrSql & "from " & Fnm
	
	apstrSql = apstrSql & " where 企業CD = " & aglngKigyoCd
	                    
	select case agintJyoken
	case 1
	'【年】
		'今年
		apstrSql = apstrSql & " and 売上年度 >= " & agintYF & " and 売上年度 <= " & agintYT
	
	case 2
	'【月】
		apstrSql = apstrSql & " and 売上年月 >= '" & agstrDateF & "' and 売上年月 <= '" & agstrDateT & "'"
	case 3
	'【日】
		if agstrDateF = agstrDateT then
			apstrSql = apstrSql & " and 売上日 = '" & agstrDateF & "' "
		else
			apstrSql = apstrSql & " and 売上日 >= '" & agstrDateF & "' and 売上日 <= '" & agstrDateT & "'"
		end if
	end select
	
	apstrSql = apstrSql & " group by 店舗CD "
	         
	select case cfMkArraySearchData(apstrSql,xTemp2,agKouseihiData,false)
	case SQL_NG
	'エラー時
		call csOutputLogTxt(err.number, "asGetData(crw.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gar150")
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE,SQL_DATA_DEL
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	end select
	
	for xIdx = 0 to xTemp - 1
		for xIdx2 = 0 to xTemp2 - 1
			if CInt(agInsData(5,xIdx)) = CInt(agKouseihiData(0,xIdx2)) then
				agInsData(13,xIdx) = agKouseihiData(1,xIdx2)   '組数(店舗計)
				agInsData(14,xIdx) = agKouseihiData(2,xIdx2)   '客数(店舗計)
			end if
		next
	next

	'insert関数を呼ぶ
	if Not(afInsData) then exit function
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(3)
'☆☆☆　Satus表示　☆☆☆☆

	
'*************************************************************************************************
'	総合計		
'*************************************************************************************************
	if  apintGoukeiFLG = 1 then


		
		ystr = ""
		'SELECT
		ystr = ystr & "select " & Fnm & ".客層CD,M_客層.客層名称" _
			 & ",sum(" & Fnm & ".組数) as 合計組数 " _
			 & ",sum(" & Fnm & ".客数) as 合計客数 " _
			 & "from " & Fnm & ",M_客層"
		if agintJyoken = 3 then
			ystr = ystr & ",M_店舗"
		end if	 
		
		'WHERE句
		select case agintJyoken
		case 1
		'【年】
			'今年
			ystr = ystr & " where " & Fnm & ".企業CD = " & aglngKigyoCd & " and "_
				 & "" & Fnm & ".売上年度 >= " & agintYF & " and " & Fnm & ".売上年度 <= " & agintYT & ""
	
		case 2
		'【月】
			ystr = ystr & " where " & Fnm & ".企業CD = " & aglngKigyoCd & " and "_
				 & "" & Fnm & ".売上年月 >= '" & agstrDateF & "' and " & Fnm & ".売上年月 <= '" & agstrDateT & "'"
	
		case 3
		'【日】
			ystr = ystr & " where " & Fnm & ".企業CD = " & aglngKigyoCd & " and "_
			 & "" & Fnm & ".売上日 >= '" & agstrDateF & "' and " & Fnm & ".売上日 <= '" & agstrDateT & "'"
		end select
			
		'店舗指定のとき
		tenpo = 0
		if agstrTenpoData(0) <> "NOSELECT" and len(agstrMeisaiTenpo) = "4" then
			tenpo = agstrMeisaiTenpo	
			ystr = ystr & " and " & Fnm & ".店舗CD = " & tenpo  
		end if
		ystr = ystr & " and " & Fnm & ".企業CD = M_客層.企業CD and " & Fnm & ".客層CD = M_客層.客層CD"

		if agintJyoken = 3 then
			ystr = ystr & " and " & Fnm & ".企業CD = M_店舗.企業CD and " & Fnm & ".店舗CD = M_店舗.店舗CD"
		end if
		
		'GROUP BY句
		ystr = ystr & " GROUP BY " & Fnm & ".客層CD,M_客層.客層名称 " 

'		ystr = ystr & "       ) WK_TBL"
'		ystr = ystr & xstrJoinSql
	

		'ORDER BY句
		select case agintsort 
		case 1	'コード順
			ystr = ystr & " order by " & Fnm & ".客層CD asc,M_客層.客層名称 asc "
		case 2	'組数順
			ystr = ystr & " order by sum(" & Fnm & ".組数) desc," & Fnm & ".客層CD asc"
		case 3	'客数順
			ystr = ystr & " order by sum(" & Fnm & ".客数) desc," & Fnm & ".客層CD asc "
		end select			

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(3)
'☆☆☆　Satus表示　☆☆☆☆

		select case cfMkArraySearchData(ystr,xTemp,aparyKyakusouG,false)
		case SQL_NG
		'エラー時
			call csOutputLogTxt(err.number, "asGetData(crw.asp):" & err.Description & "【SQL】" & ystr, "Error","gar150")
			call asErrorHTML(SQL_NG)
			exit function
		case SQL_DATA_NONE,SQL_DATA_DEL
			call asErrorHTML(SQL_DATA_NONE)
			exit function
		end select
		
		'対象日の設定
		'「↑↑↑で設定した値をそのまま使用」
		'「ただし日指定で範囲が1日の場合は再設定(天気の情報を設定しない)」
		if cstr(agintJyoken) = 3 then	'日指定
			if agstrDateF = agstrDateT then
				'対象日
				agstrDate = agstrHeader & _
							"（" & weekdayname(CInt(weekday(agstrDateF)),true) & "）"
			end if
		end if

		'登録用データ配列初期化
		redim agInsData(14,xTemp - 1)
	
		for xIdx = 0 to xTemp - 1
			agInsData(0,xIdx) = agstrSessionID                 'ｾｯｼｮﾝID
			agInsData(1,xIdx) = agstrSystemDate                '作成日時
			agInsData(2,xIdx) = 99999999					   '企業CD
			agInsData(3,xIdx) = aparyKyakusou(3,0)             '企業CDL
			agInsData(4,xIdx) = aparyKyakusou(4,0)             '企業名称L
			agInsData(5,xIdx) = 99999                          '店舗CD
			agInsData(6,xIdx) = ""                             '店舗名称
			agInsData(7,xIdx) = agstrDate                      '対象日
			'ｿｰﾄ順
			select case agintsort 
			case 1	'コード順
				agInsData(8,xIdx) = "コード順"
			case 2	'組数順
				agInsData(8,xIdx) = "組数順"
			case 3	'客数順
				agInsData(8,xIdx) = "客数順"
			end select	
			agInsData(9,xIdx) = aparyKyakusouG(0,xIdx)         '客層CD
			agInsData(10,xIdx) = aparyKyakusouG(1,xIdx)         '客層名称
			agInsData(11,xIdx) = aparyKyakusouG(2,xIdx)        '組数
			agInsData(12,xIdx) = aparyKyakusouG(3,xIdx)        '客数	
			agTotalKouseihi1 = Clng(agTotalKouseihi1) + Clng(agInsData(11,xIdx)) '組数合計
			agTotalKouseihi2 = Clng(agTotalKouseihi2) + Clng(agInsData(12,xIdx)) '客数合計
	    next

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(3)
'☆☆☆　Satus表示　☆☆☆☆

		'for xIdx = 0 to xTemp - 1
		'	agInsData(13,xIdx) = 0
		'	agInsData(14,xIdx) = 0
		'	for xIdx2 = 0 to xTemp2 - 1
		'		agInsData(13,xIdx) = Cint(agInsData(13,xIdx)) + Cint(agKouseihiData(1,xIdx2))  '組数(店舗計)
		'		agInsData(14,xIdx) = Cint(agInsData(14,xIdx)) + Cint(agKouseihiData(2,xIdx2))  '客数(店舗計)
		'	next
		'next
		
		for xIdx = 0 to xTemp - 1
			agInsData(13,xIdx) = 0
			agInsData(14,xIdx) = 0
			agInsData(13,xIdx) = agTotalKouseihi1  '組数(店舗計)
			agInsData(14,xIdx) = agTotalKouseihi2  '客数(店舗計)
			
		next
	
		'insert関数を呼ぶ
		if Not(afInsData) then exit function

	end if

	
	afOpenRpt = SQL_SUCCESS

end function
%>

<%
function afGetKensakuData()
'************************************************************************
'*  関数名　　: function afGetKensakuData() 
'*  版数　　　: 001
'*  機能概要　: A_日別客層Fよりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/18 Ver 001 版数を001とする  by 中本
'************************************************************************
	dim apstrResultFlg
	dim apstrSql	'検索SQL文

	'SQL文作成
	apstrSql = afMakeSql()

	'検索データの取得
	apstrResultFlg = cfMkArraySearchData(apstrSql,aglngTotalData,agstrTblData,false)
	
	select case apstrResultFlg	
	case SQL_DATA_NONE
	'該当データ無し時の処理
		call asErrorHTML(apstrResultFlg)
		exit function
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asErrorHTML(apstrResultFlg)
		exit function
	case SQL_NG
	'エラー時
		call csOutputLogTxt(err.number, "asGetData(crw.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gar150")
		call asErrorHTML(apstrResultFlg)
		exit function	
	case else
	'HTML文作成
		call asEditHTML_Kensaku
	end select

	afGetKensakuData = SQL_SUCCESS
	
end function
%>

<%
function afGetGraphData()
'************************************************************************
'*  関数名　　: function afGetGraphData() 
'*  版数　　　: 001
'*  機能概要　: A_日別客層Fよりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/21 Ver 001 版数を001とする  by 中本
'*            : 2007/03/12 Ver 7.3.12 Status表示処理追加
'*        	  :                       検索条件「客数順」の追加 by 飯塚
'************************************************************************
	dim apstrResultFlg
	dim apstrSql	'検索SQL文

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(5)
'☆☆☆　Satus表示　☆☆☆☆
	'SQL文作成
	
	
	select case agintsort
	case 1,2	'コード順/組数順
		apstrSql = "select 客層CD,客層名称,sum(合計組数),sum(前年合計組数)"
		apstrSql = apstrSql & " FROM("
		apstrSql = apstrSql & afMakeSql_Graph(apintTHISYEAR,0)
		apstrSql = apstrSql & " UNION " & afMakeSql_Graph(apintLASTYEAR,0)
		apstrSql = apstrSql & ") as a "
		apstrSql = apstrSql & "GROUP BY a.客層CD,a.客層名称 " 
	case 3	'客数順
		apstrSql = "select 客層CD,客層名称,sum(合計客数),sum(前年合計客数)"
		apstrSql = apstrSql & " FROM("
		apstrSql = apstrSql & afMakeSql_Graph(apintTHISYEAR,1)
		apstrSql = apstrSql & " UNION " & afMakeSql_Graph(apintLASTYEAR,1)
		apstrSql = apstrSql & ") as a "
		apstrSql = apstrSql & "GROUP BY a.客層CD,a.客層名称 " 
	end select
	
	'ORDER BY句
	select case agintsort 
	case 1	'コード順
		apstrSql = apstrSql & "order by a.客層CD asc,a.客層名称 asc " 
	case 2	'組数順
		apstrSql = apstrSql & "order by sum(a.合計組数) desc,a.客層CD asc"
	case 3	'客数順
		apstrSql = apstrSql & "order by sum(a.合計客数) desc,a.客層CD asc"
	end select		

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(3)
'☆☆☆　Satus表示　☆☆☆☆

	'検索データの取得
	apstrResultFlg = cfMkArraySearchData(apstrSql,aglngTotalData,agstrTblData,false)
	
	select case apstrResultFlg	
	case SQL_DATA_NONE
	'該当データ無し時の処理
		call asErrorHTML(apstrResultFlg)
		exit function
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asErrorHTML(apstrResultFlg)
		exit function
	case SQL_NG
	'エラー時
		call csOutputLogTxt(err.number, "asGetData(crw.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gar150")
		call asErrorHTML(apstrResultFlg)
		exit function	
	end select
	
	
	
	
'	case else
'	'HTML文作成
'		call csChartColorChange
'		call asEditHTML_Graph
'	end select

	afGetGraphData = SQL_SUCCESS
	
end function
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError(IN):SQL_DATA_NONE･･･ﾃﾞｰﾀ無し・SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/18 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case apintError
		case SQL_DATA_NONE
			apstrMsg = "検索データはありませんでした"
		case SQL_NG
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
		case SQL_DATA_DEL
			apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		case ELSE
			apstrMsg = "WKテーブルの作成に失敗しました"
	end select
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
%>
<script language="javascript">
<!--
//プレビューボタンdisabled解除
parent.fraCommand.asEnablePreviewButton();
-->
</script>
<%
	
	'HTML作成
%>
<%	if (agintEditFlg = agHYOJI_PREVIEW) then %>
		<body onload="//setTimeout('csClrRPTSTATUS()',3000)">
<%	else%>
		<body>
<%	end if%>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg%><strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
	
<%
end sub
%>

<%
Function afMakeSql()
'************************************************************************
'*  関数名　　: Sub afMakeSql()
'*  版数　　　: 001
'*  機能概要　: SQL作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/20 Ver 001 版数を001とする  by 中本
'*            : 2007/03/12 Ver 7.3.12 ActiveReportバージョン変更 by 飯塚
'************************************************************************
Dim n
Dim i
Dim tenpo
Dim tenponm
Dim apintTenpoData		'店舗選択ﾃﾞｰﾀ(ｶﾝﾏ区切り)
Dim apintIdx
Dim apstrSql			'検索SQL文

Dim xstrJoinSql
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoDisp_R
Dim xstrItemTenpoNM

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

	'明細ｾｯﾄ
	apintTenpoData	= replace(Request("selTenpo")," ","")
	agstrTenpoData  = split(cstr(apintTenpoData),",",-1,1)

	if apintTenpoData="" then
		redim agstrTenpoData(0)
		agstrTenpoData(0)=Request("hidTenpoData")
	end if

	agstrMeisaiTenpo = ""
	for apintIdx = 0 to ubound(agstrTenpoData)
		agstrMeisaiTenpo = agstrMeisaiTenpo & right("0000" & agstrTenpoData(apintIdx),4)
	next

	'検索条件によって使用ﾌｧｲﾙを変更する
	if agintJyoken = "3" then
		Fnm = "A_日別客層F"
	else
		Fnm = "A_月別客層F"
	end if	


	apstrSql = ""
	apstrSql = apstrSql & "SELECT WK_TBL.企業CD"
	apstrSql = apstrSql & "     , WK_TBL.店舗CD"
	apstrSql = apstrSql & "     , " & xstrItemTenpoNM     & " AS 店舗名称"
	apstrSql = apstrSql & "     , " & xstrItemKigyoCD_L   & " AS 企業CDL"
	apstrSql = apstrSql & "     , " & xstrItemKigyoNM_L   & " AS 企業名称L"
	apstrSql = apstrSql & "     , " & xstrItemKigyoDisp_R & " AS 企業名称R"
	apstrSql = apstrSql & "     , WK_TBL.客層CD"
	apstrSql = apstrSql & "     , WK_TBL.客層名称"
	apstrSql = apstrSql & "     , WK_TBL.合計組数"
	apstrSql = apstrSql & "     , WK_TBL.合計客数"
	if agintJyoken = "3" and agstrDateF = agstrDateT then
	apstrSql = apstrSql & "     , WK_TBL.天候"
	end if
	apstrSql = apstrSql & "  FROM ("

	'SELECT
	if agintJyoken = "3" and agstrDateF = agstrDateT then
		'日指定で1日のときは天候を取得
		apstrSql = apstrSql & "select A_日別客層F.企業CD,A_日別客層F.店舗CD,A_日別客層F.客層CD,M_客層.客層名称 " _
			 & ",sum(A_日別客層F.組数) as 合計組数,sum(A_日別客層F.客数) as 合計客数,isnull(A_日別売上F.天候,0) as 天候 " _
			 & "from A_日別客層F left join A_日別売上F " _

			 & " on A_日別客層F.企業CD=A_日別売上F.企業CD " _
			 & " and A_日別客層F.店舗CD=A_日別売上F.店舗CD " _
			 & " and A_日別売上F.売上日 = '" & agstrDateF & "' " _ 
			 & "     ,M_客層 "
			 
			 '& "     ,M_店舗,M_客層 " _			 
			 '& "     ,(select 企業CD,企業名称 from M_企業 where 企業CD = " & aglngKigyoCd & ") M_企業 "
	else
		apstrSql = apstrSql & "select " & Fnm & ".企業CD," & Fnm & ".店舗CD," & Fnm & ".客層CD,M_客層.客層名称 " _
			 & ",sum(" & Fnm & ".組数) as 合計組数 " _
			 & ",sum(" & Fnm & ".客数) as 合計客数 " _
			 & "from " & Fnm & ",M_客層 " '_
			 '& "     ,(select 企業CD,企業名称 from M_企業 where 企業CD = " & aglngKigyoCd & ") M_企業 "
	end if

	'WHERE句
	select case agintJyoken
	case 1
	'【年】
		'今年
		apstrSql = apstrSql & " where " & Fnm & ".企業CD = " & aglngKigyoCd & " and "_
			 & "" & Fnm & ".売上年度 >= " & agintYF & " and " & Fnm & ".売上年度 <= " & agintYT & ""
	
	case 2
	'【月】
		apstrSql = apstrSql & " where " & Fnm & ".企業CD = " & aglngKigyoCd & " and "_
			 & "" & Fnm & ".売上年月 >= '" & agstrDateF & "' and " & Fnm & ".売上年月 <= '" & agstrDateT & "'"
	
	case 3
	'【日】
		if agstrDateF = agstrDateT then
			apstrSql = apstrSql & " where " & Fnm & ".企業CD = " & aglngKigyoCd & " and "_
					 & "" & Fnm & ".売上日 = '" & agstrDateF & "' "
		else
			apstrSql = apstrSql & " where " & Fnm & ".企業CD = " & aglngKigyoCd & " and "_
					 & "" & Fnm & ".売上日 >= '" & agstrDateF & "' and " & Fnm & ".売上日 <= '" & agstrDateT & "'"
		end if
	end select
	
	apstrSql = apstrSql & " and (" & Fnm & ".組数 > 0 or " & Fnm & ".客数 > 0)"
	
	tenpo = 0
	if agstrTenpoData(0) <> "NOSELECT" then
		n = cint(len(agstrMeisaiTenpo))
		i = 0
		apstrSql = apstrSql & " and ("
		do until i = n
			i = i + 4
			tenpo = left(agstrMeisaiTenpo,i)
			if i <> 4 then
				apstrSql = apstrSql & " or "
				tenpo = right(tenpo,4)
			end if
			'tenpo = agstrMeisaiTenpo
			apstrSql = apstrSql & " " & Fnm & ".店舗CD = " & tenpo
		loop
		apstrSql = apstrSql & ")"
	end if
'	apstrSql = apstrSql & " and " & Fnm & ".企業CD = M_店舗.企業CD and " & Fnm & ".店舗CD = M_店舗.店舗CD"
	apstrSql = apstrSql & " and " & Fnm & ".企業CD = M_客層.企業CD and " & Fnm & ".客層CD = M_客層.客層CD"
	
	'GROUP BY句		
	if agintJyoken = "3" then
		if agstrDateF = agstrDateT then
			apstrSql = apstrSql & " GROUP BY A_日別売上F.天候,A_日別客層F.企業CD,A_日別客層F.店舗CD, " _
						& "" & Fnm & ".客層CD,M_客層.客層名称 " 
		else
			apstrSql = apstrSql & " GROUP BY " & Fnm & ".企業CD," & Fnm & ".店舗CD, " _
						& "" & Fnm & ".客層CD,M_客層.客層名称 " 
		end if
	else
		apstrSql = apstrSql & " GROUP BY " & Fnm & ".企業CD," & Fnm & ".店舗CD, " _
					& "" & Fnm & ".客層CD,M_客層.客層名称 " 
	end if
	
	apstrSql = apstrSql & "       ) WK_TBL"
	apstrSql = apstrSql & xstrJoinSql
	
	'ORDER BY句
	select case agintsort 
	case 1	'コード順
		apstrSql = apstrSql & " order by 店舗CD asc,客層CD asc,客層名称 asc " 
	case 2	'組数順
		apstrSql = apstrSql & " order by 店舗CD asc,合計組数 desc,客層CD asc "
	case 3	'客数順
		apstrSql = apstrSql & " order by 店舗CD asc,合計客数 desc,客層CD asc "
	end select			

	afMakeSql = apstrSql

end function
%>

<%
function afInsData()
'************************************************************************
'*  関数名　　: afInsData()
'*  版数　　　: 001
'*  機能概要　: 登録
'*  引数　　　: 無
'*  戻り値　　: 無
'*  備考　　　:
'*  更新履歴　: 2007/03/13 新規作成  by 飯塚
'************************************************************************
Dim xStr
Dim xRow			'行番号
Dim apstrKoseihi
Dim apstrKoseihi2

on error resume next

	afInsData = false	'戻値初期化
	
	'データ件数分繰り返す
	for xRow = 0 to cfArrayCount(agInsData,2) - 1

		'ワークテーブルDELETE
		xStr = "DELETE FROM SVA_客層別売上 " & _
		       "WHERE SESSIONID = '" & agstrSessionID & "'" & _
		       " AND 作成日時 = '" & agstrSystemdate & "'" & _
		       " AND 企業CD = " & agInsData(2,xRow) & _
		       " AND 店舗CD = " & agInsData(5,xRow) & _
		       " AND 客層CD = " & agInsData(9,xRow)

		objConn.EXECUTE xStr
	
		'HTML作成
		if err<>0 then
		'エラー時
			call csOutputLogTxt(err.number, "asGetData(crw.asp):" & err.Description & "【SQL】" & xStr, "Error","gar150")
			call asErrorHTML(99)
			exit function
		end if

		'構成比
		if ccur(agInsData(13,xRow)) <> 0 then
			apstrKoseihi = cfRoundNumber(ccur(cfsetzero(agInsData(11,xRow))) / ccur(agInsData(13,xRow)) * 100)
		else
			apstrKoseihi = 0
		end if
		if ccur(agInsData(14,xRow)) <> 0 then
			apstrKoseihi2 = cfRoundNumber(ccur(cfsetzero(agInsData(12,xRow))) / ccur(agInsData(14,xRow)) * 100)
		else
			apstrKoseihi2 = 0
		end if

		if Cint(agInsData(11,xRow)) <> 0 or Cint(agInsData(12,xRow)) <> 0 then
			xStr = "INSERT INTO SVA_客層別売上 VALUES("
			xStr = xStr & "'" & agInsData(0,xRow) & "',"   'セッション
			xStr = xStr & "'" & agInsData(1,xRow) & "',"   '作成日時
			xStr = xStr & agInsData(2,xRow) & ","          '企業CD
			If (agInsData(3, xRow) <> "") Then
				xStr = xStr & agInsData(3,xRow) & ","          '企業CDL
				xStr = xStr & "'" & agInsData(4,xRow) & "',"   '企業名称L
			else
				xStr = xStr & "      NULL ,"
				xStr = xStr & "      NULL ,"
			end if
			xStr = xStr & agInsData(5,xRow) & ","          '店舗CD
			xStr = xStr & "'" & agInsData(6,xRow) & "',"   '店舗名称
			xStr = xStr & "'" & agInsData(7,xRow) & "',"   '対象日
			xStr = xStr & "'" & agInsData(8,xRow) & "',"   'ｿｰﾄ順
			xStr = xStr & agInsData(9,xRow) & ","          '客層CD
			xStr = xStr & "'" & agInsData(10,xRow) & "',"   '客層名称
			xStr = xStr & agInsData(11,xRow) & ","         '組数
			xStr = xStr & apstrKoseihi & ","               '構成比組数
			xStr = xStr & agInsData(12,xRow) & ","         '客数
			xStr = xStr & apstrKoseihi2 & ")"              '構成比客数
					   
			objConn.EXECUTE xStr

			'HTML作成
			if err<>0 then
			'エラー時
				call csOutputLogTxt(err.number, "asGetData(crw.asp):" & err.Description & "【SQL】" & xStr, "Error","gar150")
				call asErrorHTML(99)
				exit function
			end if
		end if

	next
	
	afInsData = true	'戻値セット
	
end function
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
'*  更新履歴　: 2010/03/05 Ver 001 版数を001とする by 弓山
'************************************************************************
	Dim xSql
	Dim xstrTitle
	Dim apstrSql			'検索SQL文
	
	Dim agKouseihiData
	
	afInsertWkData_Graph = False

On Error Resume Next
	
	'タイトルの設定
	xstrTitle = ""
	xstrTitle = xstrTitle & "客層別売上"
		
	Select Case cstr(agintJyoken)
	Case "1"	'年度指定
		if agintYF = agintYT then
			agstrSearch = agintYT & "年度　"
		else
			agstrSearch = agintYF & "年度～" & agintYT & "年度　"
		end if
	Case "2"	'月度指定
		if agstrDateF = agstrDateT then
			agstrSearch = agstrDateT & "月度　"
		else
			agstrSearch = agstrDateF & "月度～" & agstrDateT & "月度　"
		end if
	Case "3"	'日指定
		if agstrDateF = agstrDateT then
			agstrSearch = agstrDateT & "　"
		else
			agstrSearch = agstrDateF & "～" & agstrDateT & "　"
		end if
	end select
	
	select case agintsort
	case 1,2	'コード順/組数順
		apstrSql = "select 客層CD,客層名称,sum(合計組数) as 組数 ,sum(前年合計組数) as 前年組数"
		apstrSql = apstrSql & " FROM("
		apstrSql = apstrSql & afMakeSql_Graph(apintTHISYEAR,0)
		apstrSql = apstrSql & " UNION " & afMakeSql_Graph(apintLASTYEAR,0)
		apstrSql = apstrSql & ") as a "
		apstrSql = apstrSql & "GROUP BY a.客層CD,a.客層名称 " 
	case 3	'客数順
		apstrSql = "select 客層CD,客層名称,sum(合計客数) as 客数 ,sum(前年合計客数) as 前年客数"
		apstrSql = apstrSql & " FROM("
		apstrSql = apstrSql & afMakeSql_Graph(apintTHISYEAR,1)
		apstrSql = apstrSql & " UNION " & afMakeSql_Graph(apintLASTYEAR,1)
		apstrSql = apstrSql & ") as a "
		apstrSql = apstrSql & "GROUP BY a.客層CD,a.客層名称 " 
	end select
	

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(3)
'☆☆☆　Satus表示　☆☆☆☆

		
	'SQL作成
	xSql = ""
	xSql = xSql & "INSERT INTO SVA_G客層別売上"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , タイトル"
	xSql = xSql & "     , 改頁区分"
	xSql = xSql & "     , 検索条件"
	xSql = xSql & "     , 客層CD"
	xSql = xSql & "     , 客層名称"
	xSql = xSql & "     , 組数"
	xSql = xSql & "     , 客数"
	xSql = xSql & "     , 組数構成比"
	xSql = xSql & "     , 客数構成比"
	xSql = xSql & "     , 前年組数"
	xSql = xSql & "     , 前年客数" 
	xSql = xSql & "     , 前年組数構成比"
	xSql = xSql & "     , 前年客数構成比 ) "
	xSql = xSql & "SELECT '" & Session.SessionID & "'"
	xSql = xSql & "     , '" & apstrSysDate & "'"
	xSql = xSql & "     , '" & xstrTitle & agstrGrfTitle & agstrSearch 	
	
	'検索条件
	Select Case agintsort		
	case  1	'コード順
		xSql = xSql &  "（コード順）' "
	case  2	'組数順
		xSql = xSql &  "（組数順）' "
	case  3	'客数順
		xSql = xSql &  "（客数順）'"
	end select
	
	xSql = xSql & "     ,0 AS 改頁区分 "

	'検索条件
	Select Case agintsort		
	case  1, 2	'コード順、組数順
		xSql = xSql &  ", 0 "
	case  3 	'客数順
		xSql = xSql &  ", 1 "
	end select
	xSql = xSql & "     ,WK_Tbl.客層CD"
	xSql = xSql & "     ,WK_Tbl.客層名称"
	'検索条件
	Select Case agintsort
	case  1, 2	'コード順、組数順
		xSql = xSql & "     ,WK_Tbl.組数"
		xSql = xSql & "     ,0 AS 客数"
	case  3 	'客数順
		xSql = xSql & "     ,0 AS 組数"
		xSql = xSql & "     ,WK_Tbl.客数"
	end select
		xSql = xSql & "     ,0 AS 組数構成比"
		xSql = xSql & "     ,0 AS 客数構成比"
	'検索条件
	Select Case agintsort
	case  1, 2	'コード順、組数順
		xSql = xSql & "     ,WK_Tbl.前年組数"
		xSql = xSql & "     ,0 AS 前年客数"
	case  3 	'客数順
		xSql = xSql & "     ,0 AS 前年組数"
		xSql = xSql & "     ,WK_Tbl.前年客数"
	end select
	xSql = xSql & "     ,0 AS 前年組数構成比"
	xSql = xSql & "     ,0 AS 前年客数構成比"
	
	xSql = xSql & " from("
	xSql = xSql & apstrSql
	xSql = xSql & "     ) AS WK_Tbl"
	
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
Function afMakeSql_Graph(apDateFlg,apKyakusuFlg)
'************************************************************************
'*  関数名　　: Sub afMakeSql_Graph(apstrDate_F,apstrDate_T)
'*  版数　　　: 001
'*  機能概要　: SQL作成
'*  引数　　　: apKyakusuFlg/0:縦軸組数 1:縦軸客数
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/20 Ver 001 版数を001とする  by 中本
'*            : 2007/03/12 Ver 7.3.12 検索条件「客数順」の追加 by 飯塚
'************************************************************************
Dim n
Dim i
Dim tenpo
Dim tenponm
Dim apintTenpoData		'店舗選択ﾃﾞｰﾀ(ｶﾝﾏ区切り)
Dim apintIdx
Dim apstrSql			'検索SQL文
Dim apstrSqlGokei		'合計組数部分のSQL
Dim apstrDate_F			'検索対象期間開始日
Dim apstrDate_T			'検索対象期間終了日

	'検索条件によって使用ﾌｧｲﾙを変更する
	if agintJyoken = "3" then
		Fnm = "A_日別客層F"
	else
		Fnm = "A_月別客層F"
	end if	

	if apDateFlg = apintTHISYEAR then
		'今年
		apstrDate_F = agstrDateF
		apstrDate_T = agstrDateT
		if apKyakusuFlg = 0 then
			apstrSqlGokei = "sum(" & Fnm & ".組数) as 合計組数,0 as 前年合計組数"
		else
			apstrSqlGokei = "sum(" & Fnm & ".客数) as 合計客数,0 as 前年合計客数"
		end if
	else
		'前年
		apstrDate_F = Format(DateAdd("yyyy",-1,agstrDateF),"yyyy/mm/dd")
		apstrDate_T = Format(DateAdd("yyyy",-1,agstrDateT),"yyyy/mm/dd")
		if apKyakusuFlg = 0 then
			apstrSqlGokei = "0 as 合計組数,sum(" & Fnm & ".組数) as 前年合計組数"
		else
			apstrSqlGokei = "0 as 合計客数,sum(" & Fnm & ".客数) as 前年合計客数"
		end if
	end if

	'明細ｾｯﾄ
	apintTenpoData	= replace(Request("selTenpo")," ","")
	agstrTenpoData  = split(cstr(apintTenpoData),",",-1,1)
	
	if apintTenpoData="" then
		redim agstrTenpoData(0)
		agstrTenpoData(0)=Request("hidTenpoData")
	end if

	'(全店舗選択)
	if apintTenpoData = "NOSELECT" or left(apintTenpoData,2) = "0," then
		agstrGrfTitle = " 【全店舗合計】"
	'(複数店舗選択)
	elseif ubound(agstrTenpoData) > 0 then
		agstrGrfTitle = " 【合計】"
	else
		'店舗名称取得
		if (afGetTenpo(agstrTenpoData(0))=false) then
			exit function
		end if
		if agstrGrfTitle <> "" and isnull(agstrGrfTitle) = false then
			agstrGrfTitle = " 【" + agstrGrfTitle + "】"
		end if 
	end if 


	agstrMeisaiTenpo = ""
	for apintIdx = 0 to ubound(agstrTenpoData)
		agstrMeisaiTenpo = agstrMeisaiTenpo & right("0000" & agstrTenpoData(apintIdx),4)
	next

	'SELECT
	apstrSql = "select " & Fnm & ".客層CD,M_客層.客層名称 " _
	 & "," & apstrSqlGokei _
	 & " from " & Fnm & ",M_店舗,M_客層"

	'WHERE句
	select case agintJyoken
	case 1
	'【年】
		if apDateFlg = apintTHISYEAR then
			'今年
			apstrDate_F = agintYF
			apstrDate_T = agintYT
		else
			'前年
			apstrDate_F = agintYF - 1
			apstrDate_T = agintYT - 1
		end if
	
		apstrSql = apstrSql & " where " & Fnm & ".企業CD = " & aglngKigyoCd & " and "_
			 & "" & Fnm & ".売上年度 >= " & apstrDate_F & " and " & Fnm & ".売上年度 <= " & apstrDate_T & ""
	
	case 2
	'【月】
		apstrSql = apstrSql & " where " & Fnm & ".企業CD = " & aglngKigyoCd & " and "_
			 & "" & Fnm & ".売上年月 >= '" & left(apstrDate_F,7) & "' and " & Fnm & ".売上年月 <= '" & left(apstrDate_T,7) & "'"
	
	case 3
	'【日】
		if apstrDate_F = apstrDate_T then
			apstrSql = apstrSql & " where " & Fnm & ".企業CD = " & aglngKigyoCd & " and "_
					 & "" & Fnm & ".売上日 = '" & apstrDate_F & "' "
		else
			apstrSql = apstrSql & " where " & Fnm & ".企業CD = " & aglngKigyoCd & " and "_
					 & "" & Fnm & ".売上日 >= '" & apstrDate_F & "' and " & Fnm & ".売上日 <= '" & apstrDate_T & "'"
		end if
	end select
	
	tenpo = 0
	if agstrTenpoData(0) <> "NOSELECT" then
		n = cint(len(agstrMeisaiTenpo))
		i = 0
		apstrSql = apstrSql & " and ("
		do until i = n
			i = i + 4
			tenpo = left(agstrMeisaiTenpo,i)
			if i <> 4 then
				apstrSql = apstrSql & " or "
				tenpo = right(tenpo,4)
			end if
			'tenpo = agstrMeisaiTenpo
			apstrSql = apstrSql & " " & Fnm & ".店舗CD = " & tenpo
		loop
		apstrSql = apstrSql & ")"
	end if
	apstrSql = apstrSql & " and " & Fnm & ".企業CD = M_店舗.企業CD and " & Fnm & ".店舗CD = M_店舗.店舗CD"
	apstrSql = apstrSql & " and " & Fnm & ".企業CD = M_客層.企業CD and " & Fnm & ".客層CD = M_客層.客層CD"
	
	if apKyakusuFlg = 0 then
		apstrSql = apstrSql & " and " & Fnm & ".組数 > 0 "	
	else
		apstrSql = apstrSql & " and " & Fnm & ".客数 > 0 "	
	end if

	'GROUP BY句		
	apstrSql = apstrSql & " GROUP BY " & Fnm & ".客層CD,M_客層.客層名称 " 

	afMakeSql_Graph = apstrSql

end function
%>

<%
Sub asEditHTML_Kensaku()
'************************************************************************
'*  関数名　　: Sub asEditHTML_Kensaku() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/20  Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apintIdx			'ループカウンタ
	Dim apintIdxs			'ループカウンタ2
	Dim apstrColor			'bgcolor
	
	Dim apstrKumisu			'組数カンマ編集
	Dim apstrKoseihi		'構成比
	Dim aplngKumisuGokei	'合計組数
	Dim aplngMaxCnt			'客層数
	
	'合計組数を求める
	aplngMaxCnt = ubound(agstrTblData,2)
	apintIdx = 0
	aplngKumisuGokei = 0
	do until apintIdx > aplngMaxCnt
		aplngKumisuGokei = aplngKumisuGokei + ccur(cfsetzero(agstrTblData(4,apintIdx)))
		apintIdx = apintIdx + 1
	loop
	
	'HTML文作成
	%>
	<body>
	<center>
	<form action="crw.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<table border="0" cellspacing="0" cellpadding="1">
			<tr>
				<td width="25%">　
					<label style="WIDTH: 75px" width="75px"></label>			
				</td>

	<!--見出し部-->
	<table width="600px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td nowrap width="100px" height="14px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white">客層コード</font>
			</td>
			<td nowrap width="300px" height="14px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white">客層名称</font>
			</td>
			<td nowrap width="100px" height="14px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white">組数</font>
			</td>
			<td nowrap width="100px" height="14px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white">構成比</font>
			</td>
		</tr>
		<!--明細部-->
	<%
		apintIdx = 0
		Do until apintIdx > ubound(agstrTblData,2)
				apstrColor = SELL_TABLE_FIELD
				apstrKoseihi = 0
				if aplngKumisuGokei <> 0 then
					apstrKoseihi = cfRoundNumber(ccur(cfsetzero(agstrTblData(4,apintIdx))) / ccur(aplngKumisuGokei) * 100)
				end if
	%>
			<tr height="10px" bgcolor="<% = apstrColor %>">
				<!--客層CD-->
				<td nowrap width="10px" height="10px" rowspan="1" align="left">
					<%= cfSetSpace(agstrTblData(2,apintIdx))%></td>
				<!--客層名称-->
				<td nowrap width="300px" height="10px" rowspan="1" align="left">
					<%= cfSetSpace(agstrTblData(3,apintIdx))%></td>
				<!--組数-->
				<td nowrap width="100px" height="10px" rowspan="1" align="right">
					<%= formatnumber(cfsetzero((agstrTblData(4,apintIdx))),0)%></td>
				<!--構成比-->
				<td nowrap width="100px" height="10px" rowspan="1" align="right">
					<font><%=apstrKoseihi & "%"%></font></td>
			</tr>
	<%
			apintIdx = apintIdx + 1
		Loop
	%>
	</table>
	</form>
	</center>
	</body>
	</html>
	
<%
end sub
%>

<%
Sub asEditHTML_Graph()
'************************************************************************
'*  関数名　　: Sub asEditHTML_Graph() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/21  Ver 001 版数を001とする  by 中本
'*  更新履歴　: 2003/06/26  Ver 002 グラフへの検索条件表示  by toho大森
'************************************************************************
	Dim apintIdx			'ループカウンタ
	Dim apintIdxs			'ループカウンタ2
	Dim apstrColor			'bgcolor
	
	Dim apstrKumisu			'組数カンマ編集
	Dim apstrKoseihi		'構成比
	Dim apstrKoseihi_Z		'構成比
	Dim aplngKumisuGokei	'合計組数
	Dim aplngKumisuGokei_Z	'前年合計組数
	Dim aplngMaxCnt			'客層数

	Dim Chart
	Dim Font
	Dim Toolbar
	
	Dim xName
	
	const apintTHISYEAR_KOSEI = 2
	const apintLASTYEAR_KOSEI = 3
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(3)
'☆☆☆　Satus表示　☆☆☆☆
	
	'合計組数を求める
	aplngMaxCnt = ubound(agstrTblData,2)
	apintIdx = 0
	aplngKumisuGokei = 0
	aplngKumisuGokei_Z = 0
	do until apintIdx > aplngMaxCnt
		aplngKumisuGokei = aplngKumisuGokei + ccur(cfsetzero(agstrTblData(2,apintIdx)))
		aplngKumisuGokei_Z = aplngKumisuGokei_Z + ccur(cfsetzero(agstrTblData(3,apintIdx))) 
		apintIdx = apintIdx + 1
	loop

	'グラフヘッダに表示する検索条件文字列の生成－追加 --------------------
	'ｿｰﾄ順				agintsort
	'日付表示範囲		agintJyoken

	Select Case cstr(agintJyoken)
	Case "1"	'年度指定
		if agintYF = agintYT then
			agstrSearch = agintYT & "年度　"
		else
			agstrSearch = agintYF & "年度～" & agintYT & "年度　"
		end if
	Case "2"	'月度指定
		if agstrDateF = agstrDateT then
			agstrSearch = agstrDateT & "月度　"
		else
			agstrSearch = agstrDateF & "月度～" & agstrDateT & "月度　"
		end if
	Case "3"	'日指定
		if agstrDateF = agstrDateT then
			agstrSearch = agstrDateT & "　"
		else
			agstrSearch = agstrDateF & "～" & agstrDateT & "　"
		end if
	end select
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(3)
'☆☆☆　Satus表示　☆☆☆☆

	'ｿｰﾄ順
	Select Case cstr(agintsort)		
	case "1"	'コード順
		agstrSearch = agstrSearch & "(コード順)"
	case "2"	'組数順
		agstrSearch = agstrSearch & "(組数順)"
	case "3"	'客数順
		agstrSearch = agstrSearch & "(客数順)"
	end select			
	
	agstrGrfTitle = agstrGrfTitle & agstrSearch
	'------------------------------------------------------------------

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

	' 操作監視履歴に処理終了を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteEndLog(false, agstrSystemDate)
	End If

%>
<script language="javascript">
<!--
//プレビューボタンdisabled解除
parent.fraCommand.asEnablePreviewButton();
-->
</script>
<%
	select case agintsort
	case 1,2	'コード順/組数順
		xName = "組数" 
	case 3
		xName = "客数"
	end select

	'HTML文作成
	%>
	<body>
	<center>

	<table width="90%">	
	<tr><td align="left">
		<font color="black">Ｘ軸：</font><font color="brown">客層</font>
		<font color="black">　　Ｙ軸：</font><font color="blue"><%=xName%></font>
		<font color="black">　　Ｙ２軸：</font><font color="green">構成比（％）</font>
	</td>
	<td  align=right>	
		<input type=button name=viewbtn value="モノクロ"  style="HEIGHT: 22px; WIDTH: 70px" 
			onclick="csChartColorChange(0,1)">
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
	Chart.OpenDataEx COD_VALUES,4,aplngMaxCnt + 1	'項目数=客層数、系列数=4（売上組数・構成比・前年売上組数・前年構成比）

	'Y軸、Y2軸を設定	※データの転送まえに行う  
	Chart.Series(0).YAxis = AXIS_Y
	Chart.Series(1).YAxis = AXIS_Y
	Chart.Series(2).YAxis = AXIS_Y2
	Chart.Series(3).YAxis = AXIS_Y2

	for apintIdx = 0 to aplngMaxCnt
		'第1データ系列（売上組数）
		Chart.ValueEx(0,apintIdx) = cfsetzero(agstrTblData(2,apintIdx))
		'第2データ系列（前年売上組数）
		Chart.ValueEx(1,apintIdx) = cfsetzero(agstrTblData(3,apintIdx))
		'第3データ系列（売上構成比）
		apstrKoseihi = 0
		if aplngKumisuGokei <> 0 then
			apstrKoseihi = cfRoundNumber(ccur(cfsetzero(agstrTblData(2,apintIdx))) / ccur(aplngKumisuGokei)*100)
'			apstrKoseihi = ccur(cfsetzero(agstrTblData(2,apintIdx))) / ccur(aplngKumisuGokei) * 100
		end if
		Chart.ValueEx(2,apintIdx) = apstrKoseihi
		'第4データ系列（前年構成比）
		apstrKoseihi_Z = 0
		if aplngKumisuGokei_Z <> 0 then
			apstrKoseihi_Z = cfRoundNumber(ccur(cfsetzero(agstrTblData(3,apintIdx))) / ccur(aplngKumisuGokei_Z)*100)
'			apstrKoseihi_Z = ccur(cfsetzero(agstrTblData(3,apintIdx))) / ccur(aplngKumisuGokei_Z) * 100
		end if
		Chart.ValueEx(3,apintIdx) = apstrKoseihi_Z
	next
	
	'------------------------------------------------------------------------------------------
	'通信チャネルCLOSE
	'------------------------------------------------------------------------------------------
	Chart.CloseData COD_VALUES

	'グラフの設定
	Chart.Series(0).Gallery = BAR
	Chart.Series(1).Gallery = BAR
	Chart.Series(2).Gallery = LINES
	Chart.Series(3).Gallery = LINES
	
	Chart.Series(2).Border = true
	Chart.Series(3).Border = True
	
	'ﾏｰｶの形状の設定
	Chart.Series(2).MarkerShape = MK_CIRCLE		'●
	Chart.Series(3).MarkerShape = MK_TRIANGLE	'▲
	
	'ｸﾞﾗﾌの色
	chart.OpenDataEx COD_COLORS,4,0
	chart.Color(0) = RGB(244,170,41)
	chart.Color(1) = RGB(0,63,113)
	chart.Color(2) = RGB(244,170,41)
	chart.Color(3) = RGB(0,63,113)
	chart.CloseData COD_COLORS

	'X軸ラベルを設定
	for apintIdx = 0 to aplngMaxCnt
		Chart.Legend(apintIdx) = cfSetSpace(agstrTblData(1,apintIdx)) 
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
	Chart.Axis(AXIS_Y2).Format = "##0.0"
	'Y軸、Y2軸の最小値設定
	Chart.Axis(AXIS_Y).min = 0
	Chart.Axis(AXIS_Y2).min = 0
	
	'データ系列の凡例ボックスを表示
	Chart.SerLegBox = TRUE
	'凡例ボックスを下に表示
	Chart.SerLegBoxObj.Docked = TGFP_BOTTOM
	'データ系列のラベル
	select case agintsort
	case 1,2	'コード順/組数順
		Chart.SerLeg(apintTHISYEAR) = "組数" 
		Chart.SerLeg(apintLASTYEAR) = "前年組数" 
	case 3
		Chart.SerLeg(apintTHISYEAR) = "客数" 
		Chart.SerLeg(apintLASTYEAR) = "前年客数" 
	end select
		Chart.SerLeg(apintTHISYEAR_KOSEI) = "構成比" 
		Chart.SerLeg(apintLASTYEAR_KOSEI) = "前年構成比" 
	'データ系列ラベルのフォントを変更
	call asSetFont(Chart.SerLegBoxObj.Font,10,True)

	'グラフタイトルを設定
	Chart.Title(CHART_TOPTIT) = "客　層　別　売　上" + agstrGrfTitle
	'グラフタイトルのフォントを変更
	call asSetFont(Chart.TopFont,12,True)

%>

<%= chart.GetHtmlTag("90%","90%")  %>

	</center>
	</body>
	</html>
	
<%
end sub
%>

<%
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
%>

<%
function cfRoundNumber(apcurNumber)
'************************************************************************
'*  関数名　　: function cfRoundNumber()
'*  版数　　　: 001
'*  機能概要　: 小数第2位を四捨五入する
'*  引数　　　: apcurNumber(in) 変換対象数値
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: 2001/09/20 Ver 001 版数を001とする  by 中本
'************************************************************************
Dim aplngRate		'桁数
Dim apResult		'変換後数値
Dim apResultInt
Dim apintFloat		'小数点の有無

	if apcurNumber = 0 then 
		cfRoundNumber = apcurNumber
	end if

	apcurNumber = ccur(apcurNumber) * 100
	apintFloat = instr(cstr(apcurNumber),".")
	if apintFloat <> 0 then
		apcurNumber = ccur(left(cstr(apcurNumber),apintFloat-1))
	end if
	
	if clng(Right(cstr(apcurNumber),1)) >= 5 then
		apcurNumber = apcurNumber + 10
	end if	
	
	apcurNumber = ccur(apcurNumber) / 10	
	apintFloat = instr(cstr(apcurNumber),".")
	if apintFloat <> 0 then
		apcurNumber = ccur(left(cstr(apcurNumber),apintFloat-1))
	end if	
	
	'数値設定
	apcurNumber = ccur(apcurNumber) / 10
	cfRoundNumber = FormatNumber(apcurNumber,1,-1)	
	
end function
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
'*  更新履歴　: 2002/06/27 Ver 001 版数を001とする  by 中本
'************************************************************************
Dim apstrSql		'SQL文

	afGetTenpo = false

	apstrSql = "SELECT 店舗名称 FROM M_店舗" & _
			   " WHERE 店舗CD in (" & pTempcd & ") and 企業CD = " & aglngKigyoCd 
 
	Select Case cfGetSearchData(apstrSql,agstrGrfTitle,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "asGetData(crw.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gar150")
		call asErrorHTML(SQL_NG)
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


<%@ Language=VBScript %>
<%option explicit%>
<%Response.Buffer = TRUE%> 
<%
Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : レポートのプレビュー画面を作成
'*  備考        :
'*  更新履歴    : 2004/05/24 Ver 001 版数を001とする  by 山村
'*              : 2009/06/04 Ver 002 PF2次フェーズ by 片平
'*              : 2010/02/10 Ver 003 SVF化、ｼﾞｰ/ｻﾞｰ/SVR機能対応 by 鈴木
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
	'■ 変数宣言
	Dim apstrSysDate			'ｼｽﾃﾑ日付
	Dim apintErrCd				'ｴﾗｰｺｰﾄﾞ
	Dim aplngKigyoCd			'ﾛｸﾞｵﾝ企業CD
	Dim apblnFlgSummary			'総合計表示ﾌﾗｸﾞ(日付比較による対象期間が異なる場合は非表示、店舗絞込み時も非表示)
	'前画面入力値
	Dim apintReqJyoken			'引継検索条件【1:年度 2:月度 3:日】
	Dim apstrReqFromY			'対象年FROM
	Dim apstrReqFromM			'対象月FROM(ｾﾞﾛﾌｫｰﾏｯﾄ)
	Dim apstrReqFromD			'対象日FROM(ｾﾞﾛﾌｫｰﾏｯﾄ)
	Dim apstrReqToY				'対象年TO
	Dim apstrReqToM				'対象月TO(ｾﾞﾛﾌｫｰﾏｯﾄ)
	Dim apstrReqToD				'対象日TO(ｾﾞﾛﾌｫｰﾏｯﾄ)
	Dim apstrReqDateFrom		'明細対象期間FROM
	Dim apstrReqDateTo			'明細対象期間TO
	Dim apstrReqHeader			'対象期間ヘッダ
	Dim apstrReqSelKigyo		'選択企業CD(未選択時"0")
	Dim apstrReqSelTenpoCSV		'選択店舗CD(未選択時"NOSELECT"、gar021以降の場合"企業CD + 店舗CD")
	'企業・業態ループ処理用変数
	Dim aparrKigyoGyotaiTbl()	'表示企業/業態情報配列
	Dim apintKigyoGyotaiCnt		'表示企業/業態配列件数
	Dim apstrLoopKigyoCd		'企業CD
	Dim apstrLoopGyotaiCd		'業態CD
	Dim apstrLoopTenpoCdCSV		'店舗CD(カンマ区切り)
	Dim apintLoopKessanD		'決算日
	Dim apintLoopKessanM		'決算月
	Dim apintLoopFlgGetudo		'月度ﾌﾗｸﾞ
	Dim apintLoopFlgNendo		'年度ﾌﾗｸﾞ
	Dim apstrLoopKigyoNm		'検索対象企業名称
	Dim aparrLoopOutSort(47,0)	'時間表示順位
	Dim apintLoopBunseki		'分析時間単位
	Dim apintLoopOutTimeKbn		'出力時間区分
	Dim apstrLoopDateFrom		'明細対象期間FROM(日付)
	Dim apstrLoopDateTo			'明細対象期間TO(日付)
	Dim apintLoopFlgRuikei		'累計表示ﾌﾗｸﾞ(年度、月度をまたぐ場合は非表示 0:非表示,0以外:表示)
	Dim apstrLoopRuikeiDateFrom	'累計対象期間FROM
	Dim apstrLoopRuikeiDateTo	'累計対象期間TO
	
	
	
	Dim apWkJikanTai()			'時間帯マスタ(比較用)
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
	parent.fraCommand.imgPreview.removeAttribute("disabled");
	parent.fraCommand.imgPreview.src="../images/preview.gif";
}

//-->
</script>
</head>

<%
	'主処理
	Call asMain

'☆☆☆　Satus表示　☆☆☆☆
	Call csClsPGSTATUS()	'異常終了時対応
'☆☆☆　Satus表示　☆☆☆☆
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/05/20 Ver 001 版数を001とする  by 山村
'*  更新履歴  : 2009/06/04 Rev 9.6.4 PF2次フェーズ by 片平
'************************************************************************
	Dim xIdx
	Dim xCol

On Error Resume Next
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	Call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆
	
	'----------------------------------------------
	'　セッション/システム値を取得、変数初期化
	'----------------------------------------------
	aplngKigyoCd = CLng(Session("wk_ComCD"))	'ﾛｸﾞｵﾝ企業CD
	apstrSysDate = cfSetDatetime()				'システム日付を取得
	apblnFlgSummary = False
	
	'----------------------------------------------
	'　前画面からの引継値を取得
	'----------------------------------------------
	apintReqJyoken = CInt(Request("hidJyoken"))		'検索条件【1:年度 2:月度 3:日】
	apstrReqFromY  = Request("TaisyoFrom_Year")		'対象年FROM
	apstrReqFromM  = Request("TaisyoFrom_Month")	'対象月FROM
	apstrReqFromD  = Request("TaisyoFrom_Day")		'対象日FROM
	apstrReqToY    = Request("TaisyoTo_Year")		'対象年TO
	apstrReqToM    = Request("TaisyoTo_Month")		'対象月TO
	apstrReqToD    = Request("TaisyoTo_Day")		'対象日TO
	apstrReqSelKigyo    = Replace(CStr(Request("selKigyoList")), " ", "")		'選択企業CD
	apstrReqSelTenpoCSV = Replace(CStr(Request("selTenpoList")), " ", "")		'選択店舗CD
	'店舗選択無しの場合、全店舗分のCSV文字列を取得する
	If InStr(apstrReqSelTenpoCSV, "NOSELECT") <> 0 Then
		If Not cfGetTenpoCSV(aplngKigyoCd, Session("LogonId"), 0, Right(Session("PROCID"),1), apstrReqSelTenpoCSV, True, True, "", True) Then
			Call csOutputLogTxt(err.number, "asMain(crw.asp):店舗CSV取得ｴﾗｰ", "Error", "gar020")
			Call asErrorHTML(99)
			Exit Sub
		End If
		'店舗が複数の場合、合計表示ﾌﾗｸﾞを立てる
		apblnFlgSummary = (InStr(apstrReqSelTenpoCSV, ",") <> 0)
	Else
		'各コードをｼﾝｸﾞﾙｸｫｰﾄで囲う(SQL実行時のｵｰﾊﾞｰﾌﾛｰ回避のため)
		apstrReqSelTenpoCSV = "'" & Replace(apstrReqSelTenpoCSV, ",", "','") & "'"
	End If
	
	
	'----------------------------------------------
	'　対象期間、ヘッダ文字列を設定
	'----------------------------------------------
	apstrReqHeader = ""
	Select Case apintReqJyoken
		Case 1	'年度指定
			apstrReqDateFrom = apstrReqFromY
			apstrReqDateTo   = apstrReqToY
			apstrReqHeader   = apstrReqHeader & apstrReqFromY & "年度 ～ "
			apstrReqHeader   = apstrReqHeader & apstrReqToY   & "年度"
		Case 2	'年月度指定
			apstrReqDateFrom = apstrReqFromY & "/" & apstrReqFromM
			apstrReqDateTo   = apstrReqToY & "/" & apstrReqToM
			apstrReqHeader   = apstrReqHeader & apstrReqFromY & "年" & apstrReqFromM & "月度 ～ "
			apstrReqHeader   = apstrReqHeader & apstrReqToY   & "年" & apstrReqToM   & "月度"
		Case 3	'年月日指定
			apstrReqDateFrom = apstrReqFromY & "/" & apstrReqFromM & "/" & apstrReqFromD
			apstrReqDateTo   = apstrReqToY & "/" & apstrReqToM & "/" & apstrReqToD
			apstrReqHeader   = apstrReqHeader & apstrReqFromY & "年"
			apstrReqHeader   = apstrReqHeader & apstrReqFromM & "月"
			apstrReqHeader   = apstrReqHeader & apstrReqFromD & "日 "
			If apstrReqDateFrom = apstrReqDateTo Then
				'FROM、TOが同じ場合、曜日も表示
				apstrReqHeader = apstrReqHeader & afGetWeekDay(apstrReqDateFrom)
			Else
				apstrReqHeader = apstrReqHeader & "～ "
				apstrReqHeader = apstrReqHeader & apstrReqToY & "年"
				apstrReqHeader = apstrReqHeader & apstrReqToM & "月"
				apstrReqHeader = apstrReqHeader & apstrReqToD & "日"
			End If
	End Select
	
	'----------------------------------------------
	'　DB接続
	'----------------------------------------------
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "asMain(crw.asp):DB接続ｴﾗｰ", "Error", "gar020")
		Call asErrorHTML(99)
		Exit Sub
	End If
	'操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, apstrSysDate)
	End If
	
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	
	'----------------------------------------------
	'　実績データの存在チェック
	'----------------------------------------------
	If Not afGetMeisai() Then
		Call asErrorHTML(apintErrCd)
		Call cfCloseDatabase
		Exit Sub
	End If
	
	
	'----------------------------------------------
	'　表示対象企業データ取得
	'----------------------------------------------
	If Not afGetDispKigyoInfo() Then
		Call asErrorHTML(apintErrCd)
		Call cfCloseDatabase
		Exit Sub
	End If
	
	
	'----------------------------------------------
	'　企業・業態毎ループでワーク登録処理実行
	'----------------------------------------------
	Dim xPrevBunseki		'前処理の分析時間単位
	Dim xPrevOutPut			'前処理の出力時間単位
	Dim xPrevOutSort(47,0)	'前処理の出力順(0～47)
	Dim xstrPrevDateFrom	'前処理の対象日付FROM
	Dim xstrPrevDateTo		'前処理の対象日付TO
	'▽▽▽▽▽ 企業/業態分ループ - ここから ▽▽▽▽▽
	For xIdx = 0 To UBound(aparrKigyoGyotaiTbl, 2)
		
		'前処理のデータを格納
		If xIdx <> 0 Then
			xPrevBunseki = apintLoopBunseki
			xPrevOutPut  = apintLoopOutTimeKbn
			For xCol = 0 To 47
				xPrevOutSort(xCol, 0) = aparrLoopOutSort(xCol, 0)
			Next
			xstrPrevDateFrom = apstrLoopDateFrom
			xstrPrevDateTo   = apstrLoopDateTo
		End If
		
		'処理用変数に値を格納
		apstrLoopKigyoCd    = aparrKigyoGyotaiTbl(0, xIdx)
		apstrLoopGyotaiCd   = aparrKigyoGyotaiTbl(1, xIdx)
		apstrLoopTenpoCdCSV = aparrKigyoGyotaiTbl(2, xIdx)
		apintLoopKessanD    = CInt(aparrKigyoGyotaiTbl(3, xIdx))
		apintLoopKessanM    = CInt(aparrKigyoGyotaiTbl(4, xIdx))
		apintLoopFlgGetudo  = CInt(aparrKigyoGyotaiTbl(5, xIdx))
		apintLoopFlgNendo   = CInt(aparrKigyoGyotaiTbl(6, xIdx))
		apstrLoopKigyoNm    = aparrKigyoGyotaiTbl(7, xIdx)
		
		For xCol = 0 To 47
			aparrLoopOutSort(xCol, 0) = aparrKigyoGyotaiTbl((xCol + 8), xIdx)
		Next
		apintLoopBunseki    = CInt(aparrKigyoGyotaiTbl(56,xIdx))
		apintLoopOutTimeKbn = CInt(aparrKigyoGyotaiTbl(57,xIdx))
		
		'初回時と企業CDブレイク時、日付を取得(apstrLoopDateFrom、apstrLoopDateTo)
		If xIdx = 0 Then
			If Not afGetHiduke() Then
				Exit Sub
			End If
		Else
			If aparrKigyoGyotaiTbl(0, (xIdx - 1)) <> apstrLoopKigyoCd Then
				If Not afGetHiduke() Then
					Exit Sub
				End If
			End If
		End If
		
		'合計表示判断
		If (apblnFlgSummary = True) And (xIdx <> 0) Then
			'出力順が異なる場合、合計は出力しない
			For xCol = 0 To 47
				If CInt(aparrLoopOutSort(xCol, 0)) <> CInt(xPrevOutSort(xCol, 0)) Then
					apblnFlgSummary = False
					Exit For
				End If
			Next
			'分析時間単位・出力時間単位が異なる場合、合計は出力しない
			If (CInt(xPrevBunseki) <> apintLoopBunseki) Or (CInt(xPrevOutPut) <> apintLoopOutTimeKbn) Then
				apblnFlgSummary = False
			End If
			'対象期間が異なる場合、合計は出力しない
			If (xstrPrevDateFrom <> apstrLoopDateFrom) Or (xstrPrevDateTo <> apstrLoopDateTo) Then
				apblnFlgSummary = False
			End If
		End If
			
'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		'WKデータ作成
		If Not asWkCreate() Then
			Call asErrorHTML(apintErrCd)
			Call cfCloseDatabase
			Exit Sub
		End If
			
'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
		
	Next
	'△△△△△ 企業/業態分ループ - ここまで △△△△△
	
	
	'----------------------------------------------
	'　合計データをワークに登録
	'----------------------------------------------
	If apblnFlgSummary Then
		If Not afTotalSQL() Then
			Call asErrorHTML(99)
			Call cfCloseDatabase
			Exit Sub
		End If
	End If
	
	
	'----------------------------------------------
	'　ワークデータを帳票ワークテーブルに移動
	'----------------------------------------------
	If Not afInsertSvaWk() Then
		Call asErrorHTML(99)
		Call cfCloseDatabase
		Exit Sub
	End If
	
	
	'----------------------------------------------
	'　帳票表示名を取得
	'----------------------------------------------
	If Not afUpdateWorkDataDisplayName() Then
		Call asErrorHTML(99)
		Call cfCloseDatabase
		Exit Sub
	End If
	
	
	'----------------------------------------------
	'　レポート生成・表示処理実行
	'----------------------------------------------
	If Not afOpenRpt Then
		Call asErrorHTML(apintErrCd)
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'DB接続解除
	Call cfCloseDatabase
End Sub
%>



<%
Function afGetDispKigyoInfo()
'************************************************************************
'*  関数名　　: Function afGetKigyoInfo() 
'*  版数　　　: 001
'*  機能概要　: 表示対象企業情報配列の取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/02/10 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xJdx
	Dim xarrTempTbl()
	Dim xintTempCnt
	
On Error Resume Next
	
	afGetDispKigyoInfo = False
	
	'表示対象企業取得(業態単位)
	xSql = ""
	xSql = xSql & "SELECT M_企業.企業CD"
	xSql = xSql & "     , M_店舗.業態CD"
	xSql = xSql & "     , M_店舗.店舗CD"
	xSql = xSql & "     , M_企業.決算日"
	xSql = xSql & "     , M_企業.決算月"
	xSql = xSql & "     , M_企業.月度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業.年度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業.企業略称"
	For xIdx = 0 To 47
		xSql = xSql & "     , IsNull(M_売上業態基本.出力順" & CStr(xIdx) & ", M_売上基本.出力順" & CStr(xIdx) & ") AS 出力順" & CStr(xIdx)
	Next
	xSql = xSql & "     , IsNull(M_売上業態基本.分析時間単位, M_売上基本.分析時間単位) AS 分析時間単位"
	xSql = xSql & "     , IsNull(M_売上業態基本.出力時間区分, M_売上基本.出力時間区分) AS 出力時間区分"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_企業.企業CD = M_店舗.企業CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_売上業態基本"
	xSql = xSql & "    ON M_店舗.企業CD = M_売上業態基本.企業CD"
	xSql = xSql & "   AND M_店舗.業態CD = M_売上業態基本.業態CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_売上基本"
	xSql = xSql & "    ON M_店舗.企業CD = M_売上基本.企業CD"
	xSql = xSql & " WHERE 1 = 1"
	Select Case Right(Session("PROCID"), 1)
		Case "0"	'★通常機能
			xSql = xSql & "  AND M_企業.企業CD = " & CStr(aplngKigyoCd)
			xSql = xSql & "  AND M_店舗.店舗CD IN (" & apstrReqSelTenpoCSV & ")"
		Case "1","2"	'★ｼﾞｰ/ｻﾞｰ機能
			If apstrReqSelKigyo <> "0" Then
				'企業選択が有る場合
				xSql = xSql & "  AND M_企業.企業CD = " & apstrReqSelKigyo
			End If
			xSql = xSql & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
			xSql = xSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & apstrReqSelTenpoCSV & ")"
		Case "3"	'★SVR機能
			xSql = xSql & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
			xSql = xSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4)) IN (" & apstrReqSelTenpoCSV & ")"
	End Select
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_企業.企業CD"
	xSql = xSql & "     , M_店舗.業態CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)	
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetDispKigyoInfo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar020")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintErrCd = 0
			Exit Function
	End Select
	
	'取得データを企業、業態別に分類しながら配列にセット
	apintKigyoGyotaiCnt = 0
	For xIdx = 0 To (xintTempCnt - 1)
		If xIdx = 0 Then
			'初回時、データセット
			Redim aparrKigyoGyotaiTbl(57, 0)
			For xJdx = 0 To 57
				aparrKigyoGyotaiTbl(xJdx, 0) = xarrTempTbl(xJdx, 0)
			Next
			apintKigyoGyotaiCnt = 1
		Else
			'２回目以降、企業/業態ブレイクを監視
			If (Trim(CStr(xarrTempTbl(0, xIdx - 1))) <> Trim(CStr(xarrTempTbl(0, xIdx)))) _
					Or (Trim(CStr(xarrTempTbl(1, xIdx - 1))) <> Trim(CStr(xarrTempTbl(1, xIdx)))) Then
				'企業か業態のブレイク時、新たな配列を確保
				Redim Preserve aparrKigyoGyotaiTbl(57, apintKigyoGyotaiCnt)
				For xJdx = 0 To 57
					aparrKigyoGyotaiTbl(xJdx, apintKigyoGyotaiCnt) = xarrTempTbl(xJdx, xIdx)
				Next
				apintKigyoGyotaiCnt = apintKigyoGyotaiCnt + 1
			Else
				'同一企業かつ業態の場合、店舗CDを追加
				aparrKigyoGyotaiTbl(2, (apintKigyoGyotaiCnt - 1)) = aparrKigyoGyotaiTbl(2, (apintKigyoGyotaiCnt - 1)) & "," & xarrTempTbl(2, xIdx)
			End If
		End If
	Next
	
	'正常終了
	afGetDispKigyoInfo = True
End Function
%>


<%
Function afGetMeisai
'************************************************************************
'*  関数名		: Function afGetMeisai() 
'*  版数		: 002
'*  機能概要	: 明細存在ﾁｪｯｸ
'*  引数		: 
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2001/07/30 Ver 001 版数を001とする  by 林田
'*				: 2010/02/10 Ver 002 ｼﾞｰｻﾞｰSVR機能追加 by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim xarrJissekiTblNm()
	Dim xarrItemNm()
	
On Error Resume Next
	
	'チェック対象のテーブルを設定
	Select Case apintReqJyoken
		Case 1	'年度指定の場合
			Redim xarrJissekiTblNm(1)
			Redim xarrItemNm(1)
			xarrJissekiTblNm(0) = "A_月別時間売上F"
			xarrItemNm(0) = "売上年度"
			xarrJissekiTblNm(1) = "A_月別ﾒﾆｭｰF"
			xarrItemNm(1) = "売上年度"
			
		Case 2	'月度指定の場合
			Redim xarrJissekiTblNm(1)
			Redim xarrItemNm(1)
			xarrJissekiTblNm(0) = "A_月別時間売上F"
			xarrItemNm(0) = "売上年月"
			xarrJissekiTblNm(1) = "A_月別ﾒﾆｭｰF"
			xarrItemNm(1) = "売上年月"
			
		Case 3	'日指定の場合
			Redim xarrJissekiTblNm(1)
			Redim xarrItemNm(1)
			xarrJissekiTblNm(0) = "A_日別時間売上F"
			xarrItemNm(0) = "売上日"
			xarrJissekiTblNm(1) = "A_日別ﾒﾆｭｰF"
			xarrItemNm(1) = "売上日"
			If apstrReqDateFrom = apstrReqDateTo Then
				Redim Preserve xarrJissekiTblNm(2)
				Redim Preserve xarrItemNm(2)
				xarrJissekiTblNm(2) = "A_日別売上F"
				xarrItemNm(2) = "売上日"
			End If
		
	End Select
	
	
	'存在チェック
	For xIdx = 0 To Ubound(xarrJissekiTblNm)
		xSql = ""
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & "        M_企業.企業CD"
		xSql = xSql & "  FROM M_企業"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       M_店舗"
		xSql = xSql & "    ON M_企業.企業CD = M_店舗.企業CD"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       " & xarrJissekiTblNm(xIdx)
		xSql = xSql & "    ON M_店舗.企業CD = " & xarrJissekiTblNm(xIdx) & ".企業CD"
		xSql = xSql & "   AND M_店舗.店舗CD = " & xarrJissekiTblNm(xIdx) & ".店舗CD"
		xSql = xSql & " WHERE " & xarrItemNm(xIDx) & " BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
		Select Case Right(Session("PROCID"), 1)
			Case "0"	'★通常機能
				xSql = xSql & "  AND M_企業.企業CD = " & CStr(aplngKigyoCd)
				xSql = xSql & "  AND M_店舗.店舗CD IN (" & apstrReqSelTenpoCSV & ")"
			Case "1","2"	'★ｼﾞｰ/ｻﾞｰ機能
				If apstrReqSelKigyo <> "0" Then
					'企業選択が有る場合
					xSql = xSql & "  AND M_企業.企業CD = " & apstrReqSelKigyo
				End If
				xSql = xSql & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
				xSql = xSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & apstrReqSelTenpoCSV & ")"
			Case "3"	'★SVR機能
				xSql = xSql & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
				xSql = xSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & apstrReqSelTenpoCSV & ")"
		End Select
		
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)	
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afGetDispKigyoInfo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar020")
				apintErrCd = 99
				Exit Function
			Case SQL_DATA_NONE,SQL_DATA_DEL
				apintErrCd = 0
				Exit Function
		End Select
		
	Next
	
	'正常終了
	afGetMeisai = True

End Function
%>

<%
Function afGetHiduke()
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 対象日付・累積日付を取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2004/05/19 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xKessanM		'決算月
	Dim xDateF_F		'明細対象期間FROM(日付)
	Dim xDateF_T		'明細対象期間FROM_To(日付)
	Dim xDateT_F		'明細対象期間TO_From(日付)
	Dim xDateT_T		'明細対象期間TO(日付)

On Error Resume Next
	
	afGetHiduke = False
	
	'◇ 対象期間を設定する ◇
	Select Case apintReqJyoken
		Case 1	'年度指定
			Call csChangeNendo(apstrReqDateFrom, apintLoopKessanM, apintLoopKessanD, apintLoopFlgNendo, apintLoopFlgGetudo, xDateF_F, xDateF_T)
			Call csChangeNendo(apstrReqDateTo, apintLoopKessanM, apintLoopKessanD, apintLoopFlgNendo, apintLoopFlgGetudo, xDateT_F, xDateT_T)
			'累計表示無し
			apintLoopFlgRuikei = 0
			'累計対象日FROM、TO
			apstrLoopRuikeiDateFrom = apstrReqDateFrom
			apstrLoopRuikeiDateTo = apstrReqDateTo
			
		Case 2	'年月度指定
			Call csGetGetudoDate(apstrReqDateFrom, apintLoopKessanD, apintLoopFlgGetudo, xDateF_F, xDateF_T)
			Call csGetGetudoDate(apstrReqDateTo, apintLoopKessanD, apintLoopFlgGetudo, xDateT_F, xDateT_T)
			xKessanM = Right("00" + CStr((apintLoopKessanM Mod 12) + 1), 2)
			
			'累計表示チェック
			If (cfGetNendo(apstrReqDateFrom, apintLoopKessanM, apintLoopFlgNendo) = cfGetNendo(apstrReqDateTo, apintLoopKessanM, apintLoopFlgNendo)) Then
				'明細対象期間FROMとTOが同年度の場合、累計表示有り
				apintLoopFlgRuikei = 1
			Else
				'明細対象期間FROMとTOが別年度の場合、累計表示無し
				apintLoopFlgRuikei = 0
			End If

			'累計対象日FROM、TO
			If (xKessanM <= apstrReqFromM) Or (xKessanM = "12") Then
				apstrLoopRuikeiDateFrom = apstrReqFromY & "/" & xKessanM
			Else
				apstrLoopRuikeiDateFrom = apstrReqFromY - 1 & "/" & xKessanM
			End If
			apstrLoopRuikeiDateTo = apstrReqToY & "/" & apstrReqToM
					      
		Case 3	'年月日指定
			xDateF_F = apstrReqDateFrom
			xDateT_T = apstrReqDateTo
			
			'累計表示チェック
			If (cfChangeNengetudo(apstrReqDateFrom, apintLoopKessanM, apintLoopKessanD, apintLoopFlgNendo, apintLoopFlgGetudo) _
					= cfChangeNengetudo(apstrReqDateTo, apintLoopKessanM, apintLoopKessanD, apintLoopFlgNendo, apintLoopFlgGetudo)) then
				'明細対象期間FROMとToが同年月度の場合、累計表示あり
				apintLoopFlgRuikei = 1
			Else
				'明細対象期間FROMとToが別年月度の場合、累計表示なし
				apintLoopFlgRuikei = 0
			End If
			
			'累計対象日FROM、TO
			If (apintLoopKessanD = 99) Then
				apstrLoopRuikeiDateFrom = left(apstrReqDateFrom,8) & "01"
			Else
				If (Right(apstrReqDateFrom, 2) > Right("00" & CStr(apintLoopKessanD), 2)) Then
					apstrLoopRuikeiDateFrom = Left(apstrReqDateFrom, 8) & Right("00" & CStr(apintLoopKessanD), 2)
					apstrLoopRuikeiDateFrom = Left(apstrReqDateFrom, 8) & Right("00" & DatePart("d", DateAdd("d", 1, apstrLoopRuikeiDateFrom)), 2)
				Else
					apstrLoopRuikeiDateFrom = Left(apstrReqDateFrom, 8) & Right("00" & CStr(apintLoopKessanD), 2)
					apstrLoopRuikeiDateFrom = Left(apstrReqDateFrom, 8) & Right("00" & DatePart("d", DateAdd("d", 1, apstrLoopRuikeiDateFrom)), 2)
					apstrLoopRuikeiDateFrom = DatePart("yyyy", DateAdd("m", -1, apstrLoopRuikeiDateFrom)) & "/" & Right("00" & DatePart("m", DateAdd("m", -1, apstrLoopRuikeiDateFrom)), 2) & "/" & Right(apstrLoopRuikeiDateFrom, 2)
				End If
			End If
			apstrLoopRuikeiDateTo = apstrReqToY & "/" & apstrReqToM & "/" & apstrReqToD
			
	End Select
	
	'取得日付をセット
	apstrLoopDateFrom = xDateF_F
	apstrLoopDateTo = xDateT_T
	
	'正常終了
	afGetHiduke = True
End Function
%>


<%
Function asWkCreate()
'************************************************************************
'*  関数名　　: Sub asWkCreate() 
'*  版数　　　: 001
'*  機能概要　: SQL文作成
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2004/05/20 Ver 001 版数を001とする  by 山村
'*            : 2009/06/04 Rev 9.6.4 PF2次フェーズ by 片平
'************************************************************************
	Dim xIdx
	Dim xRow
	Dim xSql
	Dim xDataCnt
	Dim xstrTblNmJikan		'時間別売上ﾃｰﾌﾞﾙ名
	Dim xstrTblNmMenu		'ﾒﾆｭｰ別売上ﾃｰﾌﾞﾙ名
	Dim xstrFieldNm			'検索日付ﾌｨｰﾙﾄﾞ
	Dim xarrJikanJskTbl()	'時間別売上データ
	Dim xarrJikantaiTbl()	'時間帯データ
	Dim	xstrJikanSort		'時間出力順
	Dim xstrJikanNm			'時間名称
	Dim xstrJikantaiSort	'時間帯出力順
	Dim xstrJikantaiNm		'時間帯名称
	
On Error Resume Next
	
	asWkCreate = False

	'◆ 使用するファイル名・フィールド名・対象日付・累計日付を取得 ◆
	Select Case apintReqJyoken
		Case 1	'年指定の場合
			xstrTblNmJikan  = "A_月別時間売上F"
			xstrTblNmMenu   = "A_月別ﾒﾆｭｰF"
			xstrFieldNm     = "売上年度"
		Case 2	'月指定の場合
			xstrTblNmJikan  = "A_月別時間売上F"
			xstrTblNmMenu   = "A_月別ﾒﾆｭｰF"
			xstrFieldNm	 = "売上年月"
		Case 3	'日指定の場合
			xstrTblNmJikan  = "A_日別時間売上F"
			xstrTblNmMenu   = "A_日別ﾒﾆｭｰF"
			xstrFieldNm     = "売上日"
	End Select

'時間別売上集計　☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆

    xSql = ""
	xSql = xSql & "SELECT TBL_時間.店舗CD"
	If (apintReqJyoken = 3) And (apstrReqDateFrom = apstrReqDateTo) Then
		'日指定 & 対象日付FROM～対象日付TOが同じ場合、売上ファイルより天候を抽出
		xSql = xSql & "     , IsNull(TBL_天候.天候, 0) AS 天候"
 	Else
		xSql = xSql & "     , 0 AS 天候"
	End If
	'日計を抽出
	xSql = xSql & "     , TBL_時間.時間"
	xSql = xSql & "     , TBL_時間.分"
	If apintLoopOutTimeKbn = 1 Then
		xSql = xSql & "     , TBL_時間.O客数"
		xSql = xSql & "     , TBL_時間.O金額"
		xSql = xSql & "     , TBL_時間.O累計客数"
		xSql = xSql & "     , TBL_時間.O累計金額"
	Else
		xSql = xSql & "     , TBL_時間.S客数"
		xSql = xSql & "     , TBL_時間.S金額"
		xSql = xSql & "     , TBL_時間.S累計客数"
		xSql = xSql & "     , TBL_時間.S累計金額"
	End If
	xSql = xSql & "  FROM (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , 時間"
	xSql = xSql & "             , 分"
	xSql = xSql & "             , SUM(O客数) AS O客数"
	xSql = xSql & "             , SUM(O金額) AS O金額"
	xSql = xSql & "             , SUM(S客数) AS S客数"
	xSql = xSql & "             , SUM(S金額) AS S金額"
	xSql = xSql & "             , SUM(O累計客数) AS O累計客数"
	xSql = xSql & "             , SUM(O累計金額) AS O累計金額"
	xSql = xSql & "             , SUM(S累計客数) AS S累計客数"
	xSql = xSql & "             , SUM(S累計金額) AS S累計金額"
	xSql = xSql & "             , SUM(ﾌﾗｸﾞ) AS ﾌﾗｸﾞ"
	xSql = xSql & "        FROM (SELECT 企業CD"
	xSql = xSql & "                   , 店舗CD"
	xSql = xSql & "                   , 時間"
	If apintLoopBunseki = 0 Then
		xSql = xSql & "                   , '00' AS 分"
	Else
		xSql = xSql & "                   , CASE WHEN 分 < 30 THEN '00' ELSE '30' END AS 分"
	End If
	xSql = xSql & "                   , O客数"
	xSql = xSql & "                   , O金額"
	xSql = xSql & "                   , S客数"
	xSql = xSql & "                   , S金額"
	xSql = xSql & "                   , 0 AS O累計客数"
	xSql = xSql & "                   , 0 AS O累計金額"
	xSql = xSql & "                   , 0 AS S累計客数"
	xSql = xSql & "                   , 0 AS S累計金額"
	xSql = xSql & "                   , 1 AS ﾌﾗｸﾞ"
	xSql = xSql & "                FROM " & xstrTblNmJikan
	xSql = xSql & "               WHERE " & xstrFieldNm & " BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
	xSql = xSql & "                 AND 企業CD =   " & apstrLoopKigyoCd
	xSql = xSql & "                 AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
	If apintLoopFlgRuikei = 1 Then
		'累計表示有り
		xSql = xSql & "               UNION ALL"
		xSql = xSql & "              SELECT 企業CD"
		xSql = xSql & "                   , 店舗CD"
		xSql = xSql & "                   , 時間"
		If apintLoopBunseki = 0 Then			
			xSql = xSql & "                   , '00' AS 分"
		Else
			xSql = xSql & "                   , CASE WHEN 分 < 30 THEN '00' ELSE '30' END AS 分"
		End If
		xSql = xSql & "                   , 0 AS O客数"
		xSql = xSql & "                   , 0 AS O金額"
		xSql = xSql & "                   , 0 AS S客数"
		xSql = xSql & "                   , 0 AS S金額"
		xSql = xSql & "                   , SUM(O客数) AS O累計客数"
		xSql = xSql & "                   , SUM(O金額) AS O累計金額"
		xSql = xSql & "                   , SUM(S客数) AS S累計客数"
		xSql = xSql & "                   , SUM(S金額) AS S累計金額"
		xSql = xSql & "                   , 1 AS ﾌﾗｸﾞ"
		xSql = xSql & "                FROM " & xstrTblNmJikan
		xSql = xSql & "               WHERE " & xstrFieldNm & " BETWEEN '" & apstrLoopRuikeiDateFrom & "' AND '" & apstrLoopRuikeiDateTo & "'"
		xSql = xSql & "                 AND 企業CD =   " & apstrLoopKigyoCd
		xSql = xSql & "                 AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
		xSql = xSql & "               GROUP BY"
		xSql = xSql & "                     企業CD"
		xSql = xSql & "                   , 店舗CD"
		xSql = xSql & "                   , 時間"
		xSql = xSql & "                   , 分"
	End If
	xSql = xSql & "             ) WKTBL"
	xSql = xSql & "       GROUP BY"
	xSql = xSql & "             企業CD"
	xSql = xSql & "           , 店舗CD"
	xSql = xSql & "           , 時間"
	xSql = xSql & "           , 分"
	xSql = xSql & "       ) TBL_時間"		
    If (apintReqJyoken = 3) And (apstrReqDateFrom = apstrReqDateTo) Then
		'日指定 & 対象日付FROM～対象日付TOが同じ場合、売上ファイルより天候を抽出
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       (SELECT A_日別売上F.企業CD"
		xSql = xSql & "             , A_日別売上F.店舗CD"
		xSql = xSql & "             , A_日別売上F.天候"
		xSql = xSql & "          FROM A_日別売上F"
		xSql = xSql & "         WHERE 売上日 BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
		xSql = xSql & "           AND A_日別売上F.企業CD =   " & apstrLoopKigyoCd
		xSql = xSql & "           AND A_日別売上F.店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
		xSql = xSql & "       ) TBL_天候"
		xSql = xSql & "    ON TBL_時間.企業CD = TBL_天候.企業CD"
		xSql = xSql & "   AND TBL_時間.店舗CD = TBL_天候.店舗CD"
	End If
	xSql = xSql & " WHERE ﾌﾗｸﾞ > 0" 
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       TBL_時間.店舗CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xDataCnt, xarrJikanJskTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "asWkCreate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar020")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			asWkCreate=True
			Exit Function
	End Select
	
	'業態別時間帯取得
	xSql = ""
	xSql = xSql & "SELECT M_時間帯業態.出力順"
	xSql = xSql & "     , M_時間帯業態.開始時間"
	xSql = xSql & "     , M_時間帯業態.開始分"
	xSql = xSql & "     , M_時間帯業態.終了時間"
	xSql = xSql & "     , M_時間帯業態.終了分"
	xSql = xSql & "     , M_時間帯業態.時間帯名称 "
	xSql = xSql & "  FROM M_売上業態基本"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_時間帯業態"
	xSql = xSql & "    ON M_売上業態基本.企業CD = M_時間帯業態.企業CD"
	xSql = xSql & "   AND M_売上業態基本.業態CD = M_時間帯業態.業態CD"
	xSql = xSql & " WHERE M_売上業態基本.企業CD = " & apstrLoopKigyoCd
	xSql = xSql & "   AND M_売上業態基本.業態CD = " & apstrLoopGyotaiCd
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       出力順"
	'SQL実行	
	Select Case cfMkArraySearchData(xSql, xDataCnt, xarrJikantaiTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "asWkCreate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar020")
			apintErrCd = 99
			Exit Function
			
		Case SQL_DATA_NONE
			'企業別時間帯取得
			xSql = ""
			xSql = xSql & "SELECT 出力順"
			xSql = xSql & "     , 開始時間"
			xSql = xSql & "     , 開始分"
			xSql = xSql & "     , 終了時間"
			xSql = xSql & "     , 終了分"
			xSql = xSql & "     , 時間帯名称"
			xSql = xSql & "  FROM M_時間帯"
			xSql = xSql & " WHERE 企業CD = " & apstrLoopKigyoCd
			xSql = xSql & " ORDER BY"
			xSql = xSql & "       出力順"
			'SQL実行
			Select Case cfMkArraySearchData(xSql, xDataCnt, xarrJikantaiTbl, False)
				Case SQL_NG
					Call csOutputLogTxt(err.number, "asWkCreate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar020")
					apintErrCd = 99
					Exit Function
			End Select	
			
		Case SQL_SUCCESS
			If IsNull(xarrJikantaiTbl(0,0)) Then
				Erase xarrJikantaiTbl
				xDataCnt=0
			End If
	End Select
	
	'時間帯マスタをチェックして合計出力フラグを設定
	If apblnFlgSummary Then
		If cfArrayCount(xarrJikantaiTbl, 2) > 0 Then
			'時間帯マスタが存在する場合
			If  cfArrayCount(apWkJikanTai, 2) > 0 Then
				'比較用ワークデータが存在する場合
				If (cfArrayCount(xarrJikantaiTbl, 2) = cfArrayCount(apWkJikanTai, 2)) Then
					For xRow = 0 To UBound(xarrJikantaiTbl, 2)
						'比較処理
						For xIdx = 0 To 5
							If CStr(apWkJikanTai(xIdx, xRow)) <> CStr(xarrJikantaiTbl(xIdx, xRow)) Then
								apblnFlgSummary = False
								Exit For
							End If
						Next
						If Not apblnFlgSummary Then
							Exit For
						End If
					Next
				Else
					apblnFlgSummary = False
				End If
			End If
			
			If apblnFlgSummary Then
				'比較用のワークにデータを保持
				Erase apWkJikanTai
				Redim Preserve apWkJikanTai(5, UBound(xarrJikantaiTbl, 2))
				For xRow = 0 To UBound(xarrJikantaiTbl, 2)
					For xIdx = 0 To 5
						apWkJikanTai(xIdx, xRow) = xarrJikantaiTbl(xIdx, xRow)
					Next
				Next
			End If
		Else
			'時間帯マスタが存在しない場合
			apblnFlgSummary = False
		End If
	End If
	
	'実績データ別処理
	For xRow = 0 To UBound(xarrJikanJskTbl, 2)
		
		'時間出力順、名称を設定
		xstrJikanSort = aparrLoopOutSort(((CInt(xarrJikanJskTbl(2, xRow)) * 2) + Int(CInt(xarrJikanJskTbl(3, xRow)) / 30)), 0)
		xstrJikanNm   = xarrJikanJskTbl(2, xRow) & "時" & Right("00" & xarrJikanJskTbl(3, xRow), 2) & "分台"
		If CInt(xstrJikanSort) <> 0 Then
			'時間
			xstrJikantaiSort = "0"
			xstrJikantaiNm = ""
			For xIdx = 0 To (xDataCnt - 1)
				If Right("00" & xarrJikantaiTbl(1,xIdx),2) > Right("00" & xarrJikantaiTbl(3,xIdx),2) Then
					'開始時 > 終了時(日またぎ)の場合
					If (Right("00" & xarrJikantaiTbl(1,xIdx),2) & Right("00" & xarrJikantaiTbl(2,xIdx),2)) <= (Right("00" & xarrJikanJskTbl(2,xRow),2) & Right("00" & xarrJikanJskTbl(3, xRow),2)) _
							Or (Right("00" & xarrJikantaiTbl(3,xIdx),2) & Right("00" & xarrJikantaiTbl(4,xIdx),2)) > (Right("00" & xarrJikanJskTbl(2,xRow),2) & Right("00" & xarrJikanJskTbl(3, xRow), 2)) Then
						'開始時分 <= 実績時分 または 終了時分 > 実績時分 の場合
						xstrJikantaiNm = xarrJikantaiTbl(1, xIdx) & ":" & RIGHT("00" & xarrJikantaiTbl(2, xIdx), 2) & "～" & xarrJikantaiTbl(3, xIdx) & ":" & RIGHT("00" & xarrJikantaiTbl(4, xIdx), 2)
						xstrJikantaiSort   = xarrJikantaiTbl(0, xIdx)
						
					End If
				Else
					'開始時 <= 終了時の場合
					If (RIGHT("00" & xarrJikantaiTbl(1,xIdx),2) & RIGHT("00" & xarrJikantaiTbl(2,xIdx),2)) <= (RIGHT("00" & xarrJikanJskTbl(2,xRow),2) & RIGHT("00" & xarrJikanJskTbl(3,xRow),2)) _
							And (RIGHT("00" & xarrJikantaiTbl(3,xIdx),2) & RIGHT("00" & xarrJikantaiTbl(4,xIdx),2)) > (RIGHT("00" & xarrJikanJskTbl(2,xRow),2) & RIGHT("00" & xarrJikanJskTbl(3,xRow), 2)) Then
						'開始時分 <= 実績時分 かつ 終了時分 > 実績時分 の場合
						xstrJikantaiNm = xarrJikantaiTbl(1, xIdx) & ":" & RIGHT("00" & xarrJikantaiTbl(2, xIdx), 2) & "～" & xarrJikantaiTbl(3, xIdx) & ":" & RIGHT("00" & xarrJikantaiTbl(4, xIdx), 2)
						xstrJikantaiSort   = xarrJikantaiTbl(0, xIdx)
						
					End If
				End If
			Next
			
			'WKに挿入
			xSql = ""
			xSql = xSql & "INSERT INTO WA_FC時間別売上"
			xSql = xSql & "     ( SESSIONID"
			xSql = xSql & "     , 作成日時"
			xSql = xSql & "     , FCKEY"
			xSql = xSql & "     , 企業CD"
			xSql = xSql & "     , 店舗CD"
			xSql = xSql & "     , 天候"
			xSql = xSql & "     , 時間出力順"
			xSql = xSql & "     , 時間名称"
			xSql = xSql & "     , 時間帯出力順"
			xSql = xSql & "     , 時間帯名称"
			xSql = xSql & "     , 客数"
			xSql = xSql & "     , 売上"
			xSql = xSql & "     , 累計客数"
			xSql = xSql & "     , 累計売上"
			xSql = xSql & "     , 累計表示区分"
			xSql = xSql & "     , 対象期間F"
			xSql = xSql & "     , 対象期間T"
			xSql = xSql & ") VALUES ("
			xSql = xSql & "       '" & Session.SessionID & "'"
			xSql = xSql & "     , '" & apstrSysDate & "'"
			xSql = xSql & "     , '" & Right("00000000" & apstrLoopKigyoCd, 9) & Right("00000" & xarrJikanJskTbl(0, xRow), 5) & "'"
			xSql = xSql & "     ,  " & apstrLoopKigyoCd
			xSql = xSql & "     ,  " & xarrJikanJskTbl(0, xRow)
			xSql = xSql & "     ,  " & xarrJikanJskTbl(1, xRow)
			xSql = xSql & "     ,  " & xstrJikanSort
			xSql = xSql & "     , '" & xstrJikanNm & "'"
			xSql = xSql & "     ,  " & xstrJikantaiSort
			xSql = xSql & "     , '" & xstrJikantaiNm & "'"
			xSql = xSql & "     ,  " & xarrJikanJskTbl(4, xRow)
			xSql = xSql & "     ,  " & xarrJikanJskTbl(5, xRow)
			xSql = xSql & "     ,  " & xarrJikanJskTbl(6, xRow)
			xSql = xSql & "     ,  " & xarrJikanJskTbl(7, xRow)
			xSql = xSql & "     ,  " & CStr(apintLoopFlgRuikei)
			xSql = xSql & "     , '" & apstrLoopDateFrom & "'"
			xSql = xSql & "     , '" & apstrLoopDateTo & "'"
			xSql = xSql & ")"
			'SQL実行
			If Not(cfExecSql(xSql)) Then
				Call csOutputLogTxt(err.number, "asWkCreate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar020")
				apintErrCd = 99
				Exit Function
			End If
		End If
	Next

'メニュー部門別売上集計　☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	xSql = ""
	xSql = xSql & "INSERT INTO WA_FCﾒﾆｭｰ部門売上"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , FCKEY"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 天候"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "     , ﾒﾆｭｰ部門CD"
	xSql = xSql & "     , ﾒﾆｭｰ部門名称"
	xSql = xSql & "     , 金額"
	xSql = xSql & "     , 合計金額"
	xSql = xSql & "     , 累計表示区分"
	xSql = xSql & "     , 対象期間F"
	xSql = xSql & "     , 対象期間T"
	xSql = xSql & "     ) "
	xSql = xSql & "SELECT '" & SESSION.SESSIONID & "'"
	xSql = xSql & "     , '" & apstrSysDate & "'"
	xSql = xSql & "     , Right('00000000' + Convert(Varchar, WK_ﾒﾆｭｰ.企業CD), 9) + Right('00000' + Convert(Varchar, WK_ﾒﾆｭｰ.店舗CD), 5)"
	xSql = xSql & "     , WK_ﾒﾆｭｰ.企業CD"
	xSql = xSql & "     , WK_ﾒﾆｭｰ.店舗CD"
	If (apintReqJyoken = 3) And (apstrReqDateFrom = apstrReqDateTo) Then
		'日指定 & 対象日付FROM～対象日付TOが同じ場合、売上ファイルより天候を抽出
		xSql = xSql & "     , IsNull(TBL_天候.天候, 0) AS 天候"
 	Else
		xSql = xSql & "     , 0 AS 天候"
	End If
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "     , ﾒﾆｭｰ部門CD"
	xSql = xSql & "     , ﾒﾆｭｰ部門名称"
	xSql = xSql & "     , SUM(売価金額)"
	xSql = xSql & "     , SUM(累計売価)"
	xSql = xSql & "     , " & CStr(apintLoopFlgRuikei)
	xSql = xSql & "     , '" & apstrLoopDateFrom & "'"
	xSql = xSql & "     , '" & apstrLoopDateTo & "'"
	xSql = xSql & " FROM (SELECT " & xstrTblNmMenu & ".企業CD"
	xSql = xSql & "            , " & xstrTblNmMenu & ".店舗CD"
	xSql = xSql & "            , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "            , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "            , ﾒﾆｭｰ部門CD"
	xSql = xSql & "            , ﾒﾆｭｰ部門名称"
	xSql = xSql & "            , SUM(売価金額) 売価金額"
	xSql = xSql & "            , 0 累計売価"
	xSql = xSql & "         FROM " & xstrTblNmMenu 
	xSql = xSql & "        WHERE " & xstrFieldNm & " BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
	xSql = xSql & "          AND " & xstrTblNmMenu & ".企業CD =   " & apstrLoopKigyoCd
	xSql = xSql & "          AND " & xstrTblNmMenu & ".店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
	xSql = xSql & "        GROUP BY"
	xSql = xSql & "              " & xstrTblNmMenu & ".企業CD"
	xSql = xSql & "            , " & xstrTblNmMenu & ".店舗CD"
	xSql = xSql & "            , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "            , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "            , ﾒﾆｭｰ部門CD"
	xSql = xSql & "            , ﾒﾆｭｰ部門名称" 
	If apintLoopFlgRuikei = 1 Then
		'累計表示有り
		xSql = xSql & "        UNION "
		xSql = xSql & "        SELECT " & xstrTblNmMenu & ".企業CD"
		xSql = xSql & "             , " & xstrTblNmMenu & ".店舗CD"
		xSql = xSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
		xSql = xSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
		xSql = xSql & "             , ﾒﾆｭｰ部門CD"
		xSql = xSql & "             , ﾒﾆｭｰ部門名称"
		xSql = xSql & "             , 0 売価金額"
		xSql = xSql & "             , SUM(売価金額) 累計売価"
		xSql = xSql & "          FROM " & xstrTblNmMenu 
		xSql = xSql & "         WHERE " & xstrFieldNm & " BETWEEN '" & apstrLoopRuikeiDateFrom & "' AND '" & apstrLoopRuikeiDateTo & "'"
		xSql = xSql & "           AND " & xstrTblNmMenu & ".企業CD =   " & apstrLoopKigyoCd
		xSql = xSql & "           AND " & xstrTblNmMenu & ".店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
		xSql = xSql & "         GROUP BY"
		xSql = xSql & "               " & xstrTblNmMenu & ".企業CD"
		xSql = xSql & "             , " & xstrTblNmMenu & ".店舗CD"
		xSql = xSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
		xSql = xSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
		xSql = xSql & "             , ﾒﾆｭｰ部門CD"
		xSql = xSql & "             , ﾒﾆｭｰ部門名称" 
	End If
	xSql = xSql & "       ) WK_ﾒﾆｭｰ"
	If (apintReqJyoken = 3) And (apstrReqDateFrom = apstrReqDateTo) Then
		'日指定 & 対象日付FROM～対象日付TOが同じ場合、売上ファイルより天候を抽出
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       (SELECT DISTINCT "
		xSql = xSql & "               A_日別売上F.企業CD"
		xSql = xSql & "             , A_日別売上F.店舗CD"
		xSql = xSql & "             , A_日別売上F.天候"
		xSql = xSql & "          FROM A_日別売上F"
		xSql = xSql & "         WHERE 売上日 BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
		xSql = xSql & "           AND A_日別売上F.企業CD =   " & apstrLoopKigyoCd
		xSql = xSql & "           AND A_日別売上F.店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
		xSql = xSql & "       ) TBL_天候"
		xSql = xSql & "    ON WK_ﾒﾆｭｰ.企業CD = TBL_天候.企業CD"
		xSql = xSql & "   AND WK_ﾒﾆｭｰ.店舗CD = TBL_天候.店舗CD"
	End If
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       WK_ﾒﾆｭｰ.企業CD"
	xSql = xSql & "     , WK_ﾒﾆｭｰ.店舗CD"
	If (apintReqJyoken = 3) And (apstrReqDateFrom = apstrReqDateTo) Then
		'日指定 & 対象日付FROM～対象日付TOが同じ場合、売上ファイルより天候を抽出
		xSql = xSql & "     , 天候"
	End If
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "     , ﾒﾆｭｰ部門CD"
	xSql = xSql & "     , ﾒﾆｭｰ部門名称"
	
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "asWkCreate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar020")
		apintErrCd = 99
		Exit Function
	End If
	
	'正常終了
	asWkCreate = True
End Function
%>


<%
Function afTotalSQL()
'************************************************************************
'*  関数名　　: afTotalSQL() 
'*  版数　　　: 001
'*  機能概要　: 総合計計算
'*  引数　　　: 無し
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　:
'*  更新履歴　: 2004/05/20 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xSql

On Error Resume Next
	
	afTotalSQL = False

	'時間別の総合計
	xSql = ""
	xSql = xSql & "INSERT INTO WA_FC時間別売上"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , FCKEY"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業名称"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , 天候"
	xSql = xSql & "     , 時間出力順"
	xSql = xSql & "     , 時間帯出力順"
	xSql = xSql & "     , 時間名称"
	xSql = xSql & "     , 時間帯名称"
	xSql = xSql & "     , 累計表示区分"
	xSql = xSql & "     , 対象期間F"
	xSql = xSql & "     , 対象期間T"
	xSql = xSql & "     , 客数"
	xSql = xSql & "     , 売上"
	xSql = xSql & "     , 累計客数"
	xSql = xSql & "     , 累計売上 ) "
	xSql = xSql & "SELECT SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , '99999999999999'"
	xSql = xSql & "     , 99999999"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , 99999"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 時間出力順"
	xSql = xSql & "     , 時間帯出力順"
	xSql = xSql & "     , 時間名称"
	xSql = xSql & "     , 時間帯名称"
	xSql = xSql & "     , 累計表示区分"
	xSql = xSql & "     , 対象期間F"
	xSql = xSql & "     , 対象期間T"
	xSql = xSql & "     , SUM(客数)"
	xSql = xSql & "     , SUM(売上)"
	xSql = xSql & "     , SUM(累計客数)"
	xSql = xSql & "     , SUM(累計売上)"
	xSql = xSql & "  FROM WA_FC時間別売上"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 時間出力順"
	xSql = xSql & "     , 時間帯出力順"
	xSql = xSql & "     , 時間名称"
	xSql = xSql & "     , 時間帯名称"
	xSql = xSql & "     , 累計表示区分"
	xSql = xSql & "     , 対象期間F"
	xSql = xSql & "     , 対象期間T"
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afTotalSQL(crw.asp):" & "【SQL】" & xSql, "Error", "gar020")
		Exit Function
	End If

	'ﾒﾆｭｰ部門別の総合計
	xSql = ""
	xSql = xSql & "INSERT INTO WA_FCﾒﾆｭｰ部門売上"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , FCKEY"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業名称"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , 天候"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "     , ﾒﾆｭｰ部門CD"
	xSql = xSql & "     , ﾒﾆｭｰ部門名称"
	xSql = xSql & "     , 累計表示区分"
	xSql = xSql & "     , 対象期間F"
	xSql = xSql & "     , 対象期間T"
	xSql = xSql & "     , 金額"
	xSql = xSql & "     , 合計金額 ) "
	xSql = xSql & "SELECT SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , '99999999999999'"
	xSql = xSql & "     , 99999999"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , 99999"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "     , ﾒﾆｭｰ部門CD"
	xSql = xSql & "     , ﾒﾆｭｰ部門名称"
	xSql = xSql & "     , 累計表示区分"
	xSql = xSql & "     , 対象期間F"
	xSql = xSql & "     , 対象期間T"
	xSql = xSql & "     , SUM(金額)"
	xSql = xSql & "     , SUM(合計金額)"
	xSql = xSql & "  FROM WA_FCﾒﾆｭｰ部門売上"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "     , ﾒﾆｭｰ部門CD"
	xSql = xSql & "     , ﾒﾆｭｰ部門名称"
	xSql = xSql & "     , 累計表示区分"
	xSql = xSql & "     , 対象期間F"
	xSql = xSql & "     , 対象期間T"
	objconn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afTotalSQL(crw.asp):" & "【SQL】" & xSql, "Error", "gar020")
		Exit Function
	End If
	
	'正常終了
	afTotalSQL = True
End Function
%>

<%
Function afInsertSvaWk()
'************************************************************************
'*  関数名　　: afInsertSvaWk() 
'*  版数　　　: 001
'*  機能概要　: 帳票ワークデータ作成
'*  引数　　　: 無し
'*  戻り値　　: True：成功、False：失敗
'*  備考　　　:
'*  更新履歴　: 2010/02/10 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xSqlCommon
	Dim xSql
	
On Error Resume Next
	
	afInsertSvaWk = False
	
	'出力対象データのキー情報を持つサブクエリ
	xSqlCommon = ""
	xSqlCommon = xSqlCommon & "SELECT DISTINCT"
	xSqlCommon = xSqlCommon & "       WA_FCﾒﾆｭｰ部門売上.SESSIONID"
	xSqlCommon = xSqlCommon & "     , WA_FCﾒﾆｭｰ部門売上.作成日時"
	xSqlCommon = xSqlCommon & "     , WA_FCﾒﾆｭｰ部門売上.企業CD"
	xSqlCommon = xSqlCommon & "     , WA_FCﾒﾆｭｰ部門売上.店舗CD"
	xSqlCommon = xSqlCommon & "     , WA_FCﾒﾆｭｰ部門売上.累計表示区分"
	xSqlCommon = xSqlCommon & "     , WA_FCﾒﾆｭｰ部門売上.天候"
	xSqlCommon = xSqlCommon & "     , WA_FCﾒﾆｭｰ部門売上.対象期間F"
	xSqlCommon = xSqlCommon & "     , WA_FCﾒﾆｭｰ部門売上.対象期間T"
	xSqlCommon = xSqlCommon & "  FROM WA_FCﾒﾆｭｰ部門売上"
	xSqlCommon = xSqlCommon & " WHERE WA_FCﾒﾆｭｰ部門売上.SESSIONID = '" & Session.SessionID & "'"
	xSqlCommon = xSqlCommon & "   AND WA_FCﾒﾆｭｰ部門売上.作成日時  = '" & apstrSysDate & "'"
	xSqlCommon = xSqlCommon & " UNION "
	xSqlCommon = xSqlCommon & "SELECT DISTINCT"
	xSqlCommon = xSqlCommon & "       WA_FC時間別売上.SESSIONID"
	xSqlCommon = xSqlCommon & "     , WA_FC時間別売上.作成日時"
	xSqlCommon = xSqlCommon & "     , WA_FC時間別売上.企業CD"
	xSqlCommon = xSqlCommon & "     , WA_FC時間別売上.店舗CD"
	xSqlCommon = xSqlCommon & "     , WA_FC時間別売上.累計表示区分"
	xSqlCommon = xSqlCommon & "     , WA_FC時間別売上.天候"
	xSqlCommon = xSqlCommon & "     , WA_FC時間別売上.対象期間F"
	xSqlCommon = xSqlCommon & "     , WA_FC時間別売上.対象期間T"
	xSqlCommon = xSqlCommon & "  FROM WA_FC時間別売上"
	xSqlCommon = xSqlCommon & " WHERE WA_FC時間別売上.SESSIONID = '" & Session.SessionID & "'"
	xSqlCommon = xSqlCommon & "   AND WA_FC時間別売上.作成日時  = '" & apstrSysDate & "'"
	
	'ﾒﾆｭｰｸﾞﾙｰﾌﾟ/時間帯別のデータ
	xSql = ""
	xSql = xSql & "INSERT INTO SVA_営業報告"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 天候"
	xSql = xSql & "     , 段落番号"
	xSql = xSql & "     , 行番号"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ別金額"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ別累計"
	xSql = xSql & "     , 時間帯出力順"
	xSql = xSql & "     , 時間帯名称"
	xSql = xSql & "     , 時間帯客数"
	xSql = xSql & "     , 時間帯売上"
	xSql = xSql & "     , 時間帯客単価"
	xSql = xSql & "     , 時間帯客数累計"
	xSql = xSql & "     , 時間帯売上累計"
	xSql = xSql & "     , 時間帯客単価累計"
	xSql = xSql & "     , ﾒﾆｭｰ部門CD"
	xSql = xSql & "     , ﾒﾆｭｰ部門名称"
	xSql = xSql & "     , ﾒﾆｭｰ部門別金額"
	xSql = xSql & "     , ﾒﾆｭｰ部門別累計"
	xSql = xSql & "     , 時間出力順"
	xSql = xSql & "     , 時間名称"
	xSql = xSql & "     , 時間客数"
	xSql = xSql & "     , 時間売上"
	xSql = xSql & "     , 時間客単価"
	xSql = xSql & "     , 時間客数累計"
	xSql = xSql & "     , 時間売上累計"
	xSql = xSql & "     , 時間客単価累計"
	xSql = xSql & "     , 累計表示区分"
	xSql = xSql & "     , 対象日 ) "
	xSql = xSql & "SELECT '" & Session.SessionID & "' AS SESSIONID"
	xSql = xSql & "     , '" & apstrSysDate & "' AS 作成日時"
	xSql = xSql & "     , WK_TBL.企業CD"
	xSql = xSql & "     , WK_TBL.店舗CD"
	xSql = xSql & "     , WK_TBL.天候"
	xSql = xSql & "     , 1"
	xSql = xSql & "     , WK_TBL.行番号"
	xSql = xSql & "     , WK_TBL.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , WK_TBL.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "     , WK_TBL.ﾒﾆｭｰｸﾞﾙｰﾌﾟ別金額"
	xSql = xSql & "     , WK_TBL.ﾒﾆｭｰｸﾞﾙｰﾌﾟ別累計"
	xSql = xSql & "     , WK_TBL.時間帯出力順"
	xSql = xSql & "     , WK_TBL.時間帯名称"
	xSql = xSql & "     , WK_TBL.時間帯客数"
	xSql = xSql & "     , WK_TBL.時間帯売上"
	xSql = xSql & "     , CASE WHEN (WK_TBL.時間帯出力順 <> 999)"
	xSql = xSql & "            THEN CASE WHEN WK_TBL.時間帯客数 <> 0"
	xSql = xSql & "                      THEN WK_TBL.時間帯売上 / WK_TBL.時間帯客数"
	xSql = xSql & "                      ELSE 0"
	xSql = xSql & "                  END"
	xSql = xSql & "            ELSE NULL"
	xSql = xSql & "        END AS 時間帯客単価"
	xSql = xSql & "     , WK_TBL.時間帯客数累計"
	xSql = xSql & "     , WK_TBL.時間帯売上累計"
	xSql = xSql & "     , CASE WHEN (WK_TBL.累計表示区分 = 1) AND (WK_TBL.時間帯出力順 <> 999)"
	xSql = xSql & "            THEN CASE WHEN WK_TBL.時間帯客数累計 <> 0"
	xSql = xSql & "                      THEN WK_TBL.時間帯売上累計 / WK_TBL.時間帯客数累計"
	xSql = xSql & "                      ELSE 0"
	xSql = xSql & "                  END"
	xSql = xSql & "            ELSE NULL"
	xSql = xSql & "        END AS 時間帯客単価累計"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , WK_TBL.累計表示区分"
	If apintReqJyoken = 3 Then
		'年月日指定の場合、対象日FromとToが同じ場合天候を表示する
		xSql = xSql & "     , '" & apstrReqHeader & "'"
		xSql = xSql & "       + CASE WK_TBL.天候"
		xSql = xSql & "              WHEN 1 THEN '  天候：晴'"
		xSql = xSql & "              WHEN 2 THEN '  天候：曇'"
		xSql = xSql & "              WHEN 3 THEN '  天候：雨'"
		xSql = xSql & "              WHEN 4 THEN '  天候：雪'"
		xSql = xSql & "              WHEN 5 THEN '  天候：その他'"
		xSql = xSql & "              ELSE ''"
		xSql = xSql & "          END "
	Else
		'年度、年月度指定の場合、対象日From～Toも表示する
		xSql = xSql & "     , '" & apstrReqHeader & "   '"
		xSql = xSql & "       + SubString(対象期間F, 1, 4) + '年'"
		xSql = xSql & "       + SubString(対象期間F, 6, 2) + '月'"
		xSql = xSql & "       + SubString(対象期間F, 9, 2) + '日 ～ '"
		xSql = xSql & "       + SubString(対象期間T, 1, 4) + '年'"
		xSql = xSql & "       + SubString(対象期間T, 6, 2) + '月'"
		xSql = xSql & "       + SubString(対象期間T, 9, 2) + '日'"
	End If
	xSql = xSql & "  FROM ("
	'             ▽▽▽▽ WK_TBL - ここから ▽▽▽▽
	xSql = xSql & "SELECT IsNull(WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD      , WK_時間帯.企業CD      ) AS 企業CD"
	xSql = xSql & "     , IsNull(WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.店舗CD      , WK_時間帯.店舗CD      ) AS 店舗CD"
	xSql = xSql & "     , IsNull(WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.天候        , WK_時間帯.天候        ) AS 天候"
	xSql = xSql & "     , IsNull(WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.行番号      , WK_時間帯.行番号      ) AS 行番号"
	xSql = xSql & "     , IsNull(WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.累計表示区分, WK_時間帯.累計表示区分) AS 累計表示区分"
	xSql = xSql & "     , WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "     , WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.金額 AS ﾒﾆｭｰｸﾞﾙｰﾌﾟ別金額"
	xSql = xSql & "     , WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.累計金額 AS ﾒﾆｭｰｸﾞﾙｰﾌﾟ別累計"
	xSql = xSql & "     , WK_時間帯.時間帯出力順"
	xSql = xSql & "     , WK_時間帯.時間帯名称"
	xSql = xSql & "     , WK_時間帯.売上 AS 時間帯売上"
	xSql = xSql & "     , WK_時間帯.客数 AS 時間帯客数"
	xSql = xSql & "     , WK_時間帯.累計売上 AS 時間帯売上累計"
	xSql = xSql & "     , WK_時間帯.累計客数 AS 時間帯客数累計"
	xSql = xSql & "     , IsNull(WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.対象期間F   , WK_時間帯.対象期間F   ) AS 対象期間F"
	xSql = xSql & "     , IsNull(WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.対象期間T   , WK_時間帯.対象期間T   ) AS 対象期間T"
	xSql = xSql & "  FROM ("
	'                      ↓ WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ - ﾒﾆｭｰｸﾞﾙｰﾌﾟCD順に行番号を付与したデータ ↓
	xSql = xSql & "        SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , ROW_NUMBER() OVER (PARTITION BY 企業CD, 店舗CD ORDER BY ﾒﾆｭｰｸﾞﾙｰﾌﾟCD) AS 行番号"
	xSql = xSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "             , 累計表示区分"
	xSql = xSql & "             , 天候"
	xSql = xSql & "             , 金額"
	xSql = xSql & "             , 累計金額"
	xSql = xSql & "             , 対象期間F"
	xSql = xSql & "             , 対象期間T"
	xSql = xSql & "          FROM ("
	'                              ↓ ﾒﾆｭｰｸﾞﾙｰﾌﾟ別の明細 ↓
	xSql = xSql & "                SELECT WK_KEY.企業CD"
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "                     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , SUM(金額) AS 金額"
	xSql = xSql & "                     , CASE WHEN WK_KEY.累計表示区分 = 1"
	xSql = xSql & "                            THEN SUM(合計金額)"
	xSql = xSql & "                            ELSE NULL"
	xSql = xSql & "                        END AS 累計金額"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	xSql = xSql & "                  FROM (" & xSqlCommon & ") WK_KEY"
	xSql = xSql & "                  LEFT JOIN"
	xSql = xSql & "                       WA_FCﾒﾆｭｰ部門売上"
	xSql = xSql & "                    ON WK_KEY.SESSIONID = WA_FCﾒﾆｭｰ部門売上.SESSIONID"
	xSql = xSql & "                   AND WK_KEY.作成日時  = WA_FCﾒﾆｭｰ部門売上.作成日時"
	xSql = xSql & "                   AND WK_KEY.企業CD    = WA_FCﾒﾆｭｰ部門売上.企業CD"
	xSql = xSql & "                   AND WK_KEY.店舗CD    = WA_FCﾒﾆｭｰ部門売上.店舗CD"
	xSql = xSql & "                 WHERE WK_KEY.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "                   AND WK_KEY.作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       WK_KEY.企業CD"
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "                     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	xSql = xSql & "                HAVING (   SUM(金額) <> 0"
	xSql = xSql & "                        OR CASE WHEN WK_KEY.累計表示区分 = 1"
	xSql = xSql & "                                THEN SUM(合計金額)"
	xSql = xSql & "                                ELSE 0"
	xSql = xSql & "                            END <> 0"
	xSql = xSql & "                       )"
	'                              ↓ ﾒﾆｭｰｸﾞﾙｰﾌﾟの合計 ↓
	xSql = xSql & "                 UNION "
	xSql = xSql & "                SELECT WK_KEY.企業CD"
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , 99999"
	xSql = xSql & "                     , '合　計'"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , IsNull(SUM(金額), 0) AS 金額"
	xSql = xSql & "                     , CASE WHEN WK_KEY.累計表示区分 = 1"
	xSql = xSql & "                            THEN IsNull(SUM(合計金額), 0)"
	xSql = xSql & "                            ELSE 0"
	xSql = xSql & "                        END AS 累計金額"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	xSql = xSql & "                  FROM (" & xSqlCommon & ") WK_KEY"
	xSql = xSql & "                  LEFT JOIN"
	xSql = xSql & "                       WA_FCﾒﾆｭｰ部門売上"
	xSql = xSql & "                    ON WK_KEY.SESSIONID = WA_FCﾒﾆｭｰ部門売上.SESSIONID"
	xSql = xSql & "                   AND WK_KEY.作成日時  = WA_FCﾒﾆｭｰ部門売上.作成日時"
	xSql = xSql & "                   AND WK_KEY.企業CD    = WA_FCﾒﾆｭｰ部門売上.企業CD"
	xSql = xSql & "                   AND WK_KEY.店舗CD    = WA_FCﾒﾆｭｰ部門売上.店舗CD"
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       WK_KEY.企業CD"
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	xSql = xSql & "               ) WA_FCﾒﾆｭｰ部門売上"
	xSql = xSql & "       ) WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ"
	xSql = xSql & "  FULL JOIN"
	xSql = xSql & "       ("
	'                      ↓ WK_時間帯 - 時間帯出力順に行番号を付与したデータ ↓
	xSql = xSql & "        SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , ROW_NUMBER() OVER (PARTITION BY 企業CD, 店舗CD ORDER BY 時間帯出力順) AS 行番号"
	xSql = xSql & "             , 時間帯出力順"
	xSql = xSql & "             , 時間帯名称"
	xSql = xSql & "             , 累計表示区分"
	xSql = xSql & "             , 天候"
	xSql = xSql & "             , 売上"
	xSql = xSql & "             , 客数"
	xSql = xSql & "             , 累計売上"
	xSql = xSql & "             , 累計客数"
	xSql = xSql & "             , 対象期間F"
	xSql = xSql & "             , 対象期間T"
	xSql = xSql & "          FROM ("
	'                              ↓ 時間帯別の明細 ↓
	xSql = xSql & "                SELECT WK_KEY.企業CD"'
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , 時間帯出力順"
	xSql = xSql & "                     , 時間帯名称"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , SUM(売上) AS 売上"
	xSql = xSql & "                     , SUM(客数) AS 客数"
	xSql = xSql & "                     , CASE WHEN WK_KEY.累計表示区分 = 1"
	xSql = xSql & "                            THEN SUM(累計売上)"
	xSql = xSql & "                            ELSE NULL"
	xSql = xSql & "                        END AS 累計売上"
	xSql = xSql & "                     , CASE WHEN WK_KEY.累計表示区分 = 1"
	xSql = xSql & "                            THEN SUM(累計客数)"
	xSql = xSql & "                            ELSE NULL"
	xSql = xSql & "                        END AS 累計客数"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	xSql = xSql & "                  FROM (" & xSqlCommon & ") WK_KEY"
	xSql = xSql & "                  LEFT JOIN"
	xSql = xSql & "                       WA_FC時間別売上"
	xSql = xSql & "                    ON WK_KEY.SESSIONID = WA_FC時間別売上.SESSIONID"
	xSql = xSql & "                   AND WK_KEY.作成日時  = WA_FC時間別売上.作成日時"
	xSql = xSql & "                   AND WK_KEY.企業CD    = WA_FC時間別売上.企業CD"
	xSql = xSql & "                   AND WK_KEY.店舗CD    = WA_FC時間別売上.店舗CD"
	xSql = xSql & "                 WHERE WK_KEY.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "                   AND WK_KEY.作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & "                   AND 時間帯出力順 <> 0"
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       WK_KEY.企業CD"
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , 時間帯出力順"
	xSql = xSql & "                     , 時間帯名称"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	'                              ↓ 時間帯別の合計 ↓
	xSql = xSql & "                 UNION "
	xSql = xSql & "                SELECT WK_KEY.企業CD"
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , 999"
	xSql = xSql & "                     , '合　計'"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , IsNull(SUM(売上), 0) AS 売上"
	xSql = xSql & "                     , IsNull(SUM(客数), 0) AS 客数"
	xSql = xSql & "                     , CASE WHEN WK_KEY.累計表示区分 = 1"
	xSql = xSql & "                            THEN IsNull(SUM(累計売上), 0)"
	xSql = xSql & "                            ELSE 0"
	xSql = xSql & "                        END AS 累計売上"
	xSql = xSql & "                     , CASE WHEN WK_KEY.累計表示区分 = 1"
	xSql = xSql & "                            THEN IsNull(SUM(累計客数), 0)"
	xSql = xSql & "                            ELSE 0"
	xSql = xSql & "                        END AS 累計客数"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	xSql = xSql & "                  FROM (" & xSqlCommon & ") WK_KEY"
	xSql = xSql & "                  LEFT JOIN"
	xSql = xSql & "                       WA_FC時間別売上"
	xSql = xSql & "                    ON WK_KEY.SESSIONID = WA_FC時間別売上.SESSIONID"
	xSql = xSql & "                   AND WK_KEY.作成日時  = WA_FC時間別売上.作成日時"
	xSql = xSql & "                   AND WK_KEY.企業CD    = WA_FC時間別売上.企業CD"
	xSql = xSql & "                   AND WK_KEY.店舗CD    = WA_FC時間別売上.店舗CD"
	xSql = xSql & "                 WHERE 時間帯出力順 <> 0"
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       WK_KEY.企業CD"
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	xSql = xSql & "               ) WA_FC時間別売上"
	xSql = xSql & "       ) WK_時間帯"
	xSql = xSql & "    ON WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD = WK_時間帯.企業CD"
	xSql = xSql & "   AND WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.店舗CD = WK_時間帯.店舗CD"
	xSql = xSql & "   AND WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.行番号 = WK_時間帯.行番号"
	xSql = xSql & "       ) WK_TBL"
	'             △△△△ WK_TBL - ここまで △△△△
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afInsertSvaWk(crw.asp):" & "【SQL】" & xSql, "Error", "gar020")
		Exit Function
	End If

	'ﾒﾆｭｰ部門/時間別のデータ
	xSql = ""
	xSql = xSql & "INSERT INTO SVA_営業報告"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 天候"
	xSql = xSql & "     , 段落番号"
	xSql = xSql & "     , 行番号"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ別金額"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ別累計"
	xSql = xSql & "     , 時間帯出力順"
	xSql = xSql & "     , 時間帯名称"
	xSql = xSql & "     , 時間帯客数"
	xSql = xSql & "     , 時間帯売上"
	xSql = xSql & "     , 時間帯客単価"
	xSql = xSql & "     , 時間帯客数累計"
	xSql = xSql & "     , 時間帯売上累計"
	xSql = xSql & "     , 時間帯客単価累計"
	xSql = xSql & "     , ﾒﾆｭｰ部門CD"
	xSql = xSql & "     , ﾒﾆｭｰ部門名称"
	xSql = xSql & "     , ﾒﾆｭｰ部門別金額"
	xSql = xSql & "     , ﾒﾆｭｰ部門別累計"
	xSql = xSql & "     , 時間出力順"
	xSql = xSql & "     , 時間名称"
	xSql = xSql & "     , 時間客数"
	xSql = xSql & "     , 時間売上"
	xSql = xSql & "     , 時間客単価"
	xSql = xSql & "     , 時間客数累計"
	xSql = xSql & "     , 時間売上累計"
	xSql = xSql & "     , 時間客単価累計"
	xSql = xSql & "     , 累計表示区分"
	xSql = xSql & "     , 対象日 ) "
	xSql = xSql & "SELECT '" & Session.SessionID & "' AS SESSIONID"
	xSql = xSql & "     , '" & apstrSysDate & "' AS 作成日時"
	xSql = xSql & "     , WK_TBL.企業CD"
	xSql = xSql & "     , WK_TBL.店舗CD"
	xSql = xSql & "     , WK_TBL.天候"
	xSql = xSql & "     , 2"
	xSql = xSql & "     , WK_TBL.行番号"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , WK_TBL.ﾒﾆｭｰ部門CD"
	xSql = xSql & "     , WK_TBL.ﾒﾆｭｰ部門名称"
	xSql = xSql & "     , WK_TBL.ﾒﾆｭｰ部門別金額"
	xSql = xSql & "     , WK_TBL.ﾒﾆｭｰ部門別累計"
	xSql = xSql & "     , WK_TBL.時間出力順"
	xSql = xSql & "     , WK_TBL.時間名称"
	xSql = xSql & "     , WK_TBL.時間客数"
	xSql = xSql & "     , WK_TBL.時間売上"
	xSql = xSql & "     , CASE WHEN (WK_TBL.時間出力順 <> 999)"
	xSql = xSql & "            THEN CASE WHEN WK_TBL.時間客数 <> 0"
	xSql = xSql & "                      THEN WK_TBL.時間売上 / WK_TBL.時間客数"
	xSql = xSql & "                      ELSE 0"
	xSql = xSql & "                  END "
	xSql = xSql & "            ELSE NULL"
	xSql = xSql & "        END AS 時間客単価"
	xSql = xSql & "     , WK_TBL.時間客数累計"
	xSql = xSql & "     , WK_TBL.時間売上累計"
	xSql = xSql & "     , CASE WHEN (WK_TBL.累計表示区分 = 1) AND (WK_TBL.時間出力順 <> 999)"
	xSql = xSql & "            THEN CASE WHEN WK_TBL.時間客数累計 <> 0"
	xSql = xSql & "                      THEN WK_TBL.時間売上累計 / WK_TBL.時間客数累計"
	xSql = xSql & "                      ELSE 0"
	xSql = xSql & "                  END "
	xSql = xSql & "            ELSE NULL"
	xSql = xSql & "        END AS 時間客単価累計"
	xSql = xSql & "     , WK_TBL.累計表示区分"
	If apintReqJyoken = 3 Then
		'年月日指定の場合、対象日FromとToが同じ場合天候を表示する
		xSql = xSql & "     , '" & apstrReqHeader & "'"
		xSql = xSql & "       + CASE WK_TBL.天候"
		xSql = xSql & "              WHEN 1 THEN '  天候：晴'"
		xSql = xSql & "              WHEN 2 THEN '  天候：曇'"
		xSql = xSql & "              WHEN 3 THEN '  天候：雨'"
		xSql = xSql & "              WHEN 4 THEN '  天候：雪'"
		xSql = xSql & "              WHEN 5 THEN '  天候：その他'"
		xSql = xSql & "              ELSE ''"
		xSql = xSql & "          END "
	Else
		'年度、年月度指定の場合、対象日From～Toも表示する
		xSql = xSql & "     , '" & apstrReqHeader & "   '"
		xSql = xSql & "       + SubString(対象期間F, 1, 4) + '年'"
		xSql = xSql & "       + SubString(対象期間F, 6, 2) + '月'"
		xSql = xSql & "       + SubString(対象期間F, 9, 2) + '日 ～ '"
		xSql = xSql & "       + SubString(対象期間T, 1, 4) + '年'"
		xSql = xSql & "       + SubString(対象期間T, 6, 2) + '月'"
		xSql = xSql & "       + SubString(対象期間T, 9, 2) + '日'"
	End If
	xSql = xSql & "  FROM ("
	'             ▽▽▽▽ WK_TBL - ここから ▽▽▽▽
	xSql = xSql & "SELECT IsNull(WK_ﾒﾆｭｰ部門.企業CD      , WK_時間.企業CD      ) AS 企業CD"
	xSql = xSql & "     , IsNull(WK_ﾒﾆｭｰ部門.店舗CD      , WK_時間.店舗CD      ) AS 店舗CD"
	xSql = xSql & "     , IsNull(WK_ﾒﾆｭｰ部門.天候        , WK_時間.天候        ) AS 天候"
	xSql = xSql & "     , IsNull(WK_ﾒﾆｭｰ部門.行番号      , WK_時間.行番号      ) AS 行番号"
	xSql = xSql & "     , IsNull(WK_ﾒﾆｭｰ部門.累計表示区分, WK_時間.累計表示区分) AS 累計表示区分"
	xSql = xSql & "     , WK_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD"
	xSql = xSql & "     , WK_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称"
	xSql = xSql & "     , WK_ﾒﾆｭｰ部門.金額 AS ﾒﾆｭｰ部門別金額"
	xSql = xSql & "     , WK_ﾒﾆｭｰ部門.累計金額 AS ﾒﾆｭｰ部門別累計"
	xSql = xSql & "     , WK_時間.時間出力順"
	xSql = xSql & "     , WK_時間.時間名称"
	xSql = xSql & "     , WK_時間.売上 AS 時間売上"
	xSql = xSql & "     , WK_時間.客数 AS 時間客数"
	xSql = xSql & "     , WK_時間.累計売上 AS 時間売上累計"
	xSql = xSql & "     , WK_時間.累計客数 AS 時間客数累計"
	xSql = xSql & "     , IsNull(WK_ﾒﾆｭｰ部門.対象期間F   , WK_時間.対象期間F   ) AS 対象期間F"
	xSql = xSql & "     , IsNull(WK_ﾒﾆｭｰ部門.対象期間T   , WK_時間.対象期間T   ) AS 対象期間T"
	xSql = xSql & "  FROM ("
	'                      ↓ WK_ﾒﾆｭｰ部門 - ﾒﾆｭｰ部門CD順に行番号を付与したデータ ↓
	xSql = xSql & "        SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , ROW_NUMBER() OVER (PARTITION BY 企業CD, 店舗CD ORDER BY ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰ部門CD) AS 行番号"
	xSql = xSql & "             , ﾒﾆｭｰ部門CD"
	xSql = xSql & "             , ﾒﾆｭｰ部門名称"
	xSql = xSql & "             , 天候"
	xSql = xSql & "             , 累計表示区分"
	xSql = xSql & "             , 金額"
	xSql = xSql & "             , 累計金額"
	xSql = xSql & "             , 対象期間F"
	xSql = xSql & "             , 対象期間T"
	xSql = xSql & "          FROM ("
	'                              ↓ ﾒﾆｭｰ部門別の明細 ↓
	xSql = xSql & "                SELECT WK_KEY.企業CD"
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "                     , ﾒﾆｭｰ部門CD"
	xSql = xSql & "                     , ﾒﾆｭｰ部門名称"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , SUM(金額) AS 金額"
	xSql = xSql & "                     , CASE WHEN WK_KEY.累計表示区分 = 1"
	xSql = xSql & "                            THEN SUM(合計金額)"
	xSql = xSql & "                            ELSE NULL"
	xSql = xSql & "                        END AS 累計金額"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	xSql = xSql & "                  FROM (" & xSqlCommon & ") WK_KEY"
	xSql = xSql & "                  LEFT JOIN"
	xSql = xSql & "                       WA_FCﾒﾆｭｰ部門売上"
	xSql = xSql & "                    ON WK_KEY.SESSIONID = WA_FCﾒﾆｭｰ部門売上.SESSIONID"
	xSql = xSql & "                   AND WK_KEY.作成日時  = WA_FCﾒﾆｭｰ部門売上.作成日時"
	xSql = xSql & "                   AND WK_KEY.企業CD    = WA_FCﾒﾆｭｰ部門売上.企業CD"
	xSql = xSql & "                   AND WK_KEY.店舗CD    = WA_FCﾒﾆｭｰ部門売上.店舗CD"
	xSql = xSql & "                 WHERE WK_KEY.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "                   AND WK_KEY.作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       WK_KEY.企業CD"
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "                     , ﾒﾆｭｰ部門CD"
	xSql = xSql & "                     , ﾒﾆｭｰ部門名称"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	xSql = xSql & "                HAVING (   SUM(金額) <> 0"
	xSql = xSql & "                        OR CASE WHEN WK_KEY.累計表示区分 = 1"
	xSql = xSql & "                                THEN SUM(合計金額)"
	xSql = xSql & "                                ELSE 0"
	xSql = xSql & "                            END <> 0"
	xSql = xSql & "                       )"
	'                              ↓ ﾒﾆｭｰ部門の合計 ↓
	xSql = xSql & "                 UNION "
	xSql = xSql & "                SELECT WK_KEY.企業CD"
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , 99999"
	xSql = xSql & "                     , 99999"
	xSql = xSql & "                     , '合　計'"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , IsNull(SUM(金額), 0) AS 金額"
	xSql = xSql & "                     , CASE WHEN WK_KEY.累計表示区分 = 1"
	xSql = xSql & "                            THEN IsNull(SUM(合計金額), 0)"
	xSql = xSql & "                            ELSE 0"
	xSql = xSql & "                        END AS 累計金額"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	xSql = xSql & "                  FROM (" & xSqlCommon & ") WK_KEY"
	xSql = xSql & "                  LEFT JOIN"
	xSql = xSql & "                       WA_FCﾒﾆｭｰ部門売上"
	xSql = xSql & "                    ON WK_KEY.SESSIONID = WA_FCﾒﾆｭｰ部門売上.SESSIONID"
	xSql = xSql & "                   AND WK_KEY.作成日時  = WA_FCﾒﾆｭｰ部門売上.作成日時"
	xSql = xSql & "                   AND WK_KEY.企業CD    = WA_FCﾒﾆｭｰ部門売上.企業CD"
	xSql = xSql & "                   AND WK_KEY.店舗CD    = WA_FCﾒﾆｭｰ部門売上.店舗CD"
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       WK_KEY.企業CD"
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	xSql = xSql & "               ) WA_FCﾒﾆｭｰ部門売上"
	xSql = xSql & "       ) WK_ﾒﾆｭｰ部門"
	xSql = xSql & "  FULL JOIN"
	xSql = xSql & "       ("
	'                      ↓ WK_時間 - 時間出力順に行番号を付与したデータ ↓
	xSql = xSql & "        SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , ROW_NUMBER() OVER (PARTITION BY 企業CD, 店舗CD ORDER BY 時間出力順) AS 行番号"
	xSql = xSql & "             , 時間出力順"
	xSql = xSql & "             , 時間名称"
	xSql = xSql & "             , 累計表示区分"
	xSql = xSql & "             , 天候"
	xSql = xSql & "             , 売上"
	xSql = xSql & "             , 客数"
	xSql = xSql & "             , 累計売上"
	xSql = xSql & "             , 累計客数"
	xSql = xSql & "             , 対象期間F"
	xSql = xSql & "             , 対象期間T"
	xSql = xSql & "          FROM ("
	'                              ↓ 時間別の明細 ↓
	xSql = xSql & "                SELECT WK_KEY.企業CD"'
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , 時間出力順"
	xSql = xSql & "                     , 時間名称"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , SUM(売上) AS 売上"
	xSql = xSql & "                     , SUM(客数) AS 客数"
	xSql = xSql & "                     , CASE WHEN WK_KEY.累計表示区分 = 1"
	xSql = xSql & "                            THEN SUM(累計売上)"
	xSql = xSql & "                            ELSE NULL"
	xSql = xSql & "                        END AS 累計売上"
	xSql = xSql & "                     , CASE WHEN WK_KEY.累計表示区分 = 1"
	xSql = xSql & "                            THEN SUM(累計客数)"
	xSql = xSql & "                            ELSE NULL"
	xSql = xSql & "                        END AS 累計客数"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	xSql = xSql & "                  FROM (" & xSqlCommon & ") WK_KEY"
	xSql = xSql & "                  LEFT JOIN"
	xSql = xSql & "                       WA_FC時間別売上"
	xSql = xSql & "                    ON WK_KEY.SESSIONID = WA_FC時間別売上.SESSIONID"
	xSql = xSql & "                   AND WK_KEY.作成日時  = WA_FC時間別売上.作成日時"
	xSql = xSql & "                   AND WK_KEY.企業CD    = WA_FC時間別売上.企業CD"
	xSql = xSql & "                   AND WK_KEY.店舗CD    = WA_FC時間別売上.店舗CD"
	xSql = xSql & "                 WHERE WK_KEY.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "                   AND WK_KEY.作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & "                   AND 時間出力順 <> 0"
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       WK_KEY.企業CD"
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , 時間出力順"
	xSql = xSql & "                     , 時間名称"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	'                              ↓ 時間別の合計 ↓
	xSql = xSql & "                 UNION "
	xSql = xSql & "                SELECT WK_KEY.企業CD"
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , 999"
	xSql = xSql & "                     , '合　計'"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , IsNull(SUM(売上), 0) AS 売上"
	xSql = xSql & "                     , IsNull(SUM(客数), 0) AS 客数"
	xSql = xSql & "                     , CASE WHEN WK_KEY.累計表示区分 = 1"
	xSql = xSql & "                            THEN IsNull(SUM(累計売上), 0)"
	xSql = xSql & "                            ELSE 0"
	xSql = xSql & "                        END AS 累計売上"
	xSql = xSql & "                     , CASE WHEN WK_KEY.累計表示区分 = 1"
	xSql = xSql & "                            THEN IsNull(SUM(累計客数), 0)"
	xSql = xSql & "                            ELSE 0"
	xSql = xSql & "                        END AS 累計客数"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	xSql = xSql & "                  FROM (" & xSqlCommon & ") WK_KEY"
	xSql = xSql & "                  LEFT JOIN"
	xSql = xSql & "                       WA_FC時間別売上"
	xSql = xSql & "                    ON WK_KEY.SESSIONID = WA_FC時間別売上.SESSIONID"
	xSql = xSql & "                   AND WK_KEY.作成日時  = WA_FC時間別売上.作成日時"
	xSql = xSql & "                   AND WK_KEY.企業CD    = WA_FC時間別売上.企業CD"
	xSql = xSql & "                   AND WK_KEY.店舗CD    = WA_FC時間別売上.店舗CD"
	xSql = xSql & "                 WHERE 時間出力順 <> 0"
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       WK_KEY.企業CD"
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	xSql = xSql & "               ) WA_FC時間別売上"
	xSql = xSql & "       ) WK_時間"
	xSql = xSql & "    ON WK_ﾒﾆｭｰ部門.企業CD = WK_時間.企業CD"
	xSql = xSql & "   AND WK_ﾒﾆｭｰ部門.店舗CD = WK_時間.店舗CD"
	xSql = xSql & "   AND WK_ﾒﾆｭｰ部門.行番号 = WK_時間.行番号"
	xSql = xSql & "       ) WK_TBL"
	'             △△△△ WK_TBL - ここまで △△△△
	objconn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afInsertSvaWk(crw.asp):" & "【SQL】" & xSql, "Error", "gar020")
		Exit Function
	End If
	
	
	'正常終了
	afInsertSvaWk = True
End Function
%>


<%
Function afUpdateWorkDataDisplayName()
'************************************************************************
'*  関数名		: afUpdateWorkDataDisplayName() 
'*  版数		: 001
'*  機能概要	: ワークデータの表示企業/店舗名を更新
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2010/02/10 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xSqlCommon
	Dim xSql
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM

On Error Resume Next
	
	afUpdateWorkDataDisplayName = False
	
	'帳票表示設定を取得
	If Not cfGetRptDispConf(aplngKigyoCd, Session("wk_BrcCd"), Session("wk_ComType"), "SVA_営業報告", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afUpdateWorkDataDisplayName(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gar020")
		apintErrCd = 99
		Exit Function
	End If
	
	xSql = ""
	xSql = xSql & "UPDATE SVA_営業報告"
	xSql = xSql & "   SET 企業CDL   = IsNull(" & xstrItemKigyoCD_L & ", 0)"
	xSql = xSql & "     , 企業名称L = " & xstrItemKigyoNM_L
	xSql = xSql & "     , 店舗名称  = " & xstrItemTenpoNM
	xSql = xSql & "     , 企業名称R = " & xstrItemKigyoDisp_R
	xSql = xSql & "  FROM SVA_営業報告"
	xSql = xSql & xstrJoinSql
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afUpdateWorkDataDisplayName(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar020")
		apintErrCd = 99
		Exit Function
	End If
	
	'正常終了
	afUpdateWorkDataDisplayName = True
End Function
%>

<%
Function afGetWeekDay(apstrDate)
'************************************************************************
'*  関数名　　: Function afGetWeekDay(apstrDate) 
'*  版数　　　: 001
'*  機能概要　: 曜日取得
'*  引数　　　: apstrDate : 日付
'*  戻り値　　: 曜日名
'*  備考　　　:
'*  更新履歴　: 2001/08/02 Ver 001 版数を001とする  by 田中
'************************************************************************
	Select Case WeekDay(apstrDate)
	Case 1
		afGetWeekDay = "(日)"
	Case 2
		afGetWeekDay = "(月)"
	Case 3
		afGetWeekDay = "(火)"
	Case 4
		afGetWeekDay = "(水)"
	Case 5
		afGetWeekDay = "(木)"
	Case 6
		afGetWeekDay = "(金)"
	Case 7
		afGetWeekDay = "(土)"
	End Select
End Function
%>



<%
Function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 002
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　:
'*  更新履歴　: 2004/05/21 Ver 001 版数を001とする  by 山村
'*			  : 2010/02/10 Ver 002 SVF化 by 鈴木
'************************************************************************
	Dim xSql
	Dim xobjSvf		'帳票エンジン

On Error Resume Next
	
	afOpenRpt = False
	
	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "     , Right('00000000' + Convert(Varchar, 企業CD), 9) + Right('0000' + Convert(Varchar, 店舗CD), 5) AS 改ページキー"
	xSql = xSql & "  FROM SVA_営業報告"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       CASE WHEN 企業CD = " & aplngKigyoCd & " THEN 0 ELSE 企業CD END"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 段落番号"
	xSql = xSql & "     , 行番号"
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, True)
		Case SQL_NG
			'SQLエラー
			apintError = 99
			Call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar020")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			apintError = 1
			Exit Function
	End Select
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gar020.xml"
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
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview(2);")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	
	afOpenRpt = True
End Function
%>


<%
Sub asErrorHTML(pErrCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML(pErrCd) 
'*  版数　　　: 001
'*  機能概要　: エラー時のHTML文作成
'*  引数　　　: pErrCd :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/05/18 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xMsg  'エラーメッセージ

	If CInt(pErrCd) <> 99 Then
		'操作監視履歴(検索終了)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False, apstrSysDate)
		End If
	End If
	
	'エラー分別
	Select Case pErrCd
		Case 0
			xMsg = "検索データはありませんでした"
		Case 1
			xMsg = "売上基本マスタがありませんでした"
		Case Else
			xMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
	End Select

'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
'☆☆☆　Satus表示　☆☆☆☆
	
%>
<body onload="ajPrevOn();">
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<tr align="center">
	<td nowrap align="center"><font color="red"><b><% = xMsg %></b></font></td>
</tr>
</table>
</body>
</html>
<%
End Sub
%>

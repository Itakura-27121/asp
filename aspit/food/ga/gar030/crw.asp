<%@ Language=VBScript %>
<%option explicit%>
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
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名	: crw.asp
'*  版数		: 003
'*  機能概要	: レポートのプレビュー画面を作成
'*  備考		:
'*  更新履歴	: 2004/05/24 Ver 001 版数を001とする  by 山村
'*				: 2008/05/12 Ver 002 ChartFX6.2対応 by 安倍
'*				: 2010/03/11 Ver 003 SVF化、ｼﾞｰ/ｻﾞｰ/SVR機能対応 by 鈴木
'*	            : 2015/06/05 Ver 004 平均客数算出方法変更 by 田中
'************************************************************************
	'■ 変数宣言
	Dim apintErrCd				'エラーコード
	Dim apstrSysDate			'ｼｽﾃﾑ日付
	Dim aplngKigyoCd			'ﾛｸﾞｵﾝ企業CD
	Dim apblnFlgSummary			'総合計表示フラグ(店舗絞込み時は非表示)
	Dim apblnFlgUriKihonDiff	'売上基本マスタの相違フラグ(True:相違あり False:相違なし)
	Dim apintPrevFlg			'出力フラグ(0:グラフ(金額/数量) 1:プレビュー 2:グラフ(構成比))
	'前画面入力値
	Dim apintReqJikan			'表示時間(1:来店時間 2:精算時間)
	Dim apintReqJyoken			'引継検索条件(1:年度 2:月度 3:日)
	Dim apintReqSort			'出力順(1:客数順 2:金額順 3:時間順)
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
	Dim apblnReqTenpoNoselect	'店舗選択無しﾌﾗｸﾞ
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
	Dim apstrLoopKigyoNm		'企業名称
	Dim aparrLoopOutSort(47)	'時間表示順位
	Dim apintLoopBunseki		'分析時間単位
	Dim apstrLoopDateFrom		'明細対象期間FROM(日付)
	Dim apstrLoopDateTo			'明細対象期間TO(日付)

	'時間帯マスタ(比較用)
	Dim apWkJikanTai()
	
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
	parent.fraCommand.imgGraph2.disabled=false;
	parent.fraCommand.imgGraph2.src="../images/graph2.gif";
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
	aplngKigyoCd = Session("wk_ComCD")
	apstrSysDate = cfSetDatetime()
	apblnFlgSummary      = False
	apblnFlgUriKihonDiff = False
	
	'----------------------------------------------
	'　前画面からの引継値を取得
	'----------------------------------------------
	apintPrevFlg   = CInt(Request("hidPrevFlg"))	'出力フラグ(0:グラフ(金額/数量) 1:プレビュー 2:グラフ(構成比))
	apintReqJikan  = CInt(Request("hidJikan"))		'表示時間(1:来店時間 2:清算時間)
	apintReqJyoken = CInt(Request("hidJyoken"))		'引継検索条件(1:年度 2:月度 3:日)
	apintReqSort   = CInt(Request("hidSort"))		'出力順(1:客数順 2:金額順 3:時間順)
	apstrReqFromY  = Request("TaisyoFrom_Year")		'対象年FROM
	apstrReqFromM  = Request("TaisyoFrom_Month")	'対象月FROM
	apstrReqFromD  = Request("TaisyoFrom_Day")		'対象日FROM
	apstrReqToY    = Request("TaisyoTo_Year")		'対象年TO
	apstrReqToM    = Request("TaisyoTo_Month")		'対象月TO
	apstrReqToD    = Request("TaisyoTo_Day")		'対象日TO
	apstrReqSelKigyo    = Replace(CStr(Request("selKigyoList")), " ", "")	'選択企業CD
	apstrReqSelTenpoCSV = Replace(CStr(Request("selTenpoList")), " ", "")	'選択店舗CD
	'店舗選択無しの場合、全店舗分のCSV文字列を取得する
	If InStr(apstrReqSelTenpoCSV, "NOSELECT") <> 0 Then
		apblnReqTenpoNoselect = True
		If Not cfGetTenpoCSV(aplngKigyoCd, Session("LogonId"), 0, Right(Session("PROCID"),1), apstrReqSelTenpoCSV, True, True, "", True) Then
			Call csOutputLogTxt(err.number, "asMain(crw.asp):店舗CSV取得ｴﾗｰ", "Error", "gar030")
			apintErrCd = 99
			Call asErrorHTML()
			Exit Sub
		End If
		'店舗が複数の場合、合計表示ﾌﾗｸﾞを立てる
		apblnFlgSummary = (InStr(apstrReqSelTenpoCSV, ",") <> 0)
	Else
		apblnReqTenpoNoselect = False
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
	If Not cfConnectDatabase() Then
		Call csOutputLogTxt(err.number, "asMain(crw.asp):DB接続ｴﾗｰ(" & err.Description & ")", "Error", "gar030")
		apintErrCd = 99
		Call asErrorHTML()
		Exit Sub
	End If
	'操作監視履歴(検索開始)
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, apstrSysDate)
	End If
	
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	
	'----------------------------------------------
	'　表示対象企業データ取得
	'----------------------------------------------
	If Not afGetDispKigyoInfo() Then
		Call asErrorHTML()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	
	'----------------------------------------------
	'　企業・業態毎ループでワーク登録処理実行
	'----------------------------------------------
	Dim xPrevBunseki		'前処理の分析時間単位
	Dim xPrevOutSort(47,0)	'前処理の出力順(0～47)
	Dim xstrPrevDateFrom	'前処理の対象日付FROM
	Dim xstrPrevDateTo		'前処理の対象日付TO
	'▽▽▽▽▽ 企業/業態分ループ - ここから ▽▽▽▽▽
	For xIdx = 0 To UBound(aparrKigyoGyotaiTbl, 2)
		
		'前処理のデータを格納
		If xIdx <> 0 Then
			xPrevBunseki = apintLoopBunseki
			For xCol = 0 To 47
				xPrevOutSort(xCol, 0) = aparrLoopOutSort(xCol)
			Next
			xstrPrevDateFrom = apstrLoopDateFrom
			xstrPrevDateTo   = apstrLoopDateTo
		End If
		
		
		'処理用変数に値を格納
		apstrLoopKigyoCd    = Trim(CStr(aparrKigyoGyotaiTbl(0, xIdx)))
		apstrLoopGyotaiCd   = Trim(CStr(aparrKigyoGyotaiTbl(1, xIdx)))
		apstrLoopTenpoCdCSV = Trim(CStr(aparrKigyoGyotaiTbl(2, xIdx)))
		apintLoopKessanD    = CInt(Trim(CStr(aparrKigyoGyotaiTbl(3, xIdx))))
		apintLoopKessanM    = CInt(Trim(CStr(aparrKigyoGyotaiTbl(4, xIdx))))
		apintLoopFlgGetudo  = CInt(Trim(CStr(aparrKigyoGyotaiTbl(5, xIdx))))
		apintLoopFlgNendo   = CInt(Trim(CStr(aparrKigyoGyotaiTbl(6, xIdx))))
		apstrLoopKigyoNm    = Trim(CStr(aparrKigyoGyotaiTbl(7, xIdx)))
		For xCol = 0 To 47
			aparrLoopOutSort(xCol) = aparrKigyoGyotaiTbl(xCol + 8, xIdx)
		next
		apintLoopBunseki    = CInt(Trim(CStr(aparrKigyoGyotaiTbl(56, xIdx))))
		
		
		'初回時と企業CDブレイク時、日付を取得(apstrLoopDateFrom、apstrLoopDateTo)
		If xIdx = 0 Then
			Call asGetHiduke()
		Else
			If aparrKigyoGyotaiTbl(0, (xIdx - 1)) <> apstrLoopKigyoCd Then
				Call asGetHiduke()
			End If
		End If
		
		'合計出力、売上基本マスタ相違判断
		If (xIdx <> 0) And ((apblnFlgUriKihonDiff = False) Or (apblnFlgSummary = True)) Then
			'出力順が異なるかチェック
			For xCol = 0 To 47
				If CInt(aparrLoopOutSort(xCol)) <> CInt(xPrevOutSort(xCol, 0)) Then
					apblnFlgSummary      = False
					apblnFlgUriKihonDiff = True
					Exit For
				End If
			Next
			'分析時間単位が異なるかチェック
			If CInt(xPrevBunseki) <> apintLoopBunseki Then
				apblnFlgSummary      = False
				apblnFlgUriKihonDiff = True
			End If
			'対象期間が異なるかチェック
			If (xstrPrevDateFrom <> apstrLoopDateFrom) Or (xstrPrevDateTo <> apstrLoopDateTo) Then
				apblnFlgSummary      = False
				apblnFlgUriKihonDiff = True
			End If
		End If
		
'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
		
		'WKデータ作成
		If apintPrevFlg = 1 Then
			'レポート
			If Not afInsertWorkDataReport() Then	
				Call asErrorHTML()
				Call cfCloseDatabase
				Exit Sub
			End If
		Else
			'グラフ
			
			If apblnFlgUriKihonDiff Then
				'基本マスタ関連に相違あり
				apintErrCd = 2
				Call asErrorHTML()
				Call cfCloseDatabase
				Exit Sub
			End If
			
			If xIdx = UBound(aparrKigyoGyotaiTbl, 2) Then
				'最終ループ時、ワークデータ登録処理実行
				If Not afInsertWorkDataGrafh() Then
					Call asErrorHTML()
					Call cfCloseDatabase
					Exit Sub
				End If
			End If
			
		End If
			
'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	Next
	'△△△△△ 企業/業態分ループ - ここまで △△△△△
	
	
	'----------------------------------------------
	'　表示企業名称の設定(レポート出力時のみ)
	'----------------------------------------------
	If apintPrevFlg = 1 Then
		If Not afUpdateWorkDataDisplayName() Then
			Call asErrorHTML()
			Call cfCloseDatabase
			Exit Sub
		End If
	End If
	
	
	'----------------------------------------------
	'　合計レコードの登録(レポート出力時のみ)
	'----------------------------------------------
	If apblnFlgSummary And apintPrevFlg = 1 Then
		If Not afInsertWorkDataTotal() Then
			Call asErrorHTML()
			Call cfCloseDatabase
			Exit Sub
		End If
	End If
	
	
	'----------------------------------------------
	'　帳票表示処理実行
	'----------------------------------------------
	If apintPrevFlg = 1 Then
		'レポート表示処理
		If Not afOpenRpt() Then
			Call asErrorHTML()
			Call cfCloseDatabase
			Exit Sub
		End If
	Else
		'グラフ表示処理
		If Not afOpenGrf() Then
			Call asErrorHTML()
			Call cfCloseDatabase
			Exit Sub
		End If
	End If
	
	'DB接続解除
	Call cfCloseDatabase
	
End Sub
%>


<%
Function afGetDispKigyoInfo()
'************************************************************************
'*  関数名		: Function afGetKigyoInfo() 
'*  版数		: 001
'*  機能概要	: 表示対象企業情報配列の取得
'*  引数		: 無し
'*  戻り値		: True:成功、False:失敗
'*  備考		:
'*				: 2010/03/11 Ver 001 新規作成 by 鈴木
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
			xSql = xSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & apstrReqSelTenpoCSV & ")"
	End Select
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_企業.企業CD"
	xSql = xSql & "     , M_店舗.業態CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)	
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetDispKigyoInfo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar030")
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
				aparrKigyoGyotaiTbl(xJdx, 0) = Trim(CStr(xarrTempTbl(xJdx, 0)))
			Next
			apintKigyoGyotaiCnt = 1
		Else
			'２回目以降、企業/業態ブレイクを監視
			If (Trim(CStr(xarrTempTbl(0, xIdx - 1))) <> Trim(CStr(xarrTempTbl(0, xIdx)))) _
					Or (Trim(CStr(xarrTempTbl(1, xIdx - 1))) <> Trim(CStr(xarrTempTbl(1, xIdx)))) Then
				'企業か業態のブレイク時、新たな配列を確保
				Redim Preserve aparrKigyoGyotaiTbl(57, apintKigyoGyotaiCnt)
				For xJdx = 0 To 57
					aparrKigyoGyotaiTbl(xJdx, apintKigyoGyotaiCnt) = Trim(CStr(xarrTempTbl(xJdx, xIdx)))
				Next
				apintKigyoGyotaiCnt = apintKigyoGyotaiCnt + 1
			Else
				'同一企業かつ業態の場合、店舗CDを追加
				aparrKigyoGyotaiTbl(2, (apintKigyoGyotaiCnt - 1)) = aparrKigyoGyotaiTbl(2, (apintKigyoGyotaiCnt - 1)) & "," & Trim(CStr(xarrTempTbl(2, xIdx)))
			End If
		End If
	Next
	
	'正常終了
	afGetDispKigyoInfo = True
End Function
%>


<%
Sub asGetHiduke()
'************************************************************************
'*  関数名		: Sub asGetHiduke() 
'*  版数		: 001
'*  機能概要	: 対象日付・累積日付を取得
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*				: 2010/03/11 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xDateF_F		'明細対象期間FROM(日付)
	Dim xDateF_T		'明細対象期間FROM_To(日付)
	Dim xDateT_F		'明細対象期間TO_From(日付)
	Dim xDateT_T		'明細対象期間TO(日付)

On Error Resume Next
	
	'◇ 対象期間を設定する ◇
	Select Case apintReqJyoken
		Case 1	'年度指定
			Call csChangeNendo(apstrReqDateFrom, apintLoopKessanM, apintLoopKessanD, apintLoopFlgNendo, apintLoopFlgGetudo, xDateF_F, xDateF_T)
			Call csChangeNendo(apstrReqDateTo, apintLoopKessanM, apintLoopKessanD, apintLoopFlgNendo, apintLoopFlgGetudo, xDateT_F, xDateT_T)
		Case 2	'年月度指定
			Call csGetGetudoDate(apstrReqDateFrom, apintLoopKessanD, apintLoopFlgGetudo, xDateF_F, xDateF_T)
			Call csGetGetudoDate(apstrReqDateTo, apintLoopKessanD, apintLoopFlgGetudo, xDateT_F, xDateT_T)
		Case 3	'年月日指定
			xDateF_F = apstrReqDateFrom
			xDateT_T = apstrReqDateTo
	End Select
	
	'取得年月日をセット
	apstrLoopDateFrom = xDateF_F
	apstrLoopDateTo   = xDateT_T
	
End Sub
%>


<%
Function afInsertWorkDataReport()
'************************************************************************
'*  関数名		: Sub afInsertWorkDataReport() 
'*  版数		: 002
'*  機能概要	: SQL文作成
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2004/05/20 Ver 001 版数を001とする  by 山村
'*				: 2010/03/11 Ver 002 SVF化 by 鈴木
'*	            : 2015/06/05 Ver 003 平均客数算出方法変更 by 田中
'************************************************************************
	Dim xIdx
	Dim xRow
	Dim xSql
	Dim xarrTempTbl()
	Dim xintTempCnt
	Dim xarrJissekiTbl()
	Dim xarrJikantaiTbl()
	Dim xintDataCnt
	Dim	xintJikanSort		'時間出力順
	Dim xintJikantaiSort	'時間帯出力順
	Dim xstrJikantaiNm		'時間帯名称
	Dim xstrJissekiTblNm	'時間別売上ﾃｰﾌﾞﾙ名
	Dim xstrKeihiTblNm		'時間別人件費ﾃｰﾌﾞﾙ名
	Dim xstrDateItemNm		'検索日付ﾌｨｰﾙﾄﾞ

On Error Resume Next
	
	afInsertWorkDataReport = False
	
	'使用するファイル名・フィールド名・対象日付・累計日付を取得
	Select Case apintReqJyoken
		Case 1	'年指定の場合
			xstrJissekiTblNm = "A_月別時間売上F"
			xstrKeihiTblNm   = "B_月別時間別人件費"
			xstrDateItemNm   = "売上年度"
		Case 2	'月指定の場合
			xstrJissekiTblNm = "A_月別時間売上F"
			xstrKeihiTblNm   = "B_月別時間別人件費"
			xstrDateItemNm   = "売上年月"
		Case 3	'日指定の場合
			xstrJissekiTblNm = "A_日別時間売上F"
			xstrKeihiTblNm   = "B_日別時間別人件費"
			xstrDateItemNm   = "売上日"
	End Select
	
    '実績データ取得
    xSql = ""
	xSql = xSql & "SELECT TBL_時間.企業CD"
	xSql = xSql & "     , '" & apstrLoopKigyoNm & "'" 
	xSql = xSql & "     , TBL_時間.店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
    If (apintReqJyoken = 3) And (apstrReqDateFrom = apstrReqDateTo) Then
		'日指定 & 対象日付FROM～対象日付TOが同じ場合、売上ファイルより天候を抽出
		xSql = xSql & "     , TBL_天候.天候"
 	Else
		xSql = xSql & "     , 0 AS 天候"
	End If
	'日計を抽出
	xSql = xSql & "     , TBL_時間.時間"
	xSql = xSql & "     , TBL_時間.分"
	If apintReqJikan = 1 Then
		xSql = xSql & "     , TBL_時間.O組数"
		xSql = xSql & "     , TBL_時間.O客数"
		xSql = xSql & "     , TBL_時間.O金額"
	Else
		xSql = xSql & "     , TBL_時間.S組数"
		xSql = xSql & "     , TBL_時間.S客数"
		xSql = xSql & "     , TBL_時間.S金額"
	End If
	xSql = xSql & "     , Round(IsNull(人件費, 0) + 0.49, 0)"
	xSql = xSql & "     , 日数"
	xSql = xSql & "  FROM (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , 時間"
	xSql = xSql & "             , 分"
	xSql = xSql & "             , SUM(O組数) AS O組数"
	xSql = xSql & "             , SUM(O客数) AS O客数"
	xSql = xSql & "             , SUM(O金額) AS O金額"
	xSql = xSql & "             , SUM(S組数) AS S組数"
	xSql = xSql & "             , SUM(S客数) AS S客数"
	xSql = xSql & "             , SUM(S金額) AS S金額"
	xSql = xSql & "         FROM (SELECT " & xstrJissekiTblNm & ".企業CD"
	xSql = xSql & "                    , " & xstrJissekiTblNm & ".店舗CD"
	If apintLoopBunseki = 0 Then			
		xSql = xSql & "                    , 時間"
		xSql = xSql & "                    , '00' AS 分"
	Else
		xSql = xSql & "                    , 時間"
		xSql = xSql & "                    , CASE WHEN 分<30 THEN '00' ELSE '30' END 分"
	End If
	xSql = xSql & "                    , O組数"
	xSql = xSql & "                    , O客数"
	xSql = xSql & "                    , O金額"
	xSql = xSql & "                    , S組数"
	xSql = xSql & "                    , S客数"
	xSql = xSql & "                    , S金額"
	xSql = xSql & "                 FROM " & xstrJissekiTblNm 
	xSql = xSql & "                WHERE 企業CD = " & apstrLoopKigyoCd
	xSql = xSql & "                  AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
	xSql = xSql & "                  AND " & xstrDateItemNm & " BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
	xSql = xSql & "              ) WKTBL"
	xSql = xSql & "        GROUP BY"
	xSql = xSql & "              企業CD"
	xSql = xSql & "            , 店舗CD"
	xSql = xSql & "            , 時間"
	xSql = xSql & "            , 分"
	xSql = xSql & "       ) TBL_時間"		
    If (apintReqJyoken = 3) And (apstrReqDateFrom = apstrReqDateTo) Then
		'日指定 & 対象日付FROM～対象日付TOが同じ場合、売上ファイルより天候を抽出
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & "      (SELECT A_日別売上F.企業CD"
		xSql = xSql & "            , A_日別売上F.店舗CD"
		xSql = xSql & "            , A_日別売上F.天候"
		xSql = xSql & "         FROM A_日別売上F" 
		xSql = xSql & "        WHERE 企業CD = " & apstrLoopKigyoCd
		xSql = xSql & "          AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
		xSql = xSql & "          AND 売上日 BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
		xSql = xSql & "      ) TBL_天候"
		xSql = xSql & "   ON TBL_時間.企業CD = TBL_天候.企業CD"
		xSql = xSql & "  AND TBL_時間.店舗CD = TBL_天候.店舗CD"
	end if
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , 時間"
	xSql = xSql & "             , 分"
	xSql = xSql & "             , SUM(人件費) AS 人件費"
	xSql = xSql & "          FROM (SELECT " & xstrKeihiTblNm & ".企業CD"
	xSql = xSql & "                     , " & xstrKeihiTblNm & ".店舗CD"
	xSql = xSql & "                     , 人件費"
	If apintLoopBunseki = 0 Then			
		xSql = xSql & "                     , 時間"
		xSql = xSql & "                     , '00' AS 分"
	Else
		xSql = xSql & "                     , 時間"
		xSql = xSql & "                     , CASE WHEN 分<30 THEN '00' ELSE '30' END 分"
	End If
	xSql = xSql & "                  FROM " & xstrKeihiTblNm 
	xSql = xSql & "                 WHERE 企業CD = " & apstrLoopKigyoCd
	xSql = xSql & "                   AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
	xSql = xSql & "                   AND " & xstrDateItemNm & " BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
	xSql = xSql & "               ) WKTBL"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , 時間"
	xSql = xSql & "             , 分"
	xSql = xSql & "       ) TBL_人件費"
	xSql = xSql & "    ON TBL_時間.企業CD = TBL_人件費.企業CD"	
	xSql = xSql & "   AND TBL_時間.店舗CD = TBL_人件費.店舗CD"	
	xSql = xSql & "   AND TBL_時間.時間   = TBL_人件費.時間"	
	xSql = xSql & "   AND TBL_時間.分     = TBL_人件費.分"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , COUNT(売上日) 日数 "
	xSql = xSql & "          FROM (SELECT A_日別時間売上F.企業CD"
	xSql = xSql & "                     , A_日別時間売上F.店舗CD"
	xSql = xSql & "                     , 売上日"
	xSql = xSql & "                  FROM A_日別時間売上F"
	xSql = xSql & "                 WHERE 企業CD = " & apstrLoopKigyoCd
	xSql = xSql & "                   AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
	If apintReqJyoken <> 3 Then
        '日数取得TBLをA_月別時間売上FからA_日別時間売上Fに変更
		xSql = xSql & "                   AND 売上日 BETWEEN '" & apstrLoopDateFrom & "' AND '" & apstrLoopDateTo & "'"
	Else
		xSql = xSql & "                   AND " & xstrDateItemNm & " BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
	End If
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       A_日別時間売上F.企業CD"
	xSql = xSql & "                     , A_日別時間売上F.店舗CD"
	xSql = xSql & "                     , 売上日"
	xSql = xSql & "               ) WK_日数"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "       ) TBL_日数"
	xSql = xSql & "    ON TBL_時間.企業CD = TBL_日数.企業CD"	
	xSql = xSql & "   AND TBL_時間.店舗CD = TBL_日数.店舗CD"	
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON TBL_時間.企業CD = M_店舗.企業CD"	
	xSql = xSql & "   AND TBL_時間.店舗CD = M_店舗.店舗CD"	
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       TBL_時間.企業CD"
	xSql = xSql & "     , TBL_時間.店舗CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintDataCnt, xarrJissekiTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afInsertWorkDataReport(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar030")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			afInsertWorkDataReport = True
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
	Select Case cfMkArraySearchData(xSql, xintDataCnt, xarrJikantaiTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afInsertWorkDataReport(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar030")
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
			Select Case cfMkArraySearchData(xSql, xintDataCnt, xarrJikantaiTbl, False)
				Case SQL_NG
					Call csOutputLogTxt(err.number, "afInsertWorkDataReport(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar030")
					apintErrCd = 99
					Exit Function
			End Select
			
		Case SQL_SUCCESS
			If IsNull(xarrJikantaiTbl(0,0)) Then
				Erase xarrJikantaiTbl
				xintDataCnt = 0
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
	
	
	For xRow = 0 To UBound(xarrJissekiTbl, 2)
		
		'時間出力順、名称を設定
		xintJikanSort  = aparrLoopOutSort(CInt(xarrJissekiTbl(5, xRow)) * 2 + Int(CInt(xarrJissekiTbl(6, xRow))/30))
		xstrJikantaiNm = ""
		If CInt(xintJikanSort) <> 0 Then
			xintJikantaiSort = 0
			For xIdx = 0 To (xintDataCnt - 1)
				If Right("00" & xarrJikantaiTbl(1,xIdx),2) > Right("00" & xarrJikantaiTbl(3,xIdx),2) Then
					'開始時 > 終了時(日またぎ)の場合
					If (Right("00" & xarrJikantaiTbl(1, xIdx), 2) & Right("00" & xarrJikantaiTbl(2,xIdx),2)) <= (Right("00" & xarrJissekiTbl(5, xRow), 2) & Right("00" & xarrJissekiTbl(6, xRow), 2)) _
					Or (Right("00" & xarrJikantaiTbl(3, xIdx), 2) & Right("00" & xarrJikantaiTbl(4,xIdx),2)) >  (Right("00" & xarrJissekiTbl(5, xRow), 2) & Right("00" & xarrJissekiTbl(6, xRow), 2)) Then
						'開始時分 <= 実績時分 または 終了時分 > 実績時分 の場合
						xstrJikantaiNm   = xarrJikantaiTbl(5, xIdx)
						xintJikantaiSort = xarrJikantaiTbl(0, xIdx)
					End If
				Else
					If  (Right("00" & xarrJikantaiTbl(1, xIdx), 2) & Right("00" & xarrJikantaiTbl(2, xIdx), 2)) <= (Right("00" & xarrJissekiTbl(5, xRow), 2) & Right("00" & xarrJissekiTbl(6, xRow), 2)) _
					And (Right("00" & xarrJikantaiTbl(3, xIdx), 2) & Right("00" & xarrJikantaiTbl(4, xIdx), 2)) >  (Right("00" & xarrJissekiTbl(5, xRow), 2) & Right("00" & xarrJissekiTbl(6, xRow), 2)) Then
						'開始時分 <= 実績時分 かつ 終了時分 > 実績時分 の場合
						xstrJikantaiNm   = xarrJikantaiTbl(5, xIdx)
						xintJikantaiSort = xarrJikantaiTbl(0, xIdx)
					End If
				End If
			Next
			
			'WKにデータ挿入(時間別データ)
			xSql = ""
			xSql = xSql & "INSERT INTO SVA_営業報告時間"
			xSql = xSql & "     ( SESSIONID"
			xSql = xSql & "     , 作成日時"
			xSql = xSql & "     , 企業CD"
			xSql = xSql & "     , 店舗CD"
			xSql = xSql & "     , 天候"
			xSql = xSql & "     , 時間帯ﾌﾗｸﾞ"
			xSql = xSql & "     , 時間出力順"
			xSql = xSql & "     , 時間名称"
			xSql = xSql & "     , 組数"
			xSql = xSql & "     , 客数"
			xSql = xSql & "     , 売上"
			xSql = xSql & "     , 日数"
			xSql = xSql & "     , 人件費"
			xSql = xSql & "     , 対象日"
			xSql = xSql & ") VALUES ("
			xSql = xSql & "       '" & Session.SESSIONID & "'"
			xSql = xSql & "     , '" & apstrSysDate & "'" 
			xSql = xSql & "     ,  " & apstrLoopKigyoCd
			xSql = xSql & "     ,  " & xarrJissekiTbl(2, xRow)
			xSql = xSql & "     ,  " & xarrJissekiTbl(4, xRow)
			xSql = xSql & "     , 0"
			xSql = xSql & "     ,  " & xintJikanSort
			xSql = xSql & "     , '" & xarrJissekiTbl(5, xRow) & "時" & Right("00" & xarrJissekiTbl(6, xRow), 2) & "分台'"
			xSql = xSql & "     ,  " & xarrJissekiTbl(7, xRow)
			xSql = xSql & "     ,  " & xarrJissekiTbl(8, xRow)
			xSql = xSql & "     ,  " & xarrJissekiTbl(9, xRow) 
			xSql = xSql & "     ,  " & xarrJissekiTbl(11, xRow)
			xSql = xSql & "     ,  " & xarrJissekiTbl(10, xRow) 
			If apintReqJyoken = 3 Then
				'年月日指定の場合、対象日FromとToが同じ場合天候を表示する
				xSql = xSql & "     , '" & apstrReqHeader & "'"
				xSql = xSql & "       + CASE " & xarrJissekiTbl(4, xRow)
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
				xSql = xSql & "       + '" & Left (apstrLoopDateFrom, 4)    & "年'"
				xSql = xSql & "       + '" & Mid  (apstrLoopDateFrom, 6, 2) & "月'"
				xSql = xSql & "       + '" & Right(apstrLoopDateFrom, 2)    & "日 ～ '"
				xSql = xSql & "       + '" & Left (apstrLoopDateTo, 4)      & "年'"
				xSql = xSql & "       + '" & Mid  (apstrLoopDateTo, 6, 2)   & "月'"
				xSql = xSql & "       + '" & Right(apstrLoopDateTo, 2)      & "日'"
			End If
			xSql = xSql & ")"
			'SQL実行
			If Not(cfExecSql(xSql)) Then
				Call csOutputLogTxt(err.number, "afInsertWorkDataReport(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar030")
				apintErrCd = 99
				Exit Function
			End If
			
			'WKにデータ挿入/更新(時間帯別データ)
			If xintJikantaiSort <> 0 Then
				xSql = ""
				xSql = xSql & "SELECT *"
				xSql = xSql & "  FROM SVA_営業報告時間"
				xSql = xSql & " WHERE SESSIONID  = '" & Session.SESSIONID & "'"
				xSql = xSql & "   AND 作成日時   = '" & apstrSysDate & "'" 
				xSql = xSql & "   AND 企業CD     =  " & apstrLoopKigyoCd
				xSql = xSql & "   AND 店舗CD     =  " & xarrJissekiTbl(2, xRow)
				xSql = xSql & "   AND 時間出力順 =  " & xintJikantaiSort
				xSql = xSql & "   AND 時間帯ﾌﾗｸﾞ = 1"
				'SQL実行
				Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afInsertWorkDataReport(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar030")
						apintErrCd = 99
						Exit Function
					Case SQL_DATA_NONE
						'時間帯未登録時、INSERT実行
						xSql = ""
						xSql = xSql & "INSERT INTO SVA_営業報告時間"
						xSql = xSql & "     ( SESSIONID"
						xSql = xSql & "     , 作成日時"
						xSql = xSql & "     , 企業CD"
						xSql = xSql & "     , 店舗CD"
						xSql = xSql & "     , 天候"
						xSql = xSql & "     , 時間帯ﾌﾗｸﾞ"
						xSql = xSql & "     , 時間出力順"
						xSql = xSql & "     , 時間名称"
						xSql = xSql & "     , 組数"
						xSql = xSql & "     , 客数"
						xSql = xSql & "     , 売上"
						xSql = xSql & "     , 日数"
						xSql = xSql & "     , 人件費"
						xSql = xSql & "     , 対象日"
						xSql = xSql & ") VALUES ("
						xSql = xSql & "       '" & Session.SESSIONID & "'"
						xSql = xSql & "     , '" & apstrSysDate & "'" 
						xSql = xSql & "     ,  " & apstrLoopKigyoCd
						xSql = xSql & "     ,  " & xarrJissekiTbl(2, xRow)
						xSql = xSql & "     ,  " & xarrJissekiTbl(4, xRow)
						xSql = xSql & "     , 1"
						xSql = xSql & "     ,  " & xintJikantaiSort
						xSql = xSql & "     , '" & xstrJikantaiNm & "'"
						xSql = xSql & "     ,  " & xarrJissekiTbl(7, xRow)
						xSql = xSql & "     ,  " & xarrJissekiTbl(8, xRow)
						xSql = xSql & "     ,  " & xarrJissekiTbl(9, xRow) 
						xSql = xSql & "     ,  " & xarrJissekiTbl(11, xRow)
						xSql = xSql & "     ,  " & xarrJissekiTbl(10, xRow) 
						If apintReqJyoken = 3 Then
							'年月日指定の場合、対象日FromとToが同じ場合天候を表示する
							xSql = xSql & "     , '" & apstrReqHeader & "'"
							xSql = xSql & "       + CASE " & xarrJissekiTbl(4, xRow)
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
							xSql = xSql & "       + '" & Left (apstrLoopDateFrom, 4)    & "年'"
							xSql = xSql & "       + '" & Mid  (apstrLoopDateFrom, 6, 2) & "月'"
							xSql = xSql & "       + '" & Right(apstrLoopDateFrom, 2)    & "日 ～ '"
							xSql = xSql & "       + '" & Left (apstrLoopDateTo, 4)    & "年'"
							xSql = xSql & "       + '" & Mid  (apstrLoopDateTo, 6, 2) & "月'"
							xSql = xSql & "       + '" & Right(apstrLoopDateTo, 2)    & "日'"
						End If
						xSql = xSql & ")"
					Case SQL_SUCCESS
						'時間帯登録時、UPDATE実行
						xSql = ""
						xSql = xSql & "UPDATE SVA_営業報告時間"
						xSql = xSql & "   SET 組数 = 組数 + " & xarrJissekiTbl(7, xRow)
						xSql = xSql & "     , 客数 = 客数 + " & xarrJissekiTbl(8, xRow)
						xSql = xSql & "     , 売上 = 売上 + " & xarrJissekiTbl(9, xRow)
						xSql = xSql & "     , 人件費 = 人件費 + " & xarrJissekiTbl(10, xRow)
						xSql = xSql & " WHERE SESSIONID  = '" & Session.SESSIONID & "'"
						xSql = xSql & "   AND 作成日時   = '" & apstrSysDate & "'" 
						xSql = xSql & "   AND 企業CD     =  " & apstrLoopKigyoCd
						xSql = xSql & "   AND 店舗CD     =  " & xarrJissekiTbl(2, xRow)
						xSql = xSql & "   AND 時間出力順 =  " & xintJikantaiSort
						xSql = xSql & "   AND 時間帯ﾌﾗｸﾞ = 1"
				End Select
				'SQL実行
				If Not(cfExecSql(xSql)) Then
					Call csOutputLogTxt(err.number, "afInsertWorkDataReport(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar030")
					apintErrCd = 99
					Exit Function
				End If
				
			End If
			
		End If
	Next
	
	'正常終了
	afInsertWorkDataReport = True
End Function
%>


<%
Function afInsertWorkDataGrafh()
'************************************************************************
'*  関数名		: Function afInsertWorkDataGrafh() 
'*  版数		: 002
'*  機能概要	: 時間別売上よりﾃﾞｰﾀ取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2004/06/01 Ver 001 版数を001とする  by 山村
'*				: 2010/03/11 Ver 002 SVF化 by 鈴木
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim xIdx_Start			'営業開始時間インデックス
	Dim xstrJissekiTblNm	'時間別売上ﾃｰﾌﾞﾙ名
	Dim xstrDateItemNm		'日付項目名
	Dim xstrPrefix
	Dim xstrZenFrom			'前年実績FROM
	Dim xstrZenTo			'前年実績TO
	Dim xstrTenpoSql
	
On Error Resume Next
	
	afInsertWorkDataGrafh = False
	
	'営業開始時間インデックスの取得
	For xIdx = 0 To 47
		If CInt(aparrLoopOutSort(xIdx)) = 1 Then
			xIdx_Start = xIdx
			Exit For
		End If
	Next

	'使用するファイル名・フィールド名・対象日付・累計日付を取得
	Select Case apintReqJyoken
		Case 1	'年指定の場合
			xstrJissekiTblNm = "A_月別時間売上F"
			xstrDateItemNm	 = "売上年度"
			xstrZenFrom      = CLng(apstrReqDateFrom)-1
			xstrZenTo        = CLng(apstrReqDateTo)-1
		Case 2	'月指定の場合
			xstrJissekiTblNm = "A_月別時間売上F"
			xstrDateItemNm	 = "売上年月"
			xstrZenFrom      = CLng(Left(apstrReqDateFrom, 4)) - 1 & Right(apstrReqDateFrom, 3)
			xstrZenTo        = CLng(Left(apstrReqDateTo, 4)) - 1 & Right(apstrReqDateTo, 3)
		Case 3	'日指定の場合
			Dim xintSpan
			xstrJissekiTblNm = "A_日別時間売上F"
			xstrDateItemNm   = "売上日"
			xstrZenFrom      = DateAdd("yyyy", -1, apstrReqDateFrom)
			xintSpan         = WeekDay(xstrZenFrom) - WeekDay(apstrReqDateFrom)
			If Abs(xintSpan) < 4 Then
				xstrZenFrom = DateAdd("d", -xintSpan, xstrZenFrom)
			Else
				xstrZenFrom = DateAdd("d", 7-xintSpan, xstrZenFrom)
			End If
			xintSpan       = DateDiff("d", apstrReqDateFrom, apstrReqDateTo)
			xstrZenTo       = DateAdd("d", xintSpan, xstrZenFrom)
	End Select
	If apintReqJikan = 1 Then
		xstrPrefix = "O"
	Else
		xstrPrefix = "S"
	End If
	
	'店舗サブクエリの生成
	xstrTenpoSql = ""
	xstrTenpoSql = xstrTenpoSql & "(SELECT *"
	xstrTenpoSql = xstrTenpoSql & "   FROM M_店舗"
	xstrTenpoSql = xstrTenpoSql & "  WHERE 1 = 1"
	Select Case Right(Session("PROCID"), 1)
		Case "0"	'★通常機能
			xstrTenpoSql = xstrTenpoSql & "  AND M_店舗.企業CD = " & CStr(aplngKigyoCd)
			xstrTenpoSql = xstrTenpoSql & "  AND M_店舗.店舗CD IN (" & apstrReqSelTenpoCSV & ")"
		Case "1","2"	'★ｼﾞｰ/ｻﾞｰ機能
			If apstrReqSelKigyo <> "0" Then
				'企業選択が有る場合
				xstrTenpoSql = xstrTenpoSql & "  AND M_店舗.企業CD = " & apstrReqSelKigyo
			End If
			xstrTenpoSql = xstrTenpoSql & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
			xstrTenpoSql = xstrTenpoSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & apstrReqSelTenpoCSV & ")"	
		Case "3"	'★SVR機能
			xstrTenpoSql = xstrTenpoSql & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
			xstrTenpoSql = xstrTenpoSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & apstrReqSelTenpoCSV & ")"
	End Select
	xstrTenpoSql = xstrTenpoSql & ") WK_店舗"
	

'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	Do
		If CInt(aparrLoopOutSort(xIdx)) <> 0 Then
			
			'登録処理実行
			xSql = ""
			xSql = xSql & "INSERT INTO SVA_G営業報告時間"
			xSql = xSql & "     ( SESSIONID"
			xSql = xSql & "     , 作成日時"
			xSql = xSql & "     , 時間出力順"
			xSql = xSql & "     , 時間名称"
			xSql = xSql & "     , 客数"
			xSql = xSql & "     , 売上金額"
			xSql = xSql & "     , 前年客数"
			xSql = xSql & "     , 前年売上金額"
			xSql = xSql & "     ) "
			xSql = xSql & "SELECT '" & SESSION.SessionID & "'"
			xSql = xSql & "     , '" & apstrSysDate & "'"
			xSql = xSql & "     ,  " & aparrLoopOutSort(xIdx)
			xSql = xSql & "     , '" & Right("00" & Int(xidx/2), 2) & ":" & Right("00" & (xidx/2-Int(xidx/2))*60, 2) & "'" 
			xSql = xSql & "     , IsNull(SUM(当年客数),0)"
			xSql = xSql & "     , IsNull(SUM(当年売上),0)"
			xSql = xSql & "     , IsNull(SUM(前年客数),0)"
			xSql = xSql & "     , IsNull(SUM(前年売上),0)"
			xSql = xSql & "  FROM " & xstrTenpoSql
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT " & xstrJissekiTblNm & ".企業CD"
			xSql = xSql & "             , " & xstrJissekiTblNm & ".店舗CD"
			xSql = xSql & "             , IsNull(SUM(" & xstrPrefix & "客数),0) AS 当年客数"
			xSql = xSql & "             , IsNull(SUM(" & xstrPrefix & "金額),0) AS 当年売上"
			xSql = xSql & "          FROM " & xstrTenpoSql
			xSql = xSql & "         INNER JOIN"
			xSql = xSql & "               " & xstrJissekiTblNm
			xSql = xSql & "            ON WK_店舗.企業CD = " & xstrJissekiTblNm & ".企業CD"
			xSql = xSql & "           AND WK_店舗.店舗CD = " & xstrJissekiTblNm & ".店舗CD"
			xSql = xSql & "         WHERE " & xstrDateItemNm & " BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
			If apintLoopBunseki = 1 Then
				xSql = xSql & "   AND 時間=" & Int(xidx/2)
				If (xidx/2 - Int(xidx/2))*60 = 30 Then
					xSql = xSql & "   AND 分 >= 30" 
				Else
					xSql = xSql & "   AND 分 < 30" 
				End If	
			Else
				xSql = xSql & " AND 時間=" & Int(xidx/2)
			End If
			xSql = xSql & "         GROUP BY"
			xSql = xSql & "               " & xstrJissekiTblNm & ".企業CD"
			xSql = xSql & "             , " & xstrJissekiTblNm & ".店舗CD"
			xSql = xSql & "       ) WK_当年"
			xSql = xSql & "    ON WK_店舗.企業CD = WK_当年.企業CD"
			xSql = xSql & "   AND WK_店舗.店舗CD = WK_当年.店舗CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT " & xstrJissekiTblNm & ".企業CD"
			xSql = xSql & "             , " & xstrJissekiTblNm & ".店舗CD"
			xSql = xSql & "             , IsNull(SUM(" & xstrPrefix & "客数),0) AS 前年客数"
			xSql = xSql & "             , IsNull(SUM(" & xstrPrefix & "金額),0) AS 前年売上"
			xSql = xSql & "          FROM " & xstrTenpoSql
			xSql = xSql & "         INNER JOIN"
			xSql = xSql & "               " & xstrJissekiTblNm
			xSql = xSql & "            ON WK_店舗.企業CD = " & xstrJissekiTblNm & ".企業CD"
			xSql = xSql & "           AND WK_店舗.店舗CD = " & xstrJissekiTblNm & ".店舗CD"
			xSql = xSql & "         WHERE " & xstrDateItemNm & " BETWEEN '" & xstrZenFrom & "' AND '" & xstrZenTo & "'"
			If apintLoopBunseki = 1 Then
				xSql = xSql & "   AND 時間 = " & Int(xidx/2)
				If (xidx/2 - Int(xidx/2))*60 = 30 Then
					xSql = xSql & "   AND 分 >= 30" 
				Else
					xSql = xSql & "   AND 分 < 30" 
				End If	
			Else
				xSql = xSql & "   AND 時間 = " & Int(xidx/2)
			End If
			xSql = xSql & "         GROUP BY"
			xSql = xSql & "               " & xstrJissekiTblNm & ".企業CD"
			xSql = xSql & "             , " & xstrJissekiTblNm & ".店舗CD"
			xSql = xSql & "       ) WK_前年"
			xSql = xSql & "    ON WK_店舗.企業CD = WK_前年.企業CD"
			xSql = xSql & "   AND WK_店舗.店舗CD = WK_前年.店舗CD"
			'SQL実行
			objConn.execute xSql
			If err <> 0 Then
				Call csOutputLogTxt(err.number, "afInsertWorkDataGrafh(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar030")
				apintErrCd = 99
				Exit Function
			End If
			
'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
				
		End If
		
		'時分単位は1Step,時間単位は2Step
		xIdx = xIdx + (2 - apintLoopBunseki)
		If xIdx > 47 Then
			xIdx = 0
		End If
		
	Loop Until xIdx = xIdx_Start
	
	'データ存在チェック
	xSql = ""
	xSql = xSql & "SELECT SUM(客数) + SUM(売上金額) + SUM(前年客数) + SUM(前年売上金額)"
	xSql = xSql & "  FROM SVA_G営業報告時間"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afInsertWorkDataGrafh(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar030")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 0
			Exit Function
		Case SQL_SUCCESS
			If xarrTempTbl(0,0) = "0" Then
				apintErrCd = 0
				Exit Function
			End If
	End Select
	
	
	'構成比の算出
	xSql = ""
	xSql = xSql & "UPDATE SVA_G営業報告時間"
	xSql = xSql & "   SET 客数構成比         = CASE WHEN 客数合計 = 0         THEN 0 ELSE Round((客数 / 客数合計), 4) * 100 END"
	xSql = xSql & "     , 売上金額構成比     = CASE WHEN 売上金額合計 = 0     THEN 0 ELSE Round((売上金額 / 売上金額合計), 4) * 100 END"
	xSql = xSql & "     , 前年客数構成比     = CASE WHEN 前年客数合計 = 0     THEN 0 ELSE Round((前年客数 / 前年客数合計), 4) * 100 END"
	xSql = xSql & "     , 前年売上金額構成比 = CASE WHEN 前年売上金額合計 = 0 THEN 0 ELSE Round((前年売上金額 / 前年売上金額合計), 4) * 100 END"
	xSql = xSql & "  FROM SVA_G営業報告時間"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT SESSIONID"
	xSql = xSql & "             , 作成日時"
	xSql = xSql & "             , SUM(客数) AS 客数合計"
	xSql = xSql & "             , SUM(売上金額) AS 売上金額合計"
	xSql = xSql & "             , SUM(前年客数) AS 前年客数合計"
	xSql = xSql & "             , SUM(前年売上金額) AS 前年売上金額合計"
	xSql = xSql & "          FROM SVA_G営業報告時間"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               SESSIONID"
	xSql = xSql & "             , 作成日時"
	xSql = xSql & "       ) AS WK_TBL"
	xSql = xSql & "    ON SVA_G営業報告時間.SESSIONID = WK_TBL.SESSIONID"
	xSql = xSql & "   AND SVA_G営業報告時間.作成日時  = WK_TBL.作成日時"
	xSql = xSql & " WHERE SVA_G営業報告時間.SESSIONID = '" & SESSION.SessionID & "'"
	xSql = xSql & "   AND SVA_G営業報告時間.作成日時  = '" & apstrSysDate & "'"
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afInsertWorkDataGrafh(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar030")
		apintErrCd = 99
		Exit Function
	End If
	
	'正常終了
	afInsertWorkDataGrafh = True	
End Function
%>


<%
Function afInsertWorkDataTotal()
'************************************************************************
'*  関数名		: afInsertWorkDataTotal() 
'*  版数		: 002
'*  機能概要	: 総合計計算
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2004/05/20 Ver 001 版数を001とする  by 山村
'*				: 2010/03/11 Ver 002 SVF化 by 鈴木
'************************************************************************
	Dim xSql

On Error Resume Next
	
	afInsertWorkDataTotal = False
	
	xSql = ""
	xSql = xSql & "INSERT INTO SVA_営業報告時間"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業CDL"
	'xSql = xSql & "     , 企業名称L"
	'xSql = xSql & "     , 企業名称R"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 天候"
	xSql = xSql & "     , 時間帯ﾌﾗｸﾞ"
	xSql = xSql & "     , 時間出力順"
	xSql = xSql & "     , 時間名称"
	xSql = xSql & "     , 組数"
	xSql = xSql & "     , 客数"
	xSql = xSql & "     , 売上"
	xSql = xSql & "     , 日数"
	xSql = xSql & "     , 人件費"
	xSql = xSql & "     , 対象日 ) "
	xSql = xSql & "SELECT SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 0 AS 企業CDL"
	'xSql = xSql & "     , 企業CDL"
	'xSql = xSql & "     , 企業名称L"
	'xSql = xSql & "     , 企業名称R"
	xSql = xSql & "     , 99999"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 時間帯ﾌﾗｸﾞ"
	xSql = xSql & "     , 時間出力順"
	xSql = xSql & "     , 時間名称"
	xSql = xSql & "     , SUM(組数)"
	xSql = xSql & "     , SUM(客数)"
	xSql = xSql & "     , SUM(売上)"
	xSql = xSql & "     , SUM(日数)"
	xSql = xSql & "     , SUM(人件費)"
	xSql = xSql & "     , '" & apstrReqHeader & "'"
	xSql = xSql & "  FROM SVA_営業報告時間"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	'xSql = xSql & "     , 企業CDL"
	'xSql = xSql & "     , 企業名称L"
	'xSql = xSql & "     , 企業名称R"
	xSql = xSql & "     , 時間帯ﾌﾗｸﾞ"
	xSql = xSql & "     , 時間出力順"
	xSql = xSql & "     , 時間名称"
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afInsertWorkDataTotal(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar030")
		apintErrCd = 99
		Exit Function
	End If
	
	'正常終了
	afInsertWorkDataTotal = True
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
'*  更新履歴	: 2010/03/11 Ver 001 新規作成 by 鈴木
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
	If Not cfGetRptDispConf(aplngKigyoCd, Session("wk_BrcCd"), Session("wk_ComType"), "SVA_営業報告時間", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afUpdateWorkDataDisplayName(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gar030")
		apintErrCd = 99
		Exit Function
	End If
	
	xSql = ""
	xSql = xSql & "UPDATE SVA_営業報告時間"
	xSql = xSql & "   SET 企業CDL   = IsNull(" & xstrItemKigyoCD_L & ", 0)"
	xSql = xSql & "     , 企業名称L = " & xstrItemKigyoNM_L
	xSql = xSql & "     , 店舗名称  = " & xstrItemTenpoNM
	xSql = xSql & "     , 企業名称R = " & xstrItemKigyoDisp_R
	xSql = xSql & "  FROM SVA_営業報告時間"
	xSql = xSql & xstrJoinSql
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afUpdateWorkDataDisplayName(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar030")
		apintErrCd = 99
		Exit Function
	End If
	
	'正常終了
	afUpdateWorkDataDisplayName = True
End Function
%>


<%
Function afOpenRpt()
'************************************************************************
'*  関数名		: Function afOpenRpt() 
'*  版数		: 001
'*  機能概要	: レポート表示
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2004/05/21 Ver 001 版数を001とする  by 山村
'*				: 2010/03/11 Ver 002 SVF化 by 鈴木
'************************************************************************
	Dim xSql
	Dim xobjSvf

On Error Resume Next
	
	afOpenRpt = False
	
	'抽出SQL作成
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "     , Right('0000000' + Convert(Varchar, 企業CD), 8) + Right('0000' + Convert(Varchar, 店舗CD), 5) AS 改ページキー"
	xSql = xSql & "  FROM SVA_営業報告時間"
	xSql = xSql & " WHERE SESSIONID = '" & SESSION.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY"
	Select Case Right(Session("PROCID"), 1)
		Case "2", "3"
			xSql = xSql & "       CASE WHEN 企業CD = " & aplngKigyoCd & " THEN 0 ELSE 企業CD END"
		Case Else
			xSql = xSql & "       企業CD"
	End Select
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 時間帯ﾌﾗｸﾞ"
	Select Case apintReqSort
		Case 1 '客数順
			xSql = xSql & ", 客数 DESC"
		Case 2 '金額順
			xSql = xSql & ", 売上 DESC"
		Case 3 '時間順
	End Select
	xSql = xSql & "     , 時間出力順"
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar030")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 0
			Exit Function
	End Select
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gar030.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	Dim xstrTemp
	If apintReqJikan = 1 Then
		xstrTemp = "来店時間"
	Else
		xstrTemp = "精算時間"
	End If
	Select Case apintReqSort
		Case 1
			xobjSvf.AddItemAssign "Text表示順" , xstrTemp & "・客数順"
		Case 2
			xobjSvf.AddItemAssign "Text表示順" , xstrTemp & "・金額順"
		Case 3
			xobjSvf.AddItemAssign "Text表示順" , xstrTemp & "・時間順"
	End Select
	
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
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
	
	afOpenRpt = True
End Function
%>



<%
Function afOpenGrf()
'************************************************************************
'*  関数名		: Function afOpenGrf() 
'*  版数		: 002
'*  機能概要	: 明細表示HTML文作成
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2004/06/01 Ver 001 版数を001とする  by 山村
'*				: 2010/03/11 Ver 002 SVF化 by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xobjSvf
	Dim xstrTitle
	Dim xarrTempTbl()
	Dim xintTempCnt
	
On Error Resume Next
	
	afOpenGrf = False
	
	'★ タイトル作成
	xstrTitle = ""
	xstrTitle = xstrTitle & "時間別売上"
	If apintPrevFlg = 0 Then
		xstrTitle = xstrTitle & "（金額・客数）"
	Else
		xstrTitle = xstrTitle & "（構成比）"
	End If
	If apblnReqTenpoNoselect Then
		'店舗選択無しの場合
		If apstrReqSelKigyo = "0" Then
			'企業選択無しの場合
			xstrTitle = xstrTitle & " 【全店舗合計】 "
		Else
			'企業選択有りの場合、企業名取得
			xSql = "SELECT 企業略称 FROM M_企業 WHERE 企業CD = " & apstrReqSelKigyo
			'SQL実行
			Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)
				Case SQL_NG, SQL_DATA_NONE
					Call csOutputLogTxt(err.number, "afOpenGrf(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar030")
					apintErrCd = 99
					Exit Function
			End Select
			xstrTitle = xstrTitle & " 【" & xarrTempTbl(0, 0) & " 合計】 "
		End If
	Else
		'店舗選択有りの場合
		If InStr(apstrReqSelTenpoCSV, ",") <> 0 Then
			'店舗複数選択の場合
			xstrTitle = xstrTitle & " 【合計】 "
		Else
			'店舗選択が一つだけの場合、店舗名取得
			If Right(Session("PROCID"), 1) = "0" Then
				xSql = "SELECT 店舗名称 FROM M_店舗 WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & apstrReqSelTenpoCSV
			Else
				xSql = "SELECT 店舗名称 FROM M_店舗 WHERE 企業CD = " & Left(Trim(Replace(apstrReqSelTenpoCSV, "'", "")), 8) & " AND 店舗CD = " & Right(Trim(Replace(apstrReqSelTenpoCSV, "'", "")), 4)
			End If
			'SQL実行
			Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)
				Case SQL_NG, SQL_DATA_NONE
					Call csOutputLogTxt(err.number, "afOpenGrf(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar030")
					apintErrCd = 99
					Exit Function
			End Select
			xstrTitle = xstrTitle & " 【" & xarrTempTbl(0, 0) & "】 "
			
		End If
	End If 
	Select Case apintReqJyoken
		Case 1
			If apstrReqDateFrom = apstrReqDateTo Then
				xstrTitle = xstrTitle & apstrReqDateFrom & "年度　"
			Else
				xstrTitle = xstrTitle & apstrReqDateFrom & "年度～" & apstrReqDateTo & "年度　"
			End If
		Case 2
			If apstrReqDateFrom = apstrReqDateTo Then
				xstrTitle = xstrTitle & apstrReqDateFrom & "月度　"
			Else
				xstrTitle = xstrTitle & apstrReqDateFrom & "月度～" & apstrReqDateTo & "月度　"
			end If
		Case "3"
			If apstrReqDateFrom = apstrReqDateTo Then
				xstrTitle = xstrTitle & apstrReqDateTo & "　"
			Else
				xstrTitle = xstrTitle & apstrReqDateFrom & "～" & apstrReqDateTo & "　"
			End If
	End Select
	If apintReqJikan = 1 Then 
		xstrTitle = xstrTitle & "(来店時間-"
	Else
		xstrTitle = xstrTitle & "(精算時間-"
	End If
	Select Case apintReqSort
		Case 1
			xstrTitle = xstrTitle & "客数順)"
		Case 2
			xstrTitle = xstrTitle & "金額順)"
		Case 3
			xstrTitle = xstrTitle & "時間順)"
	End Select
	
	
	'抽出SQL作成
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "  FROM SVA_G営業報告時間"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY"
	Select Case apintReqSort
		Case 1 '客数順
			xSql = xSql & " 客数 DESC, 時間出力順"
		Case 2 '金額順
			xSql = xSql & " 売上金額 DESC, 時間出力順"
		Case 3 '時間順
			xSql = xSql & " 時間出力順"
	End Select
	
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afOpenGrf(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar030")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 0
			Exit Function
	End Select
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	If apintPrevFlg = 0 Then
		xobjSvf.pLayoutFileName = "gar030g_1.xml"
	Else
		xobjSvf.pLayoutFileName = "gar030g_2.xml"
	End If
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	xobjSvf.AddItemAssign "タイトル" , xstrTitle
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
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
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview(" & apintPrevFlg & ");")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	'正常終了
	afOpenGrf = True
End Function
%>



<%
function afGetWeekDay(apstrDate)
'************************************************************************
'*  関数名　　: function afGetWeekDay(apstrDate) 
'*  版数　　　: 001
'*  機能概要　: 曜日取得
'*  引数　　　: apstrDate : 日付
'*  戻り値　　: 曜日名
'*  備考　　　:
'*  更新履歴　: 2001/08/02 Ver 001 版数を001とする  by 田中
'************************************************************************
	
	select case WeekDay(apstrDate)
	case 1
		afGetWeekDay = "(日)"
	case 2
		afGetWeekDay = "(月)"
	case 3
		afGetWeekDay = "(火)"
	case 4
		afGetWeekDay = "(水)"
	case 5
		afGetWeekDay = "(木)"
	case 6
		afGetWeekDay = "(金)"
	case 7
		afGetWeekDay = "(土)"
	end select		

end function
%>


<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/05/18 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xMsg
	Dim xIdx

	'操作監視履歴(検索終了)
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If
	
	'エラー分別
	Select Case apintErrCd
		Case 0
			xMsg = "検索データはありませんでした"
		Case 1
			xMsg = "売上基本マスタ(R)がありませんでした"
		Case 2
			xMsg = "売上基本マスタに相違があるため表示できません。<br>同一条件(基本マスタ)で絞り込んでください"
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
	<td nowrap align="center">
		<font color="red"><b><%= xMsg%></b></font>
	</td>
</tr>
</table>
</body>
</html>
<%
End Sub
%>

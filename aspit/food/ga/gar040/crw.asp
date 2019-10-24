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
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名	: crw.asp
'*  版数		: 002
'*  機能概要	: レポートのプレビュー画面を作成
'*  備考		:
'*  更新履歴	: 2004/05/24 Ver 001 版数を001とする  by 山村
'*				: 2010/03/15 Ver 002 SVF化、ｼﾞｰｻﾞｰSVR機能追加 by 鈴木
'************************************************************************
	'■ 変数宣言
	Dim apintErrCd				'エラーコード
	Dim apstrSysDate			'ｼｽﾃﾑ日付
	Dim aplngKigyoCd			'ﾛｸﾞｵﾝ企業CD
	Dim apblnFlgSummary			'総合計表示フラグ(店舗絞込み時は非表示)
	Dim apintPrevFlg			'出力フラグ(0:グラフ(金額/数量) 1:プレビュー 2:グラフ(構成比))
	'前画面入力値
	Dim apintReqSort			'出力順(1:コード順 2:数量順 3:金額順 4:粗利順))
	Dim apintReqJyoken			'引継検索条件(1:年度 2:月度 3:日)
	Dim apintKbnGrf				'グラフ出力区分(1:金額 2:原価 3:粗利
	Dim apintGrfRowCnt			'グラフ表示列数(1～40)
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
	Dim apstrReqSelTenpoCSV		'選択店舗CD(未選択時"NOSELECT"、gar041以降の場合"企業CD + 店舗CD")
	Dim apblnReqTenpoNoselect	'店舗選択無しﾌﾗｸﾞ
	'企業ループ処理用変数
	Dim aparrKigyoTbl()			'表示企業/業態情報配列
	Dim apintKigyoCnt			'表示企業/業態配列件数
	Dim apstrLoopKigyoCd		'企業CD
	Dim apstrLoopTenpoCdCSV		'店舗CD(カンマ区切り)
	Dim apintLoopKessanD		'決算日
	Dim apintLoopKessanM		'決算月
	Dim apintLoopFlgGetudo		'月度ﾌﾗｸﾞ
	Dim apintLoopFlgNendo		'年度ﾌﾗｸﾞ
	Dim apstrLoopDateFrom		'明細対象期間FROM(日付)
	Dim apstrLoopDateTo			'明細対象期間TO(日付)
	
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
	apblnFlgSummary = False
	
	'----------------------------------------------
	'　前画面からの引継値を取得
	'----------------------------------------------
	apintPrevFlg        = CInt(Trim(CStr(Request("hidPrevFlg"))))	'出力フラグ(0:グラフ(金額/数量) 1:プレビュー 2:グラフ(構成比))
	apintReqSort        = CInt(Trim(CStr(Request("hidSort"))))		'出力順(1:コード順 2:数量順 3:金額順 4:粗利順)
	apintReqJyoken      = CInt(Trim(CStr(Request("hidJyoken"))))	'引継検索条件(1:年度 2:月度 3:日)
	apintKbnGrf	        = CInt(Trim(CStr(Request("hidKbnGrf"))))	'グラフ出力区分(1:金額 2:原価 3:粗利)
	apintGrfRowCnt      = CInt(Trim(CStr(Request("selGrfRowCnt"))))	'グラフ出力列数
	apstrReqFromY       = Trim(CStr(Request("TaisyoFrom_Year")))	'対象年FROM
	apstrReqFromM       = Trim(CStr(Request("TaisyoFrom_Month")))	'対象月FROM
	apstrReqFromD       = Trim(CStr(Request("TaisyoFrom_Day")))		'対象日FROM
	apstrReqToY         = Trim(CStr(Request("TaisyoTo_Year")))		'対象年TO
	apstrReqToM         = Trim(CStr(Request("TaisyoTo_Month")))		'対象月TO
	apstrReqToD         = Trim(CStr(Request("TaisyoTo_Day")))		'対象日TO
	apstrReqSelKigyo    = Replace(CStr(Request("selKigyoList")), " ", "")		'選択企業CD
	apstrReqSelTenpoCSV = Replace(CStr(Request("selTenpoList")), " ", "")		'選択店舗CD
	'店舗選択無しの場合、全店舗分のCSV文字列を取得する
	If InStr(apstrReqSelTenpoCSV, "NOSELECT") <> 0 Then
		apblnReqTenpoNoselect = True
		If Not cfGetTenpoCSV(aplngKigyoCd, Session("LogonId"), 0, Right(Session("PROCID"),1), apstrReqSelTenpoCSV, True, True, "", True) Then
			Call csOutputLogTxt(err.number, "asMain(crw.asp):店舗CSV取得ｴﾗｰ", "Error", "gar040")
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
		Call csOutputLogTxt(err.number, "asMain(crw.asp):DB接続ｴﾗｰ(" & err.Description & ")", "Error", "gar040")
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
	Dim xstrPrevDateFrom	'前処理の対象日付FROM
	Dim xstrPrevDateTo		'前処理の対象日付TO
	'▽▽▽▽▽ 企業ループ - ここから ▽▽▽▽▽
	For xIdx = 0 To UBound(aparrKigyoTbl, 2)
		
		'前処理のデータを格納
		If xIdx <> 0 Then
			xstrPrevDateFrom = apstrLoopDateFrom
			xstrPrevDateTo   = apstrLoopDateTo
		End If
		
		'処理用変数に値を格納
		apstrLoopKigyoCd    = Trim(CStr(aparrKigyoTbl(0, xIdx)))
		apstrLoopTenpoCdCSV = Trim(CStr(aparrKigyoTbl(1, xIdx)))
		apintLoopKessanD    = CInt(Trim(CStr(aparrKigyoTbl(2, xIdx))))
		apintLoopKessanM    = CInt(Trim(CStr(aparrKigyoTbl(3, xIdx))))
		apintLoopFlgGetudo  = CInt(Trim(CStr(aparrKigyoTbl(4, xIdx))))
		apintLoopFlgNendo   = CInt(Trim(CStr(aparrKigyoTbl(5, xIdx))))
		
		
		'対象日付・累積日付を取得
		Call asGetHiduke()
					
'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
		
		'WKデータ作成
		If apintPrevFlg = 1 Then
			'レポートの場合
			If Not afInsertWorkDataReport() Then	
				Call asErrorHTML()
				Call cfCloseDatabase
				Exit Sub
			End If
		Else
			'グラフの場合
			If xIdx = UBound(aparrKigyoTbl, 2) Then
				'最終ループ時のみ実行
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
'*  備考		: 2010/03/15 Ver 001 新規作成 by 鈴木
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
	xSql = xSql & "     , M_店舗.店舗CD"
	xSql = xSql & "     , M_企業.決算日"
	xSql = xSql & "     , M_企業.決算月"
	xSql = xSql & "     , M_企業.月度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業.年度ﾌﾗｸﾞ"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_企業.企業CD = M_店舗.企業CD"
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
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)	
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetDispKigyoInfo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar040")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintErrCd = 0
			Exit Function
	End Select
	
	'取得データを企業別に分類しながら配列にセット
	apintKigyoCnt = 0
	For xIdx = 0 To (xintTempCnt - 1)
		If xIdx = 0 Then
			'初回時、データセット
			Redim aparrKigyoTbl(5, 0)
			For xJdx = 0 To 5
				aparrKigyoTbl(xJdx, 0) = Trim(CStr(xarrTempTbl(xJdx, 0)))
			Next
			apintKigyoCnt = 1
		Else
			'２回目以降、企業ブレイクを監視
			If Trim(CStr(xarrTempTbl(0, xIdx - 1))) <> Trim(CStr(xarrTempTbl(0, xIdx))) Then
				'企業か業態のブレイク時、新たな配列を確保
				Redim Preserve aparrKigyoTbl(5, apintKigyoCnt)
				For xJdx = 0 To 5
					aparrKigyoTbl(xJdx, apintKigyoCnt) = Trim(CStr(xarrTempTbl(xJdx, xIdx)))
				Next
				apintKigyoCnt = apintKigyoCnt + 1
			Else
				'同一企業かつ業態の場合、店舗CDを追加
				aparrKigyoTbl(1, (apintKigyoCnt - 1)) = aparrKigyoTbl(1, (apintKigyoCnt - 1)) & "," & Trim(CStr(xarrTempTbl(1, xIdx)))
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
'*  備考		: 2010/03/11 Ver 001 新規作成 by 鈴木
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
'*  関数名		: Function afInsertWorkDataReport() 
'*  版数		: 002
'*  機能概要	: ワークテーブルにレポート表示用のデータを登録
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*  更新履歴	: 2004/05/20 Ver 001 版数を001とする  by 山村
'*				: 2010/03/15 Ver 002 SVF化 by 鈴木
'************************************************************************
	Dim xSql
	Dim xstrJissekiTblNm
	Dim xstrDateItemNm

On Error Resume Next

	afInsertWorkDataReport = False

	'◆ 使用するファイル名・フィールド名を取得
	Select Case apintReqJyoken
		Case 1	'年指定の場合
			xstrJissekiTblNm = "A_月別ﾒﾆｭｰF"
			xstrDateItemNm   = "売上年度"
		Case 2	'月指定の場合
			xstrJissekiTblNm = "A_月別ﾒﾆｭｰF"
			xstrDateItemNm   = "売上年月"
		Case 3	'日指定の場合
			xstrJissekiTblNm = "A_日別ﾒﾆｭｰF"
			xstrDateItemNm   = "売上日"
	End Select
	
	'メニュー部門別売上集計
	xSql = ""
	xSql = xSql & "INSERT INTO SVA_ﾒﾆｭｰ部門売上"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "     , ﾒﾆｭｰ部門CD"
	xSql = xSql & "     , ﾒﾆｭｰ部門名称"
	xSql = xSql & "     , 対象日"
	xSql = xSql & "     , 天候"
	xSql = xSql & "     , 数量"
	xSql = xSql & "     , 合計数量"
	xSql = xSql & "     , 金額"
	xSql = xSql & "     , 合計金額"
	xSql = xSql & "     , 原価"
	xSql = xSql & "     , 合計原価"
	xSql = xSql & "     , 粗利"
	xSql = xSql & "     , 合計粗利 ) "
	xSql = xSql & "SELECT '" & SESSION.SESSIONID & "'"
	xSql = xSql & "     , '" & apstrSysDate & "'"
	xSql = xSql & "     , WK_ﾒﾆｭｰ.企業CD"
	xSql = xSql & "     , WK_ﾒﾆｭｰ.店舗CD"
	xSql = xSql & "     , WK_ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , WK_ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "     , WK_ﾒﾆｭｰ.ﾒﾆｭｰ部門CD"
	xSql = xSql & "     , WK_ﾒﾆｭｰ.ﾒﾆｭｰ部門名称"
	If apintReqJyoken = 3 Then
		'年月日指定の場合、対象日FromとToが同じ場合天候を表示する
		xSql = xSql & "     , '" & apstrReqHeader & "'"
		If apstrReqDateFrom = apstrReqDateTo Then
			xSql = xSql & "       + CASE TBL_天候.天候"
			xSql = xSql & "              WHEN 1 THEN '  天候：晴'"
			xSql = xSql & "              WHEN 2 THEN '  天候：曇'"
			xSql = xSql & "              WHEN 3 THEN '  天候：雨'"
			xSql = xSql & "              WHEN 4 THEN '  天候：雪'"
			xSql = xSql & "              WHEN 5 THEN '  天候：その他'"
			xSql = xSql & "              ELSE ''"
			xSql = xSql & "          END "
		End If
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
	If (apintReqJyoken = 3) And (apstrReqDateFrom = apstrReqDateTo) Then
		'日指定 & 対象日付FROM～対象日付TOが同じ場合、売上ファイルより天候を抽出
		xSql = xSql & "     , TBL_天候.天候"
 	Else
		xSql = xSql & "     , 0 AS 天候"
	End If
	xSql = xSql & "     , 数量"
	xSql = xSql & "     , 数量合計"
	xSql = xSql & "     , 売価金額"
	xSql = xSql & "     , 売価金額合計"
	xSql = xSql & "     , 原価金額"
	xSql = xSql & "     , 原価金額合計"
	xSql = xSql & "     , 売価金額 - 原価金額"
	xSql = xSql & "     , 売価金額合計 - 原価金額合計"
	xSql = xSql & "  FROM (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "             , ﾒﾆｭｰ部門CD"
	xSql = xSql & "             , ﾒﾆｭｰ部門名称"
	xSql = xSql & "             , SUM(数量)     AS 数量"
	xSql = xSql & "             , SUM(売価金額) AS 売価金額"
	xSql = xSql & "             , SUM(原価金額) AS 原価金額"
	xSql = xSql & "          FROM " & xstrJissekiTblNm 
	xSql = xSql & "         WHERE 企業CD = " & apstrLoopKigyoCd
	xSql = xSql & "           AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
	xSql = xSql & "           AND " & xstrDateItemNm & " BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "             , ﾒﾆｭｰ部門CD"
	xSql = xSql & "             , ﾒﾆｭｰ部門名称" 
	xSql = xSql & "       ) WK_ﾒﾆｭｰ"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , SUM(数量)     AS 数量合計"
	xSql = xSql & "             , SUM(売価金額) AS 売価金額合計"
	xSql = xSql & "             , SUM(原価金額) AS 原価金額合計"
	xSql = xSql & "          FROM " & xstrJissekiTblNm
	xSql = xSql & "         WHERE 企業CD = " & apstrLoopKigyoCd
	xSql = xSql & "           AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
	xSql = xSql & "           AND " & xstrDateItemNm & " BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "       ) WK_ﾒﾆｭｰ売上合計"
	xSql = xSql & "    ON WK_ﾒﾆｭｰ.企業CD = WK_ﾒﾆｭｰ売上合計.企業CD"
	xSql = xSql & "   AND WK_ﾒﾆｭｰ.店舗CD = WK_ﾒﾆｭｰ売上合計.店舗CD"
	If (apintReqJyoken = 3) And (apstrReqDateFrom = apstrReqDateTo) Then
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & "      (SELECT A_日別売上F.企業CD"
		xSql = xSql & "            , A_日別売上F.店舗CD"
		xSql = xSql & "            , A_日別売上F.売上日"
		xSql = xSql & "            , A_日別売上F.天候"
		xSql = xSql & "         FROM A_日別売上F"
		xSql = xSql & "        WHERE 売上日 = '" & apstrReqDateFrom & "'"
		xSql = xSql & "      ) TBL_天候"
		xSql = xSql & "   ON WK_ﾒﾆｭｰ.企業CD = TBL_天候.企業CD"
		xSql = xSql & "  AND WK_ﾒﾆｭｰ.店舗CD = TBL_天候.店舗CD"
	End If
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       WK_ﾒﾆｭｰ.企業CD"
	xSql = xSql & "     , WK_ﾒﾆｭｰ.店舗CD"
	xSql = xSql & "     , WK_ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , WK_ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "     , WK_ﾒﾆｭｰ.ﾒﾆｭｰ部門CD"
	xSql = xSql & "     , WK_ﾒﾆｭｰ.ﾒﾆｭｰ部門名称"
	If (apintReqJyoken = 3) And (apstrReqDateFrom = apstrReqDateTo) Then
		xSql = xSql & "     , TBL_天候.天候"
	End If
	xSql = xSql & "     , WK_ﾒﾆｭｰ.数量"
	xSql = xSql & "     , WK_ﾒﾆｭｰ.売価金額"
	xSql = xSql & "     , WK_ﾒﾆｭｰ.原価金額"
	xSql = xSql & "     , WK_ﾒﾆｭｰ売上合計.数量合計"
	xSql = xSql & "     , WK_ﾒﾆｭｰ売上合計.売価金額合計"
	xSql = xSql & "     , WK_ﾒﾆｭｰ売上合計.原価金額合計"
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afInsertWorkDataReport(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar040")
		apintErrCd = 99
		Exit Function
	End If
	
	'正常終了
	afInsertWorkDataReport = True

End Function
%>

<%
Function afInsertWorkDataGrafh()
'************************************************************************
'*  関数名		: Function afInsertWorkDataGrafh() 
'*  版数		: 002
'*  機能概要	: ワークテーブルにレポート表示用のデータを登録
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2004/06/03 Ver 001 版数を001とする  by 山村
'*				: 2010/03/15 Ver 002 SVF化 by 鈴木
'************************************************************************
	Dim xSql
	Dim xSpan
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim xstrJissekiTblNm	'ﾒﾆｭｰ売上ﾃｰﾌﾞﾙ名
	Dim xstrDateItemNm		'検索日付ﾌｨｰﾙﾄﾞ
	Dim xstrZenFrom			'前年実績FROM
	Dim xstrZenTo			'前年実績TO
	
On Error Resume Next
	
	afInsertWorkDataGrafh = False
	
	'使用するファイル名・フィールド名・前年日付を取得
	Select Case apintReqJyoken
		Case 1	'年指定の場合
			xstrJissekiTblNm = "A_月別ﾒﾆｭｰF"
			xstrDateItemNm   = "売上年度"
			xstrZenFrom      = CStr(CLng(apstrReqDateFrom) - 1)
			xstrZenTo        = CStr(CLng(apstrReqDateTo) - 1)
		Case 2	'月指定の場合
			xstrJissekiTblNm = "A_月別ﾒﾆｭｰF"
			xstrDateItemNm   = "売上年月"
			xstrZenFrom      = CStr(CLng(Left(apstrReqDateFrom, 4)) - 1) & Right(apstrReqDateFrom, 3)
			xstrZenTo        = CStr(CLng(Left(apstrReqDateTo, 4)) - 1)   & Right(apstrReqDateTo, 3)
		Case 3	'日指定の場合
			xstrJissekiTblNm = "A_日別ﾒﾆｭｰF"
			xstrDateItemNm   = "売上日"
			xstrZenFrom      = DateAdd("yyyy", -1, apstrReqDateFrom)
			xSpan            = WeekDay(xstrZenFrom) - WeekDay(apstrReqDateFrom)
			If Abs(xSpan) < 4 Then
				xstrZenFrom = DateAdd("d", -xSpan, xstrZenFrom)
			Else
				xstrZenFrom = DateAdd("d", 7 - xSpan, xstrZenFrom)
			End If
			xSpan            = DateDiff("d", apstrReqDateFrom, apstrReqDateTo)
			xstrZenTo        = DateAdd("d", xSpan, xstrZenFrom)
	End Select
		
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	
	'企業、店舗、ﾒﾆｭｰｸﾞﾙｰﾌﾟ、ﾒﾆｭｰ部門別のデータを登録
	xSql = ""
	xSql = xSql & "INSERT INTO SVA_Gﾒﾆｭｰ部門売上"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , ﾒﾆｭｰ部門出力順"
	xSql = xSql & "     , ﾒﾆｭｰ部門名称"
	xSql = xSql & "     , 粗利"
	xSql = xSql & "     , 前年粗利"
	xSql = xSql & "     , 原価"
	xSql = xSql & "     , 前年原価"
	xSql = xSql & "     , 数量"
	xSql = xSql & "     , 前年数量"
	xSql = xSql & "     , 金額"
	xSql = xSql & "     , 前年金額 ) "
    xSql = xSql & "SELECT '" & Session.SessionID & "'"
    xSql = xSql & "     , '" & apstrSysDate & "'"
	xSql = xSql & "     , ROW_NUMBER() OVER (ORDER BY "
	Select Case apintReqSort
		Case 1 'コード順
		Case 2 '数量順
			xSql = xSql & "当年数量 DESC,"
		Case 3 '金額順
			xSql = xSql & "当年金額 DESC,"
		Case 4 '粗利順
			xSql = xSql & "当年金額 - 当年原価 DESC,"
	End Select
	xSql = xSql & "M_店舗.企業CD, M_店舗.店舗CD, WK_当年ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, WK_当年ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, WK_当年ﾒﾆｭｰ.ﾒﾆｭｰ部門CD, WK_当年ﾒﾆｭｰ.ﾒﾆｭｰ部門名称"
	xSql = xSql & "       ) AS ﾒﾆｭｰ部門出力順"
	xSql = xSql & "     , WK_当年ﾒﾆｭｰ.ﾒﾆｭｰ部門名称"
	xSql = xSql & "     , IsNull(当年金額, 0) - IsNull(当年原価, 0)"
	xSql = xSql & "     , IsNull(前年原価, 0) - IsNull(前年原価, 0)" 
	xSql = xSql & "     , IsNull(当年原価, 0)"
	xSql = xSql & "     , IsNull(前年原価, 0)"
	xSql = xSql & "     , IsNull(当年数量, 0)"
	xSql = xSql & "     , IsNull(前年数量, 0)"
	xSql = xSql & "     , IsNull(当年金額, 0)"
	xSql = xSql & "     , IsNull(前年金額, 0)"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "             , ﾒﾆｭｰ部門CD"
	xSql = xSql & "             , ﾒﾆｭｰ部門名称"
	xSql = xSql & "             , SUM(売価金額) AS 当年金額"
	xSql = xSql & "             , SUM(数量)     AS 当年数量"
	xSql = xSql & "             , SUM(原価金額) AS 当年原価"
	xSql = xSql & "          FROM " & xstrJissekiTblNm 
	xSql = xSql & "         WHERE " & xstrDateItemNm & " BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "             , ﾒﾆｭｰ部門CD"
	xSql = xSql & "             , ﾒﾆｭｰ部門名称"
	xSql = xSql & "       ) WK_当年ﾒﾆｭｰ"
	xSql = xSql & "    ON M_店舗.企業CD = WK_当年ﾒﾆｭｰ.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = WK_当年ﾒﾆｭｰ.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "             , ﾒﾆｭｰ部門CD"
	xSql = xSql & "             , ﾒﾆｭｰ部門名称"
	xSql = xSql & "             , SUM(売価金額) 前年金額"
	xSql = xSql & "             , SUM(数量)     前年数量"
	xSql = xSql & "             , SUM(原価金額) 前年原価"
	xSql = xSql & "          FROM " & xstrJissekiTblNm 
	xSql = xSql & "         WHERE " & xstrDateItemNm & " BETWEEN '" & xstrZenFrom & "' AND '" & xstrZenTo & "'"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "             , ﾒﾆｭｰ部門CD"
	xSql = xSql & "             , ﾒﾆｭｰ部門名称"
	xSql = xSql & "       ) WK_前年ﾒﾆｭｰ"
	xSql = xSql & "    ON WK_当年ﾒﾆｭｰ.企業CD         = WK_前年ﾒﾆｭｰ.企業CD"
	xSql = xSql & "   AND WK_当年ﾒﾆｭｰ.店舗CD         = WK_前年ﾒﾆｭｰ.店舗CD"
	xSql = xSql & "   AND WK_当年ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD   = WK_前年ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "   AND WK_当年ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 = WK_前年ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "   AND WK_当年ﾒﾆｭｰ.ﾒﾆｭｰ部門CD     = WK_前年ﾒﾆｭｰ.ﾒﾆｭｰ部門CD"
	xSql = xSql & "   AND WK_当年ﾒﾆｭｰ.ﾒﾆｭｰ部門名称   = WK_前年ﾒﾆｭｰ.ﾒﾆｭｰ部門名称"
	xSql = xSql & " WHERE (   当年金額 Is Not Null OR 当年数量 Is Not Null OR 当年原価 Is Not Null"
	xSql = xSql & "        OR 前年金額 Is Not Null OR 前年数量 Is Not Null OR 前年原価 Is Not Null"
	xSql = xSql & "       )"
	'PGIDごとに抽出条件を変更
	Select Case Right(Session("PROCID"), 1)
		Case "0"	'★通常機能
			xSql = xSql & "  AND M_店舗.企業CD = " & CStr(aplngKigyoCd)
			xSql = xSql & "  AND M_店舗.店舗CD IN (" & apstrReqSelTenpoCSV & ")"
		Case "1","2"	'★ｼﾞｰ/ｻﾞｰ機能
			If apstrReqSelKigyo <> "0" Then
				'企業選択が有る場合
				xSql = xSql & "  AND M_店舗.企業CD = " & apstrReqSelKigyo
			End If
			xSql = xSql & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
			xSql = xSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & apstrReqSelTenpoCSV & ")" 
		Case "3"	'★SVR機能
			xSql = xSql & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
			xSql = xSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & apstrReqSelTenpoCSV & ")"
	End Select
	'SQL実行
	objConn.execute xSql			
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afInsertWorkDataGrafh(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar040")
		apintErrCd = 99
		Exit Function
	End If
	
	'データ存在チェック
	xSql = ""
	xSql = xSql & "SELECT IsNull(SUM(金額) + SUM(前年金額) + SUM(数量) + SUM(前年数量), 0)"
	xSql = xSql & "  FROM SVA_Gﾒﾆｭｰ部門売上"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afInsertWorkDataGrafh(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar040")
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
	
	'構成比を更新
	If apintPrevFlg = 2 Then
		xSql = ""
		xSql = xSql & "UPDATE SVA_Gﾒﾆｭｰ部門売上"
		xSql = xSql & "   SET 金額構成比     = CASE WHEN 金額合計 = 0     THEN 0 ELSE Round((金額 / 金額合計), 4) * 100 END"
		xSql = xSql & "     , 前年金額構成比 = CASE WHEN 前年金額合計 = 0 THEN 0 ELSE Round((前年金額 / 前年金額合計), 4) * 100 END"
		xSql = xSql & "     , 数量構成比     = CASE WHEN 数量合計 = 0     THEN 0 ELSE Round((数量 / 数量合計), 4) * 100 END"
		xSql = xSql & "     , 前年数量構成比 = CASE WHEN 前年数量合計 = 0 THEN 0 ELSE Round((前年数量 / 前年数量合計), 4) * 100 END"
		xSql = xSql & "  FROM SVA_Gﾒﾆｭｰ部門売上"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       (SELECT SESSIONID"
		xSql = xSql & "             , 作成日時"
		xSql = xSql & "             , SUM(金額) AS 金額合計"
		xSql = xSql & "             , SUM(前年金額) AS 前年金額合計"
		xSql = xSql & "             , SUM(数量) AS 数量合計"
		xSql = xSql & "             , SUM(前年数量) AS 前年数量合計"
		xSql = xSql & "          FROM SVA_Gﾒﾆｭｰ部門売上"
		xSql = xSql & "         GROUP BY"
		xSql = xSql & "               SESSIONID"
		xSql = xSql & "             , 作成日時"
		xSql = xSql & "       ) WK_合計"
		xSql = xSql & "    ON SVA_Gﾒﾆｭｰ部門売上.SESSIONID = WK_合計.SESSIONID"
		xSql = xSql & "   AND SVA_Gﾒﾆｭｰ部門売上.作成日時  = WK_合計.作成日時"
		xSql = xSql & " WHERE SVA_Gﾒﾆｭｰ部門売上.SESSIONID = '" & Session.SessionID & "'"
		xSql = xSql & "   AND SVA_Gﾒﾆｭｰ部門売上.作成日時  = '" & apstrSysDate & "'"
		'SQL実行
		objConn.execute xSql			
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "afInsertWorkDataGrafh(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar040")
			apintErrCd = 99
			Exit Function
		End If
		
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'正常終了
	afInsertWorkDataGrafh = True
	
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
'*  更新履歴	: 2010/03/15 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xSql
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM

On Error Resume Next
	
	afUpdateWorkDataDisplayName = False
	
	'帳票表示設定を取得
	If Not cfGetRptDispConf(aplngKigyoCd, Session("wk_BrcCd"), Session("wk_ComType"), "SVA_ﾒﾆｭｰ部門売上", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afUpdateWorkDataDisplayName(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gar040")
		apintErrCd = 99
		Exit Function
	End If
	
	xSql = ""
	xSql = xSql & "UPDATE SVA_ﾒﾆｭｰ部門売上"
	xSql = xSql & "   SET 企業CDL   = " & xstrItemKigyoCD_L
	xSql = xSql & "     , 企業名称L = " & xstrItemKigyoNM_L
	xSql = xSql & "     , 店舗名称  = " & xstrItemTenpoNM
	xSql = xSql & "     , 企業名称R = " & xstrItemKigyoDisp_R
	xSql = xSql & "  FROM SVA_ﾒﾆｭｰ部門売上"
	xSql = xSql & xstrJoinSql
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afUpdateWorkDataDisplayName(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar040")
		apintErrCd = 99
		Exit Function
	End If
	
	'正常終了
	afUpdateWorkDataDisplayName = True
End Function
%>


<%
Function afInsertWorkDataTotal()
'************************************************************************
'*  関数名		: Function afInsertWorkDataTotal() 
'*  版数		: 001
'*  機能概要	: ワークテーブルに合計データを登録する
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2004/05/20 Ver 001 版数を001とする  by 山村
'*				: 2010/03/15 Ver 002 SVF化 by 鈴木
'************************************************************************
	Dim xSql

On Error Resume Next
	
	afInsertWorkDataTotal = False

	'SQL文生成
	xSql = ""
	xSql = xSql & "INSERT INTO SVA_ﾒﾆｭｰ部門売上"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 天候"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "     , ﾒﾆｭｰ部門CD"
	xSql = xSql & "     , ﾒﾆｭｰ部門名称"
	xSql = xSql & "     , 対象日"
	xSql = xSql & "     , 数量"
	xSql = xSql & "     , 合計数量"
	xSql = xSql & "     , 金額"
	xSql = xSql & "     , 合計金額"
	xSql = xSql & "     , 原価"
	xSql = xSql & "     , 合計原価"
	xSql = xSql & "     , 粗利"
	xSql = xSql & "     , 合計粗利 ) "
	xSql = xSql & "SELECT SVA_ﾒﾆｭｰ部門売上.SESSIONID"
	xSql = xSql & "     , SVA_ﾒﾆｭｰ部門売上.作成日時"
	xSql = xSql & "     , 99999999"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , 99999"
	xSql = xSql & "     , 0"
'	xSql = xSql & "     , 天候"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "     , ﾒﾆｭｰ部門CD"
	xSql = xSql & "     , ﾒﾆｭｰ部門名称"
	xSql = xSql & "     ,'" & apstrReqHeader & "'"
'	xSql = xSql & "     , 対象日"
	xSql = xSql & "     , SUM(数量)"
	xSql = xSql & "     , WK_全店計.合計数量"
	xSql = xSql & "     , SUM(金額)"
	xSql = xSql & "     , WK_全店計.合計金額"
	xSql = xSql & "     , SUM(原価)"
	xSql = xSql & "     , WK_全店計.合計原価"
	xSql = xSql & "     , SUM(粗利)"
	xSql = xSql & "     , WK_全店計.合計粗利"
	xSql = xSql & "  FROM SVA_ﾒﾆｭｰ部門売上"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT SESSIONID"
	xSql = xSql & "             , 作成日時"
	xSql = xSql & "             , SUM(金額) 合計金額"
	xSql = xSql & "             , SUM(数量) 合計数量"
	xSql = xSql & "             , SUM(原価) 合計原価"
	xSql = xSql & "             , SUM(粗利) 合計粗利"
	xSql = xSql & "          FROM SVA_ﾒﾆｭｰ部門売上"
	xSql = xSql & "         WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & "           AND 作成日時='" & apstrSysDate & "'"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               SESSIONID"
	xSql = xSql & "             , 作成日時"
	xSql = xSql & "       ) WK_全店計"
	xSql = xSql & "    ON SVA_ﾒﾆｭｰ部門売上.SESSIONID = WK_全店計.SESSIONID"
	xSql = xSql & "   AND SVA_ﾒﾆｭｰ部門売上.作成日時  = WK_全店計.作成日時"
	xSql = xSql & " WHERE SVA_ﾒﾆｭｰ部門売上.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND SVA_ﾒﾆｭｰ部門売上.作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       SVA_ﾒﾆｭｰ部門売上.SESSIONID"
	xSql = xSql & "     , SVA_ﾒﾆｭｰ部門売上.作成日時"
'	xSql = xSql & "     , SVA_ﾒﾆｭｰ部門売上.天候"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "     , ﾒﾆｭｰ部門CD"
	xSql = xSql & "     , ﾒﾆｭｰ部門名称"
'	xSql = xSql & "     , 対象日"
	xSql = xSql & "     , WK_全店計.合計金額"
	xSql = xSql & "     , WK_全店計.合計数量"
	xSql = xSql & "     , WK_全店計.合計原価"
	xSql = xSql & "     , WK_全店計.合計粗利"
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afInsertWorkDataTotal(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar040")
		apintErrCd = 99
		Exit Function
	End If
	
	'正常終了
	afInsertWorkDataTotal = True

End Function
%>


<%
Function afOpenRpt()
'************************************************************************
'*  関数名		: Function afOpenRpt() 
'*  版数		: 002
'*  機能概要	: レポート表示
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2004/05/21 Ver 001 版数を001とする  by 山村
'*				: 2010/03/15 Ver 002 SVF化 by 鈴木
'************************************************************************
	Dim xSql
	Dim xobjSvf

On Error Resume Next
	
	afOpenRpt = False
	
	'抽出SQL作成
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "     , Right('0000000' + Convert(Varchar, 企業CD), 8) + Right('0000' + Convert(Varchar, 店舗CD), 5) AS 改ページキー"
	If apintReqSort = 1 Then
		'出力順がコード順の場合、ﾒﾆｭｰｸﾞﾙｰﾌﾟCD/名称ごとの計を出力する
		xSql = xSql & "     , Right('0000000' + Convert(Varchar, 企業CD), 8) + Right('0000' + Convert(Varchar, 店舗CD), 5) + Right('000' + Convert(Varchar, ﾒﾆｭｰｸﾞﾙｰﾌﾟCD), 4) + ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 AS ﾒﾆｭｰｸﾞﾙｰﾌﾟKEY"
	End If
	xSql = xSql & "  FROM SVA_ﾒﾆｭｰ部門売上"
	xSql = xSql & " WHERE SESSIONID = '" & SESSION.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY "
	Select Case Right(Session("PROCID"), 1)
		Case "2", "3"
			xSql = xSql & "CASE WHEN 企業CD = " & aplngKigyoCd & " THEN 0 ELSE 企業CD END, 店舗CD"
		Case Else
			xSql = xSql & "企業CD, 店舗CD"
	End Select
	Select Case apintReqSort
		Case 1 'コード順
		Case 2 '数量順
			xSql = xSql & ", 数量 DESC"
		Case 3 '金額順
			xSql = xSql & ", 金額 DESC"
		Case 4 '粗利順
			xSql = xSql & ", 粗利 DESC"
	End Select
	xSql = xSql & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, ﾒﾆｭｰ部門CD, ﾒﾆｭｰ部門名称"
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar040")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 0
			Exit Function
	End Select
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	If apintReqSort = 1 Then
		xobjSvf.pLayoutFileName = "gar040_1.xml"
	Else
		xobjSvf.pLayoutFileName = "gar040_2.xml"
	End If
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	Select Case apintReqSort
		Case 1 'コード順
			xobjSvf.AddItemAssign "Text表示順" , "コード順"
		Case 2 '数量順
			xobjSvf.AddItemAssign "Text表示順" , "数量順"
		Case 3 '金額順
			xobjSvf.AddItemAssign "Text表示順" , "金額順"
		Case 4 '粗利順
			xobjSvf.AddItemAssign "Text表示順" , "粗利順"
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
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2004/06/01 Ver 001 版数を001とする  by 山村
'*				: 2010/03/15 Ver 002 SVF化 by 鈴木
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
	xstrTitle = xstrTitle & "ﾒﾆｭｰ部門別売上"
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
	Select Case apintReqSort
		Case 1 'コード順
			xstrTitle = xstrTitle & "(コード順)"
		Case 2 '数量順
			xstrTitle = xstrTitle & "(数量順)"
		Case 3 '金額順
			xstrTitle = xstrTitle & "(金額順)"
		Case 4 '粗利順
			xstrTitle = xstrTitle & "(粗利順)"
	End Select
	
	
	'抽出SQL作成
	xSql = ""
	xSql = xSql & "SELECT *, FLOOR((ﾒﾆｭｰ部門出力順-1)/" & apintGrfRowCnt & ") AS 改ページキー"
	
	If apintPrevFlg = 0 Then
		Select Case apintKbnGrf
			Case 1
				xSql = xSql & ", 金額 AS 表示額, 前年金額 AS 前年表示額, '金額' AS Text表示額, '前年金額' AS Text前年表示額"
			Case 2
				xSql = xSql & ", 原価 AS 表示額, 前年原価 AS 前年表示額, '原価' AS Text表示額, '前年原価' AS Text前年表示額"
			Case 3
				xSql = xSql & ", 粗利 AS 表示額, 前年粗利 AS 前年表示額, '粗利' AS Text表示額, '前年粗利' AS Text前年表示額"
		End Select
	End If
	xSql = xSql & "  FROM SVA_Gﾒﾆｭｰ部門売上"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       ﾒﾆｭｰ部門出力順"
	
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afOpenGrf(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar040")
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
		xobjSvf.pLayoutFileName = "gar040g_1.xml"
	Else
		xobjSvf.pLayoutFileName = "gar040g_2.xml"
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
'*  引数　　　: pErrCd :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/05/18 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xMsg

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
		<font color="red"><b><% = xMsg %></b></font>
	</td>
</tr>
</table>
</body>
</html>
	
<%
End Sub
%>

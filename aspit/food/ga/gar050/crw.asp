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
'*  版数		: 001
'*  機能概要	: レポート表示
'*  備考		:
'*  更新履歴	: 2006/06/09 Ver 6.6.16 検索条件の「業態別」「地区別」に「店舗別」追加
'*              :                       検索条件に「店舗順、金額順、客数順、客単価順」追加 by T.Yoshimura
'*				: 2010/04/16 Ver 10.4.16 SVF化、FCｼﾞｰｻﾞｰ/SVR機能追加、新ﾌｫｰﾏｯﾄ追加 by 鈴木
'************************************************************************
	'■ 定数宣言
	'店舗データ取得時の配列インデックス
	Const P_IDX_GYOTAI_CD     = 0     '業態CD
	Const P_IDX_GYOTAI_NM     = 1     '業態名称
	Const P_IDX_TENPO_CD      = 2     '店舗CD
	Const P_IDX_TENPO_NM      = 3     '店舗名称
	Const P_IDX_URI_Y         = 4     '売上予算
	Const P_IDX_URI_J         = 5     '売上実績
	Const P_IDX_ZEN_URI_J     = 6     '前年実績
	Const P_IDX_SIIRE         = 7     '仕入
	Const P_IDX_ARARI         = 8     '標準粗利
	Const P_IDX_KYAKU         = 9     '客数
	Const P_IDX_ZEN_KYAKU     = 10    '前年客数
	Const P_IDX_KENSU         = 11    '件数
	Const P_IDX_JINKEN        = 12    '人件費
	Const P_IDX_WORK_Y        = 13    '予定労働時間
	Const P_IDX_WORK_J        = 14    '実労働時間
	Const P_IDX_ZEN_WORK_J    = 15    '前年実労働時間
	Const P_IDX_K_URI_Y       = 16    '既存売上予算
	Const P_IDX_K_URI_J       = 17    '既存売上実績
	Const P_IDX_K_ZEN_URI_J   = 18    '既存前年実績
	Const P_IDX_K_SIIRE       = 19    '既存仕入
	Const P_IDX_K_ARARI       = 20    '既存標準粗利
	Const P_IDX_K_KAYKU       = 21    '既存客数
	Const P_IDX_K_ZEN_KYAKU   = 22    '既存前年客数
	Const P_IDX_K_KENSU       = 23    '既存件数
	Const P_IDX_K_JINKEN      = 24    '既存人件費
	Const P_IDX_K_WORK_Y      = 25    '既存予定労働時間
	Const P_IDX_K_WORK_J      = 26    '既存実労働時間
	Const P_IDX_K_ZEN_WORK_J  = 27    '既存前年実労働時間
	Const P_IDX_R_URI_Y       = 28    '累計売上予算
	Const P_IDX_R_URI_J       = 29    '累計売上実績
	Const P_IDX_R_ZEN_URI_J   = 30    '累計前年実績
	Const P_IDX_R_SIIRE       = 31    '累計仕入
	Const P_IDX_R_ARARI       = 32    '累計標準粗利
	Const P_IDX_R_KAYKU       = 33    '累計客数
	Const P_IDX_R_ZEN_KYAKU   = 34    '累計前年客数
	Const P_IDX_R_KENSU       = 35    '累計件数
	Const P_IDX_R_JINKEN      = 36    '累計人件費
	Const P_IDX_R_WORK_Y      = 37    '累計予定労働時間
	Const P_IDX_R_WORK_J      = 38    '累計実労働時間
	Const P_IDX_R_ZEN_WORK_J  = 39    '累計前年実労働時間
	Const P_IDX_KR_URI_Y      = 40    '既存累計売上予算
	Const P_IDX_KR_URI_J      = 41    '既存累計売上実績
	Const P_IDX_KR_ZEN_URI_J  = 42    '既存累計前年実績
	Const P_IDX_KR_SIIRE      = 43    '既存累計仕入
	Const P_IDX_KR_ARARI      = 44    '既存累計標準粗利
	Const P_IDX_KR_KAYKU      = 45    '既存累計客数
	Const P_IDX_KR_ZEN_KYAKU  = 46    '既存累計前年客数
	Const P_IDX_KR_KENSU      = 47    '既存累計件数
	Const P_IDX_KR_JINKEN     = 48    '既存累計人件費
	Const P_IDX_KR_WORK_Y     = 49    '既存累計予定労働時間
	Const P_IDX_KR_WORK_J     = 50    '既存累計実労働時間
	Const P_IDX_KR_ZEN_WORK_J = 51    '既存累計前年実労働時間
	Const P_IDX_SEKISU        = 52    '席数
	Const P_IDX_NEW_FLG       = 53    '新店ﾌﾗｸﾞ
	Const P_IDX_START_DATE    = 54    '開始日
	Const P_IDX_END_DATE      = 55    '終了日

	'■ 変数宣言
	Dim apintErrCd				'エラーコード
	Dim aplngLogonKigyoCd		'ﾛｸﾞｵﾝ企業CD
	Dim apstrSessionID			'SESSIONID
	Dim apstrSysDate			'システム日付(帳票作成日付)
	Dim apstrProcIdExtention	'処理IDの末尾(0:通常機能 1:FCｼﾞｰ機能 2:FCｻﾞｰ機能 3SVR機能)
	'前画面入力値
	Dim apintReqSort			'検索条件(1:業態別 2:地区別 3:店舗別)
	Dim apintReqJyoken			'出力条件(1:年度 2:月度 3:日(同日) 4:日(同曜日))
	Dim apintReqSequence		'出力順(1:店舗順 2:金額順 3:客数順 4:客単価順)
	Dim apstrReqUriage			'表示金額(1:純売上 2:総売上)
	Dim apintReqRuikei			'累計表示(1:有 0:無)
	Dim apintReqKizon			'既存店合計(0:不要 1:店舗単位除外 2:日付単位除外)
	Dim apintFormat				'出力ﾌｫｰﾏｯﾄ(0:No.1 1:No.2)
	Dim apblnGenkaIncludeTax	'原価税込ﾌﾗｸﾞ(True:税込み False:税込みではない)
	Dim apstrReqSelKigyoCd		'選択企業CD(0:選択無し その他:選択企業CD)
	Dim apstrReqSelTenpoCd		'選択店舗CD(NOSELECT:選択なし、その他:選択店舗CDのCSV)
	'企業ループ処理用変数
	Dim apstrLoopKigyoCd		'処理対象企業CD
	Dim apstrLoopKigyoNM		'処理対象企業略称
	Dim apintLoopKessanD		'  決算日
	Dim apintLoopKessanM		'  決算月
	Dim apintLoopNendoFlg		'  年度ﾌﾗｸﾞ
	Dim apintLoopGetudoFlg		'  月度ﾌﾗｸﾞ
	Dim apintLoopKintaiKbn		'  勤怠予定区分(0:勤怠ｱｯﾌﾟﾛｰﾄﾞ,1:ｼﾌﾄ)
	Dim apstrLoopDateFrom		'対象日FROM
	Dim apstrLoopDateTo			'対象日TO
	Dim apstrLoopRuikeiDateF	'対象日累計FROM
	Dim apstrLoopRuikeiDateT	'対象日累計TO
	Dim apstrLoopHeader			'対象日ﾍｯﾀﾞ
	Dim apstrYoubi				'対象日ﾍｯﾀﾞ(曜日)
	'表示判断用変数
	Dim apblnFlgDispDateRange	'日付範囲表示フラグ
	Dim apblnFlgDispRuikei		'累計指定フラグ
	Dim apblnFlgDispGokei		'合計表示フラグ
	Dim apWk_DateF
	Dim apWk_DateT
	Dim apWk_RuiDateF
	Dim apWk_RuiDateT
	
	
	Dim apintZennenKbn			'前年実績表示ﾌﾗｸﾞ(0:非表示 1:表示)
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script language="javascript">
<!--

// ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn()
{
	parent.fraCommand.imgPreview.disabled=false;
	parent.fraCommand.imgPreview.src="../images/preview.gif";
}

//-->
</script>
<%
	'主処理
	Call asMain

	'******* 進捗バー 異常終了対応 *******
	Call csClsPGSTATUS()
%>

<%
Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : ﾒｲﾝ処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2004/06/04 Ver 001 版数を001とする  by 山村
'*              : 2006/06/16 Ver 6.6.16 検索条件の「業態別」「地区別」に「店舗別」追加
'*                                      検索条件に「店舗順、金額順、客数順、客単価順」追加 by T.Yoshimura
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xarrKigyoDataTbl()
	Dim xintKigyoDataCnt

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionChk Then Exit Sub

	'******* 進捗バー 初期化 *******
	apcntStatus = 20
	Call csSetPGSTATUS_H()
	
	
	'----------------------------------------------
	'　セッション/システム値を取得、変数初期化
	'----------------------------------------------
	aplngLogonKigyoCd     = CLng(Trim(CStr(Session("Wk_ComCd"))))
	apstrSessionID        = Session.SessionID
	apstrSysDate          = cfSetDatetime()
	apblnFlgDispDateRange = True
	apblnFlgDispGokei     = False
	apWk_DateF            = ""
	apWk_DateT            = ""
	apWk_RuiDateF         = ""
	apWk_RuiDateT         = ""
	
	'----------------------------------------------
	'　前画面からの引継値を取得
	'----------------------------------------------
	apstrProcIdExtention = Trim(CStr(Request("hidProcId")))
	apintReqSort         = CInt(Trim(CStr(Request("hidSort"))))
	apintReqJyoken       = CInt(Trim(CStr(Request("hidJyoken"))))
	apintReqSequence     = CInt(Trim(CStr(Request("hidSequence"))))
	apstrReqUriage		 = CStr(CInt(Trim(CStr(Request("hidUriage")))))
	apintReqRuikei       = CInt(Trim(CStr(Request("hidRuikei"))))
	apintReqKizon        = CInt(Trim(CStr(Request("hidKizon"))))
	apintFormat          = CInt(Trim(CStr(Request("hidFormat"))))
	apblnGenkaIncludeTax = Trim(CStr(Request("chkFormat"))) = "on"
	apstrReqSelKigyoCd   = Replace(CStr(Request("selKigyoList")), " ", "")
	apstrReqSelTenpoCd   = Replace(CStr(Request("selTenpoList")), " ", "")
	'企業選択無しの場合、合計表示ﾌﾗｸﾞを立てる
	If apstrReqSelKigyoCd = "0" Then
		apblnFlgDispGokei = True
	End If
	'店舗選択無しの場合、全店舗分のCSV文字列を取得する
	If InStr(apstrReqSelTenpoCd, "NOSELECT") <> 0 Then
		If Not cfGetTenpoCSV(aplngLogonKigyoCd, Session("LogonId"), 0, apstrProcIdExtention, apstrReqSelTenpoCd, True, True, "", True) Then
			Call csOutputLogTxt(err.number, "asMain(crw.asp):店舗CSV取得ｴﾗｰ", "Error", "gar050")
			apintErrCd = 99
			Call asErrorHTML()
			Exit Sub
		End If
	Else
		'各コードをｼﾝｸﾞﾙｸｫｰﾄで囲う(SQL実行時のｵｰﾊﾞｰﾌﾛｰ回避のため)
		apstrReqSelTenpoCd = "'" & Replace(apstrReqSelTenpoCd, ",", "','") & "'"
		'店舗選択ありの場合、総合計を出力しない
		apblnFlgDispGokei = False
	End If
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	'累計表示フラグを設定
	apblnFlgDispRuikei = (apintReqRuikei = 1)
	
	
	'----------------------------------------------
	'　DB接続
	'----------------------------------------------
	If Not cfConnectDatabase Then
		Call csOutputLogTxt(err.number, "asMain(crw.asp):DB接続ｴﾗｰ(" & err.Description & ")" , "Error", "gar050")
		apintErrCd = 99
		Call asErrorHTML()
		Exit Sub
	End If
	
	'操作監視履歴(検索開始)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteLog(False, apstrSysDate)
	End If
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'----------------------------------------------
	'　表示対象企業データ取得
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       M_企業.企業CD"
	xSql = xSql & "     , 企業略称"
	xSql = xSql & "     , 決算日"
	xSql = xSql & "     , 決算月"
	xSql = xSql & "     , 月度ﾌﾗｸﾞ"
	xSql = xSql & "     , 年度ﾌﾗｸﾞ"
	xSql = xSql & "     , IsNull(勤怠予定出力区分,0)"
	xSql = xSql & "  FROM M_企業"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_企業修正"
    xSql = xSql & "    ON M_企業.企業CD = M_企業修正.企業CD"
    xSql = xSql & " INNER JOIN"
    xSql = xSql & "       M_店舗"
    xSql = xSql & "    ON M_企業.企業CD = M_店舗.企業CD"
    xSql = xSql & " WHERE 1 = 1"
    If apstrReqSelKigyoCd <> "0" Then
		xSql = xSql & "   AND M_企業.企業CD = " & apstrReqSelKigyoCd
    End If
    If apstrProcIdExtention = "0" Then
		xSql = xSql & "   AND M_店舗.店舗CD IN (" & apstrReqSelTenpoCd & ")"
    Else
		xSql = xSql & "   AND Right('0000000' + Convert(Varchar,M_店舗.企業CD), 8)"
		xSql = xSql & "       + Right('000' + Convert(Varchar,M_店舗.店舗CD), 4) IN (" & apstrReqSelTenpoCd & ")"
    End If
    'SQL実行
	Select Case cfMkArraySearchData(xSql, xintKigyoDataCnt, xarrKigyoDataTbl, False)	
		Case SQL_NG
			Call csOutputLogTxt(err.number, "asMain(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
			apintErrCd = 99
			Call asErrorHTML()
			Call cfCloseDatabase
			Exit Sub
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintErrCd = 1
			Call asErrorHTML()
			Call cfCloseDatabase
			Exit Sub
	End Select	
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'----------------------------------------------
	'　表示対象企業分ループ処理
	'----------------------------------------------
	For xIdx = 0 To xintKigyoDataCnt - 1
		
		'ループ処理用変数に値をセット
		apstrLoopKigyoCd   = xarrKigyoDataTbl(0,xIdx)
		apstrLoopKigyoNM   = xarrKigyoDataTbl(1,xIdx)
		apintLoopKessanD   = CInt(xarrKigyoDataTbl(2,xIdx))
		apintLoopKessanM   = CInt(xarrKigyoDataTbl(3,xIdx))
		apintLoopNendoFlg  = CInt(xarrKigyoDataTbl(5,xIdx))
		apintLoopGetudoFlg = CInt(xarrKigyoDataTbl(4,xIdx))
		apintLoopKintaiKbn = CInt(xarrKigyoDataTbl(6,xIdx))
		
		'日付データを取得
		Call asGetHiduke
		
		'明細(店舗別)データの登録
		If Not afInsertMeisaiWorkData() Then
			Call asErrorHTML()
			Call cfCloseDatabase
			Exit Sub
		End If
		
		'******* 進捗バー +1 *******
		Call csSetPGSTATUS_Bar(1)
			
	Next
	
	
	'----------------------------------------------
	'　ワークデータを更新
	'----------------------------------------------
	If Not afUpdateWorkData() Then
		Call asErrorHTML()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'----------------------------------------------
	'　帳票出力処理実行
	'----------------------------------------------
	If Not afOpenRpt() Then
		Call asErrorHTML()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'DB接続解除
	Call cfCloseDatabase

End Sub
%>

<%
Sub asGetHiduke
'************************************************************************
'*  関数名      : Sub asGetHiduke()
'*  版数        : 001
'*  機能概要    : 対象日付・累積日付ｹﾞｯﾄ
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/07/30 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim xstrY_From	'前画面選択年From
	Dim xstrM_From	'前画面選択月From
	Dim xstrD_From	'前画面選択日From
	Dim xstrY_To	'前画面選択年To
	Dim xstrM_To	'前画面選択月To
	Dim xstrD_To	'前画面選択日To
	Dim xstrTemp
	Dim xFrom
	Dim xTo
	Dim xTemp
	Dim xWk_KessanM			'決算月

	xstrY_From  = Request("TaisyoFrom_Year")
	xstrM_From  = Request("TaisyoFrom_Month")
	xstrD_From  = Request("TaisyoFrom_Day")
	xstrY_To    = Request("TaisyoTo_Year")
	xstrM_To    = Request("TaisyoTo_Month")
	xstrD_To    = Request("TaisyoTo_Day")
	
	apintZennenKbn = 1	'初期化
	
	Select Case apintReqJyoken
		Case 1	'年度指定
			'対象期間FROM/TO
			apstrLoopDateFrom = xstrY_From 
			apstrLoopDateTo   = xstrY_To
			Call csChangeNendo(apstrLoopDateFrom ,Right("0" & apintLoopKessanM, 2), Right("0" & apintLoopKessanD, 2), apintLoopNendoFlg, apintLoopGetudoFlg, xFrom, xTemp)
			Call csChangeNendo(apstrLoopDateTo   ,Right("0" & apintLoopKessanM, 2), Right("0" & apintLoopKessanD, 2), apintLoopNendoFlg, apintLoopGetudoFlg, xTemp, xTo)
			
			'前年実績、比率表示
			If xFrom <= Format(Dateadd("yyyy", -1, xTo), "yyyy/mm/dd") Then
				apintZennenKbn = 0
			End If
			
			'対象日付が企業間で異なる場合、日付範囲を表示しない
			If apWk_DateF <> "" Then
				If apblnFlgDispDateRange Then
					apblnFlgDispDateRange = ((apWk_DateF = xFrom) And (apWk_DateT = xTo))
				End If
			End If
			
			'ヘッダ表示文字列を設定
			apstrLoopHeader = ""
			apstrLoopHeader = apstrLoopHeader & apstrLoopDateFrom & "年度 ～ "
			apstrLoopHeader = apstrLoopHeader & apstrLoopDateTo   & "年度　　"
			If apblnFlgDispDateRange Then
				apstrLoopHeader = apstrLoopHeader & Left(xFrom,4) & "年" & Mid(xFrom,6,2) & "月" & Right(xFrom,2) & "日 ～ "
				apstrLoopHeader = apstrLoopHeader & Left(xTo,4)   & "年" & Mid(xTo,6,2)   & "月" & Right(xTo,2)   & "日"
			End If
			
			'累計表示無し
			apblnFlgDispRuikei = False
		
		Case 2	'月度指定
			'対象期間FROM/TO
			apstrLoopDateFrom = xstrY_From & "/" & xstrM_From
			apstrLoopDateTo   = xstrY_To   & "/" & xstrM_To
			Call csGetGetudoDate(apstrLoopDateFrom, Right("0" & apintLoopKessanD, 2), apintLoopGetudoFlg, xFrom, xTemp)
			Call csGetGetudoDate(apstrLoopDateTo  , Right("0" & apintLoopKessanD, 2), apintLoopGetudoFlg, xTemp, xTo)
			
			'前年実績、比率表示
			If xFrom <= Format(Dateadd("yyyy", -1, xTo), "yyyy/mm/dd") Then
				apintZennenKbn = 0
			End If
			
			xWk_KessanM = apintLoopKessanM + 1
			If (xWk_KessanM = 13) Then
				xWk_KessanM  = "01"
			Else
				xWk_KessanM = Right("00" & xWk_KessanM, 2)
			End If
			
			'累計表示フラグ設定
			If apblnFlgDispRuikei Then
				If (cfGetNendo(apstrLoopDateFrom, Right("0" & apintLoopKessanM,2), apintLoopNendoFlg) <> cfGetNendo(apstrLoopDateTo, Right("0" & apintLoopKessanM, 2), apintLoopNendoFlg)) Then
					apblnFlgDispRuikei = False
				End If
			End If
			
			'累計対象日FROM/TO
			If (apintLoopKessanM < CInt(xstrM_From)) Or (apintLoopKessanM = 12) Then
				apstrLoopRuikeiDateF = xstrY_From & "/" & xWk_KessanM
			Else
				apstrLoopRuikeiDateF = CStr(CInt(xstrY_From) - 1) & "/" & xWk_KessanM
			End If
			apstrLoopRuikeiDateT = xstrY_To & "/" & xstrM_To
			
			'対象日付が企業間で異なる場合、日付範囲を表示しない
			If apWk_DateF <> "" Then
				If apblnFlgDispDateRange Then
					apblnFlgDispDateRange = ((apWk_DateF = xFrom) And (apWk_DateT = xTo))
				End If
			End If
	
			'ヘッダ表示文字列を設定
			apstrLoopHeader = ""
			apstrLoopHeader = apstrLoopHeader & Left(apstrLoopDateFrom,4) & "年" & Mid(apstrLoopDateFrom, 6, 2) & "月度 ～ "
			apstrLoopHeader = apstrLoopHeader & Left(apstrLoopDateTo,4)   & "年" & Mid(apstrLoopDateTo  , 6, 2) & "月度　　"
			If apblnFlgDispDateRange Then
				apstrLoopHeader = apstrLoopHeader & Left(xFrom,4) & "年" & Mid(xFrom,6,2) & "月" & Right(xFrom,2) & "日 ～ "
				apstrLoopHeader = apstrLoopHeader & Left(xTo,4)   & "年" & Mid(xTo,6,2)   & "月" & Right(xTo,2)   & "日"
			End If
			
		Case 3, 4	'日指定
			'対象日FROM/TO
			apstrLoopDateFrom = xstrY_From & "/" & xstrM_From & "/" & xstrD_From
			apstrLoopDateTo   = xstrY_To   & "/" & xstrM_To   & "/" & xstrD_To

			xFrom = cfChangeNengetudo(apstrLoopDateFrom, apintLoopKessanM, Right("0" & apintLoopKessanD, 2), apintLoopNendoFlg, apintLoopGetudoFlg)
			xTo   = cfChangeNengetudo(apstrLoopDateTo  , apintLoopKessanM, Right("0" & apintLoopKessanD, 2), apintLoopNendoFlg, apintLoopGetudoFlg)

			'前年実績、比率表示
			If apstrLoopDateFrom <= Format(Dateadd("yyyy", -1, apstrLoopDateTo), "yyyy/mm/dd") Then
				apintZennenKbn = 0
			End If

			'累計表示フラグ設定
			If apblnFlgDispRuikei Then
				If (xFrom <> xTo) Then
					apblnFlgDispRuikei = False
				End If
			End If
			
			'累計対象日FROM/TO
			If (apintLoopKessanD = 99) Then
				apstrLoopRuikeiDateF = left(apstrLoopDateFrom,8) & "01"
			Else
				If (Right(apstrLoopDateFrom,2) > Right("00" & apintLoopKessanD, 2)) Then
					apstrLoopRuikeiDateF = Left(apstrLoopDateFrom, 8) & Right("00" & apintLoopKessanD, 2)
					apstrLoopRuikeiDateF = Left(apstrLoopDateFrom, 8) & Right("00" & DatePart("d", DateAdd("d", 1, apstrLoopRuikeiDateF)), 2)			
				Else
					apstrLoopRuikeiDateF = Left(apstrLoopDateFrom, 8) & Right("00" & apintLoopKessanD,2)
					apstrLoopRuikeiDateF = Left(apstrLoopDateFrom, 8) & Right("00" & DatePart("d", DateAdd("d", 1, apstrLoopRuikeiDateF)), 2)
					apstrLoopRuikeiDateF = DatePart("yyyy", DateAdd("m", -1, apstrLoopRuikeiDateF)) & "/" & Right("00" & DatePart("m", DateAdd("m", -1, apstrLoopRuikeiDateF)), 2) & "/" & Right(apstrLoopRuikeiDateF, 2)
				End If
			End If
			apstrLoopRuikeiDateT = xstrY_To & "/" & xstrM_To & "/" & xstrD_To
			
			'ヘッダ表示文字列を設定
			apstrLoopHeader = ""
			If apstrLoopDateFrom = apstrLoopDateTo Then
				'FROM～TOが同じ日は、天候も表示する
				apstrLoopHeader = Left(apstrLoopDateFrom, 4) & "年" & Mid(apstrLoopDateFrom, 6, 2) & "月" & Right(apstrLoopDateFrom, 2) & "日"
			Else
				apstrLoopHeader = apstrLoopHeader & Left(apstrLoopDateFrom,4) & "年" & Mid(apstrLoopDateFrom,6,2) & "月" & Right(apstrLoopDateFrom,2) & "日 ～ "
				apstrLoopHeader = apstrLoopHeader & Left(apstrLoopDateTo,4)   & "年" & Mid(apstrLoopDateTo,6,2)   & "月" & Right(apstrLoopDateTo,2)   & "日"
			End If
			
			xFrom = apstrLoopDateFrom
			xTo   = apstrLoopDateTo
	End Select
	
	'対象日付が企業間で異なる場合、合計を出力しない
	If apWk_DateF <> "" Then
		If (apWk_DateF <> xFrom Or apWk_DateT <> xTo) Or _
				((apWk_RuiDateF <> apstrLoopRuikeiDateF Or apWk_RuiDateT <> apstrLoopRuikeiDateT) And apblnFlgDispRuikei) Then
			apblnFlgDispGokei = False
		End If
	End If
	
	apWk_DateF		= xFrom
	apWk_DateT		= xTo
	apWk_RuiDateF	= apstrLoopRuikeiDateF
	apWk_RuiDateT   = apstrLoopRuikeiDateT
	
End Sub
%>

<%
Function afInsertMeisaiWorkData()
'************************************************************************
'*  関数名      : afInsertMeisaiWorkData()
'*  版数        : 001
'*  機能概要    : 明細(店舗別)データ取得
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : 2003/11/20 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xTemp
	Dim xTenpoLoop			'INDEX
	Dim xCol				'INDEX
	Dim xTempTbl()			'Temp配列
	Dim xarrTenpoDataTbl()	'店舗データ
	'検索開始・終了日変数
	Dim xstrTenpoDateFrom	'新店判断開始日
	Dim xstrTenpoDateTo		'閉店判断終了日
	Dim xstrZenJskDateFrom	'前年実績検索開始日
	Dim xstrZenJskDateTo	'前年実績検索終了日
	Dim xstrZenRuiDateFrom	'前年累計検索開始日
	Dim xstrZenRuiDateTo	'前年累計検索終了日
	Dim xstrDateFrom		'検索開始日(年月日 or 年月)
	Dim xstrDateTo			'検索終了日(年月日 or 年月)
	Dim xstrWorkDateFrom	'勤怠予定検索開始日
	Dim xstrWorkDateTo		'勤怠予定検索終了日
	Dim xstrWorkRuiDateFrom	'勤怠予定累計検索開始日
	Dim xstrWorkRuiDateTo	'勤怠予定累計検索終了日
	'消費税情報保持変数
	Dim xstrNewTaxStartDate	'新消費税開始日
	Dim xstrOldTaxStartDate	'旧消費税開始日
	Dim xstrNewTaxRate		'新消費税率
	Dim xstrOldTaxRate		'旧消費税率
	'SQL生成用変数
	Dim xSql
	Dim xSqlTemp			'一時保存用のSQL
	Dim xSqlTenpo			'店舗絞込みSQL
	Dim xSqlTable			'テーブル名称(日別 or 月別)
	Dim xSqlItem			'検索項目(売上日 or 売上年月)
	Dim xSqlUriage			'表示金額(純売上 or 総売上)
	
	
	afInsertMeisaiWorkData = False
	
	
	'-------------------------------------------------
	' 店舗絞込み用のｻﾌﾞｸｴﾘを準備
	'-------------------------------------------------
	xSqlTenpo = ""
	xSqlTenpo = xSqlTenpo & " (SELECT *"
	xSqlTenpo = xSqlTenpo & "    FROM M_店舗"
	xSqlTenpo = xSqlTenpo & "   WHERE 企業CD = " & apstrLoopKigyoCd
	If apstrProcIdExtention = "0" Then
		xSqlTenpo = xSqlTenpo & "   AND 店舗CD IN (" & apstrReqSelTenpoCd & ")"
    Else
		xSqlTenpo = xSqlTenpo & "   AND Right('0000000' + Convert(Varchar,企業CD), 8)"
		xSqlTenpo = xSqlTenpo & "       + Right('000' + Convert(Varchar,店舗CD), 4) IN (" & apstrReqSelTenpoCd & ")"
    End If
	xSqlTenpo = xSqlTenpo & " ) M_店舗 "
	
	
	'-------------------------------------------------
	' 出力条件別に変数を設定
	'-------------------------------------------------
	Select Case apintReqJyoken
		Case 1		'年度
			Call csChangeNendo(apstrLoopDateFrom-1, Right("0" & apintLoopKessanM,2), Right("0" & apintLoopKessanD,2), apintLoopNendoFlg, apintLoopGetudoFlg, xstrTenpoDateFrom, xTemp)
			Call csChangeNendo(apstrLoopDateFrom,   Right("0" & apintLoopKessanM,2), Right("0" & apintLoopKessanD,2), apintLoopNendoFlg, apintLoopGetudoFlg, xstrWorkDateFrom, xTemp)
			Call csChangeNendo(apstrLoopDateTo,     Right("0" & apintLoopKessanM,2), Right("0" & apintLoopKessanD,2), apintLoopNendoFlg, apintLoopGetudoFlg, xTemp, xstrTenpoDateTo)
			Call csGetGetudo(xstrWorkDateFrom, apintLoopKessanD, apintLoopGetudoFlg, xstrDateFrom)
			Call csGetGetudo(xstrTenpoDateTo,    apintLoopKessanD, apintLoopGetudoFlg, xstrDateTo)
			xstrWorkDateTo = xstrTenpoDateTo
			xstrZenJskDateFrom = Format(DateAdd("yyyy", -1, xstrDateFrom), "yyyy/mm")
			xstrZenJskDateTo   = Format(DateAdd("yyyy", -1, xstrDateTo), "yyyy/mm")
			xSqlTable = "月別"
			xSqlItem  = "売上年月"
		Case 2		'年月度
			xstrZenRuiDateFrom = Left(CStr(DateAdd("yyyy", -1, apstrLoopRuikeiDateF)), 7)
			xstrZenRuiDateTo   = Left(CStr(DateAdd("yyyy", -1, apstrLoopRuikeiDateT)), 7)
			xstrDateFrom = apstrLoopDateFrom
			xstrDateTo   = apstrLoopDateTo
			Call csGetGetudoDate(xstrZenRuiDateFrom, Right("0" & apintLoopKessanD,2), apintLoopGetudoFlg, xstrTenpoDateFrom, xTemp)
			Call csGetGetudoDate(xstrDateFrom,       Right("0" & apintLoopKessanD,2), apintLoopGetudoFlg, xstrWorkDateFrom, xTemp)
			Call csGetGetudoDate(xstrDateTo,         Right("0" & apintLoopKessanD,2), apintLoopGetudoFlg, xTemp, xstrTenpoDateTo)
			xstrWorkDateTo = xstrTenpoDateTo
			Call csGetGetudoDate(apstrLoopRuikeiDateF, Right("0" & apintLoopKessanD,2), apintLoopGetudoFlg, xstrWorkRuiDateFrom, xTemp)
			xstrWorkRuiDateTo = xstrTenpoDateTo
			xstrZenJskDateFrom = Format(DateAdd("yyyy", -1, xstrDateFrom), "yyyy/mm")
			xstrZenJskDateTo   = Format(DateAdd("yyyy", -1, xstrDateTo), "yyyy/mm")
			xSqlTable = "月別"
			xSqlItem  = "売上年月"
		Case Else	'年月日
			xstrZenJskDateFrom  = afSetDate(apstrLoopDateFrom, -1)
			xstrZenJskDateTo    = Format(Dateadd("d", DateDiff("d", apstrLoopDateFrom, apstrLoopDateTo), xstrZenJskDateFrom), "yyyy/mm/dd")
			xstrZenRuiDateFrom  = afSetDate(apstrLoopRuikeiDateF, -1)
			xstrZenRuiDateTo    = Format(Dateadd("d", DateDiff("d", apstrLoopRuikeiDateF, apstrLoopRuikeiDateT), xstrZenRuiDateFrom), "yyyy/mm/dd")
			xstrDateFrom        = apstrLoopDateFrom
			xstrDateTo          = apstrLoopDateTo
			xstrTenpoDateFrom   = xstrZenRuiDateFrom
			xstrTenpoDateTo     = apstrLoopRuikeiDateT
			xstrWorkDateFrom    = apstrLoopDateFrom
			xstrWorkDateTo      = apstrLoopDateTo
			xstrWorkRuiDateFrom = apstrLoopRuikeiDateF
			xstrWorkRuiDateTo   = apstrLoopRuikeiDateT
			xSqlTable = "日別"
			xSqlItem  = "売上日"
	End Select

	'-------------------------------------------------
	' 表示金額を設定
	'-------------------------------------------------
	If apstrReqUriage = "2" Then
		xSqlUriage = "総売上"
	Else
		xSqlUriage = "純売上"
	End If
	
	'-------------------------------------------------
	' 消費税情報を取得
	'-------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT 新消費税開始日"
	xSql = xSql & "     , 旧消費税開始日"
	xSql = xSql & "     , 新消費税率"
	xSql = xSql & "     , 旧消費税率"
	xSql = xSql & "  FROM M_ｺﾝﾄﾛｰﾙ"
	xSql = xSql & " WHERE ID = 1"
	Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):ｺﾝﾄﾛｰﾙﾏｽﾀ取得ｴﾗｰ【SQL】" & xSql, "Error", "gar050")
			Exit Function
	End Select
	xstrNewTaxStartDate = xTempTbl(0, 0)
	xstrOldTaxStartDate = xTempTbl(1, 0)
	xstrNewTaxRate      = xTempTbl(2, 0)
	xstrOldTaxRate      = xTempTbl(3, 0)
	
	
	'-------------------------------------------------
	' M_店舗から店舗別情報を取得
	'-------------------------------------------------
	xSql = ""
	Select Case apintReqSort
		Case 1
			xSql = xSql & "SELECT M_店舗.業態CD"	'0
			xSql = xSql & "     , M_業態.業態名称"	'1
		Case 2
			xSql = xSql & "SELECT M_店舗.地区CD"	'0
			xSql = xSql & "     , M_地区.地区名称"	'1
		Case Else
			xSql = xSql & "SELECT 'NULL'"			'0
			xSql = xSql & "     , 'NULL'"			'1
	End Select
	xSql = xSql & "     , M_店舗.店舗CD"	'2
	If apstrProcIdExtention = "3" Then
		'SVR機能時、店舗名称に企業略称を付加する
		xSql = xSql & "     , M_店舗.店舗名称 + '(' + M_企業.企業略称 + ')'"	'3
	Else
		xSql = xSql & "     , M_店舗.店舗名称"	'3
	End If
	'実績数値を後で配列にセットする
	For xCol = 4 To 51
		xSql = xSql & ", 0"
	Next
	xSql = xSql & "     , M_店舗.席数"	'52
	xSql = xSql & "     , CASE WHEN     IsNull(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'') <= '" & xstrTenpoDateFrom & "'"
	xSql = xSql & "                 AND IsNull(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'9999/99/99') >= '" & xstrTenpoDateTo & "'"
	xSql = xSql & "            THEN 0 ELSE 1 END"	'53
	xSql = xSql & "     , M_店舗詳細.ASPITﾃﾞｰﾀ開始日付"	'54
	xSql = xSql & "     , M_店舗詳細.ASPITﾃﾞｰﾀ終了日付"	'55
	xSql = xSql & "  FROM " & xSqlTenpo
	Select Case apintReqSort
		Case 1
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       M_業態"
			xSql = xSql & "    ON M_店舗.企業CD = M_業態.企業CD"
			xSql = xSql & "   AND M_店舗.業態CD = M_業態.業態CD"
		Case 2
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       M_地区"
			xSql = xSql & "    ON M_店舗.企業CD = M_地区.企業CD"
			xSql = xSql & "   AND M_店舗.地区CD = M_地区.地区CD"
	End Select
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	If apstrProcIdExtention = "3" Then
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_企業"
		xSql = xSql & "    ON M_店舗.企業CD = M_企業.企業CD"
	End If
	xSql = xSql & " WHERE M_店舗.企業CD = " & apstrLoopKigyoCd & " "
	xSql = xSql & " ORDER BY"
	Select Case apintReqSort
		Case 1
			xSql = xSql & "       M_店舗.業態CD, M_店舗.店舗CD"
		Case 2
			xSql = xSql & "       M_店舗.地区CD, M_店舗.店舗CD"
		Case Else
			xSql = xSql & "       M_店舗.店舗CD"
	End Select
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xarrTenpoDataTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			exit Function
	End Select
	
	
	'-------------------------------------------------
	' 確保した配列に実績値をセットする
	'-------------------------------------------------
	
	'売上予算Fから取得 - 【売上予算】
	xSql = ""
	xSql = xSql & "SELECT WK_売上.店舗CD"
	xSql = xSql & "     , SUM(金額)"
	xSql = xSql & "  FROM A_" & xSqlTable & "売上予算F AS WK_売上"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       " & xSqlTenpo
	xSql = xSql & "    ON M_店舗.企業CD = WK_売上.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = WK_売上.店舗CD"
	xSql = xSql & " WHERE " & xSqlItem & " BETWEEN '" & xstrDateFrom & "' AND '" & xstrDateTo & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       WK_売上.企業CD, WK_売上.店舗CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
			For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
				For xCol = 0 To UBound(xTempTbl, 2)
					If CStr(xarrTenpoDataTbl(P_IDX_TENPO_CD, xTenpoLoop)) = CStr(xTempTbl(0, xCol)) Then
						xarrTenpoDataTbl(P_IDX_URI_Y, xTenpoLoop) = xTempTbl(1, xCol)	'売上予算
					End If
				Next
			Next
	End Select	

	If apintReqKizon = 2 Then
		'前年対比を同一期間で行う場合
		For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
			If CStr(xarrTenpoDataTbl(P_IDX_NEW_FLG, xTenpoLoop)) = "1" Then
				xSql = "SELECT 店舗CD,SUM(金額) FROM A_日別売上予算F"
				xSql = xSql & " WHERE 企業CD = " & apstrLoopKigyoCd 
				xSql = xSql & " AND 店舗CD = " & xarrTenpoDataTbl(P_IDX_TENPO_CD,xTenpoLoop) 
				xSql = xSql & " AND 売上日 >= '" & xstrDateFrom & "'"
				xSql = xSql & " AND 売上日 <= '" & xstrDateTo & "'"
				If Not (xarrTenpoDataTbl(P_IDX_START_DATE,xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_START_DATE,xTenpoLoop))) Then
					xSql = xSql & " AND 売上日 >= '" & afSetDate(xarrTenpoDataTbl(P_IDX_START_DATE,xTenpoLoop),1) & "' "
				End If
				If Not (xarrTenpoDataTbl(P_IDX_END_DATE,xTenpoLoop)="" Or isNull(xarrTenpoDataTbl(P_IDX_END_DATE,xTenpoLoop))) Then
					xSql = xSql & " AND 売上日 <= '" & xarrTenpoDataTbl(P_IDX_END_DATE,xTenpoLoop) & "' "
				End If
				xSql = xSql & " GROUP BY 企業CD,店舗CD"
				'SQL実行
				Select case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
						apintErrCd = 99
						Exit Function
					Case SQL_DATA_NONE
					Case SQL_SUCCESS
						xarrTenpoDataTbl(P_IDX_K_URI_Y,xTenpoLoop) = xTempTbl(1,0)	'既存売上予算
				End Select	
			End If
		Next
	End If
	
	
	'売上Fから取得 - 【売上実績, 客数, 件数, 標準粗利(計算準備)】
	xSql = ""
	xSql = xSql & "SELECT WK_売上.店舗CD"
''	xSql = xSql & "     , SUM(純売上)"
	xSql = xSql & "     , SUM(" & xSqlUriage & ")"
	xSql = xSql & "     , SUM(客数)"
	If apintReqJyoken = 3 Or apintReqJyoken = 4 Then
		xSql = xSql & "     , COUNT(*)"
	Else
		xSql = xSql & "     , SUM(売上件数)"
	End If
	xSql = xSql & "  FROM A_" & xSqlTable & "売上F AS WK_売上"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       " & xSqlTenpo
	xSql = xSql & "    ON M_店舗.企業CD = WK_売上.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = WK_売上.店舗CD"
	xSql = xSql & " WHERE " & xSqlItem & " BETWEEN '" & xstrDateFrom & "' AND '" & xstrDateTo & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       WK_売上.企業CD, WK_売上.店舗CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
			For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
				For xCol = 0 To UBound(xTempTbl, 2)
					If CStr(xarrTenpoDataTbl(P_IDX_TENPO_CD, xTenpoLoop)) = CStr(xTempTbl(0, xCol)) Then
						xarrTenpoDataTbl(P_IDX_URI_J, xTenpoLoop) = xTempTbl(1, xCol)			'売上実績
						xarrTenpoDataTbl(P_IDX_ARARI, xTenpoLoop) = xTempTbl(1, xCol)			'標準粗利(計算準備)
						xarrTenpoDataTbl(P_IDX_KYAKU, xTenpoLoop) = xTempTbl(2, xCol)			'客数
						xarrTenpoDataTbl(P_IDX_KENSU, xTenpoLoop) = CCur(xTempTbl(3, xCol))	'件数
					End If
				Next
			Next
	End Select
	
	If apintReqKizon = 2 Then
		For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
			If CStr(xarrTenpoDataTbl(P_IDX_NEW_FLG, xTenpoLoop)) = "1" Then
''				xSql = "SELECT 店舗CD,SUM(純売上),SUM(客数),COUNT(*) FROM A_日別売上F"
				xSql = "SELECT 店舗CD,SUM(" & xSqlUriage & "),SUM(客数),COUNT(*) FROM A_日別売上F"
				xSql = xSql & " WHERE 企業CD = " & apstrLoopKigyoCd 
				xSql = xSql & " AND 店舗CD = " & xarrTenpoDataTbl(P_IDX_TENPO_CD,xTenpoLoop) 
				xSql = xSql & " AND 売上日 >= '" & xstrWorkDateFrom & "'"
				xSql = xSql & " AND 売上日 <= '" & xstrWorkDateTo & "'"
				If Not (xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop))) Then
					xSql = xSql & " AND 売上日 >= '" & afSetDate(xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop),1) & "'"
				End If
				If Not (xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop))) Then
					xSql = xSql & " AND 売上日 <= '" & xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop) & "'"
				End If
				xSql = xSql & " GROUP BY 企業CD,店舗CD"
				'SQL実行
				Select case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
						apintErrCd = 99
						Exit Function
					Case SQL_DATA_NONE
					Case SQL_SUCCESS
						xarrTenpoDataTbl(P_IDX_K_URI_J, xTenpoLoop) = xTempTbl(1, 0)	'既存売上実績
						xarrTenpoDataTbl(P_IDX_K_ARARI, xTenpoLoop) = xTempTbl(1, 0)	'既存標準粗利(計算準備)
						xarrTenpoDataTbl(P_IDX_K_KAYKU, xTenpoLoop) = xTempTbl(2, 0)	'既存客数
						xarrTenpoDataTbl(P_IDX_K_KENSU, xTenpoLoop) = xTempTbl(3, 0)	'既存件数
				End Select
			End If
		Next
	End If
	

	'売上Fから取得(前年分) - 【前年実績, 前年客数】
	xSql = ""
	xSql = xSql & "SELECT WK_売上.店舗CD"
''	xSql = xSql & "     , SUM(純売上)"
	xSql = xSql & "     , SUM(" & xSqlUriage & ")"
	xSql = xSql & "     , SUM(客数)"
	xSql = xSql & "  FROM A_" & xSqlTable & "売上F AS WK_売上"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       " & xSqlTenpo
	xSql = xSql & "    ON M_店舗.企業CD = WK_売上.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = WK_売上.店舗CD"
	xSql = xSql & " WHERE " & xSqlItem & " BETWEEN '" & xstrZenJskDateFrom & "' AND '" & xstrZenJskDateTo & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       WK_売上.企業CD, WK_売上.店舗CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
			For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
				For xCol = 0 To UBound(xTempTbl, 2)
					If CStr(xarrTenpoDataTbl(P_IDX_TENPO_CD, xTenpoLoop)) = CStr(xTempTbl(0, xCol)) Then
						xarrTenpoDataTbl(P_IDX_ZEN_URI_J, xTenpoLoop) = xTempTbl(1, xCol)	'前年実績
						xarrTenpoDataTbl(P_IDX_ZEN_KYAKU, xTenpoLoop) = xTempTbl(2, xCol)	'前年客数
					End If
				Next
			Next
	End Select	
	
	If apintReqKizon = 2 Then
		For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
			If CStr(xarrTenpoDataTbl(P_IDX_NEW_FLG, xTenpoLoop)) = "1" Then
''				xSql = "SELECT 店舗CD,SUM(純売上), SUM(客数) FROM A_日別売上F"
				xSql = "SELECT 店舗CD,SUM(" & xSqlUriage & "), SUM(客数) FROM A_日別売上F"
				xSql = xSql & " WHERE 企業CD = " & apstrLoopKigyoCd 
				xSql = xSql & " AND 店舗CD = " & xarrTenpoDataTbl(P_IDX_TENPO_CD,xTenpoLoop) 
				xSql = xSql & " AND 売上日 >= '" & afSetDate(xstrWorkDateFrom,-1) & "'"
				xSql = xSql & " AND 売上日 <= '" & afSetDate(xstrWorkDateTo,-1) & "'"
				If Not (xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop))) Then
					xSql = xSql & " AND 売上日 >= '" & xarrTenpoDataTbl(P_IDX_START_DATE,xTenpoLoop) & "'"
				End If
				If Not (xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop)) Or xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop) = "9999/99/99") Then
					xSql = xSql & " AND 売上日 <= '" & afSetDate(xarrTenpoDataTbl(P_IDX_END_DATE,xTenpoLoop), -1) & "'"
				End If
				xSql = xSql & " GROUP BY 企業CD, 店舗CD"
				'SQL実行
				Select case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
						apintErrCd = 99
						Exit Function
					Case SQL_DATA_NONE
					Case SQL_SUCCESS
						xarrTenpoDataTbl(P_IDX_K_ZEN_URI_J,xTenpoLoop) = xTempTbl(1,0)	'既存前年実績
						xarrTenpoDataTbl(P_IDX_K_ZEN_KYAKU,xTenpoLoop) = xTempTbl(2,0)	'既存前年客数
				End Select
			End If
		Next
	End If
	
	
	'仕入伝票HFから取得 - 【仕入】
	xSql = ""
	xSql = xSql & "SELECT WK_仕入.店舗CD"
	xSql = xSql & "     , SUM(店舗伝票合計金額)"
	xSql = xSql & "  FROM S_仕入伝票HF AS WK_仕入"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       " & xSqlTenpo
	xSql = xSql & "    ON M_店舗.企業CD = WK_仕入.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = WK_仕入.店舗CD"
	xSql = xSql & " WHERE 精算仕入日 BETWEEN '" & xstrWorkDateFrom & "' AND '" & xstrWorkDateTo & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       WK_仕入.企業CD, WK_仕入.店舗CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
			For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
				For xCol = 0 To UBound(xTempTbl, 2)
					If CStr(xarrTenpoDataTbl(P_IDX_TENPO_CD, xTenpoLoop)) = CStr(xTempTbl(0, xCol)) Then
						xarrTenpoDataTbl(P_IDX_SIIRE, xTenpoLoop) = xTempTbl(1, xCol)	'仕入
					End If
				Next
			Next
	End Select
	
	If apintReqKizon = 2 Then
		For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
			If CStr(xarrTenpoDataTbl(P_IDX_NEW_FLG, xTenpoLoop)) = "1" Then
				xSql = "SELECT 店舗CD,SUM(店舗伝票合計金額) FROM S_仕入伝票HF"
				xSql = xSql & " WHERE 企業CD = " & apstrLoopKigyoCd 
				xSql = xSql & " AND 店舗CD = " & xarrTenpoDataTbl(P_IDX_TENPO_CD,xTenpoLoop) 
				xSql = xSql & " AND 精算仕入日 >= '" & xstrWorkDateFrom & "'"
				xSql = xSql & " AND 精算仕入日 <= '" & xstrWorkDateTo & "'"
				If Not (xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop))) Then
					xSql = xSql & " AND 精算仕入日 >= '" & afSetDate(xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop),1) & "'"
				End If
				If Not (xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop))) Then
					xSql = xSql & " AND 精算仕入日 <= '" & xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop) & "'"
				End If
				xSql = xSql & " GROUP BY 企業CD,店舗CD"
				'SQL実行
				Select case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
						apintErrCd = 99
						Exit Function
					Case SQL_DATA_NONE
					Case SQL_SUCCESS
						xarrTenpoDataTbl(P_IDX_K_SIIRE, xTenpoLoop) = xTempTbl(1, 0)	'既存仕入
				End Select
			End If
		Next
	End If
	
	
	'日別ﾒﾆｭｰFから取得 - 【標準粗利】
	xSqlTemp = ""
	If (apintReqJyoken = 3) Or (apintReqJyoken = 4) Then
		xSqlTemp = xSqlTemp & "("
		xSqlTemp = xSqlTemp & "SELECT WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD, WK_ﾒﾆｭｰ.売上日, WK_ﾒﾆｭｰ.売上日 AS 消費税判断日, SUM(原価金額) AS 原価金額"
		xSqlTemp = xSqlTemp & "  FROM A_日別ﾒﾆｭｰF WK_ﾒﾆｭｰ"
		xSqlTemp = xSqlTemp & " INNER JOIN"
		xSqlTemp = xSqlTemp & "       " & xSqlTenpo
		xSqlTemp = xSqlTemp & "    ON M_店舗.企業CD = WK_ﾒﾆｭｰ.企業CD"
		xSqlTemp = xSqlTemp & "   AND M_店舗.店舗CD = WK_ﾒﾆｭｰ.店舗CD"
		xSqlTemp = xSqlTemp & " WHERE 売上日 BETWEEN '" & xstrDateFrom & "' AND '" & xstrDateTo & "'"
		xSqlTemp = xSqlTemp & " GROUP BY"
		xSqlTemp = xSqlTemp & "       WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD, WK_ﾒﾆｭｰ.売上日"
		xSqlTemp = xSqlTemp & " UNION ALL "
		xSqlTemp = xSqlTemp & "SELECT WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD, WK_ﾒﾆｭｰ.売上日, WK_ﾒﾆｭｰ.売上日 AS 消費税判断日, SUM(原価金額) AS 原価金額"
		xSqlTemp = xSqlTemp & "  FROM BK_日別ﾒﾆｭｰF WK_ﾒﾆｭｰ"
		xSqlTemp = xSqlTemp & " INNER JOIN"
		xSqlTemp = xSqlTemp & "       " & xSqlTenpo
		xSqlTemp = xSqlTemp & "    ON M_店舗.企業CD = WK_ﾒﾆｭｰ.企業CD"
		xSqlTemp = xSqlTemp & "   AND M_店舗.店舗CD = WK_ﾒﾆｭｰ.店舗CD"
		xSqlTemp = xSqlTemp & " WHERE 売上日 BETWEEN '" & xstrDateFrom & "' AND '" & xstrDateTo & "'"
		xSqlTemp = xSqlTemp & " GROUP BY"
		xSqlTemp = xSqlTemp & "       WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD, WK_ﾒﾆｭｰ.売上日"
		xSqlTemp = xSqlTemp & ")"
	Else
		xSqlTemp = xSqlTemp & "("
		xSqlTemp = xSqlTemp & "SELECT WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD, WK_ﾒﾆｭｰ.売上年月, WK_ﾒﾆｭｰ.売上年月 + '/01' AS 消費税判断日, SUM(原価金額) AS 原価金額"
		xSqlTemp = xSqlTemp & "  FROM A_月別ﾒﾆｭｰF WK_ﾒﾆｭｰ"
		xSqlTemp = xSqlTemp & " INNER JOIN"
		xSqlTemp = xSqlTemp & "       " & xSqlTenpo
		xSqlTemp = xSqlTemp & "    ON M_店舗.企業CD = WK_ﾒﾆｭｰ.企業CD"
		xSqlTemp = xSqlTemp & "   AND M_店舗.店舗CD = WK_ﾒﾆｭｰ.店舗CD"
		xSqlTemp = xSqlTemp & " WHERE 売上年月 BETWEEN '" & xstrDateFrom & "' AND '" & xstrDateTo & "'"
		xSqlTemp = xSqlTemp & " GROUP BY"
		xSqlTemp = xSqlTemp & "       WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD, WK_ﾒﾆｭｰ.売上年月"
		xSqlTemp = xSqlTemp & ")"
	End If
	xSql = ""
	If Not apblnGenkaIncludeTax Then
		'原価が税込みではない場合
		xSql = xSql & "SELECT WK_ﾒﾆｭｰ.店舗CD"
		xSql = xSql & "     , SUM(IsNull(原価金額,0))"
		xSql = xSql & "  FROM " & xSqlTemp & " WK_ﾒﾆｭｰ"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD"
	Else
		'原価が税込みの場合
		xSql = xSql & "SELECT WK_ﾒﾆｭｰ.店舗CD"
		xSql = xSql & "     , SUM(原価)"
		xSql = xSql & "  FROM (SELECT WK_ﾒﾆｭｰ.店舗CD"
		xSql = xSql & "             , (SUM(IsNull(原価金額,0)) / (100+" & xstrNewTaxRate & ")) * 100 AS 原価"
		xSql = xSql & "          FROM " & xSqlTemp & " WK_ﾒﾆｭｰ"
		xSql = xSql & "         WHERE WK_ﾒﾆｭｰ.消費税判断日 >= '" & xstrNewTaxStartDate & "'"
		xSql = xSql & "         GROUP BY"
		xSql = xSql & "               WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD"
		xSql = xSql & "         UNION ALL"
		xSql = xSql & "        SELECT WK_ﾒﾆｭｰ.店舗CD"
		xSql = xSql & "             , (SUM(IsNull(原価金額,0)) / (100+" & xstrOldTaxRate & ")) * 100 AS 原価"
		xSql = xSql & "          FROM " & xSqlTemp & " WK_ﾒﾆｭｰ"
		xSql = xSql & "         WHERE WK_ﾒﾆｭｰ.消費税判断日 <  '" & xstrNewTaxStartDate & "'"
		xSql = xSql & "           AND WK_ﾒﾆｭｰ.消費税判断日 >= '" & xstrOldTaxStartDate & "'"
		xSql = xSql & "         GROUP BY"
		xSql = xSql & "               WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD"
		xSql = xSql & "         UNION ALL"
		xSql = xSql & "        SELECT WK_ﾒﾆｭｰ.店舗CD"
		xSql = xSql & "             , SUM(IsNull(原価金額,0)) AS 原価"
		xSql = xSql & "          FROM " & xSqlTemp & " WK_ﾒﾆｭｰ"
		xSql = xSql & "         WHERE WK_ﾒﾆｭｰ.消費税判断日 < '" & xstrOldTaxStartDate & "'"
		xSql = xSql & "         GROUP BY"
		xSql = xSql & "               WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD"
		xSql = xSql & "       ) WK_ﾒﾆｭｰ"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       WK_ﾒﾆｭｰ.店舗CD"
	End If
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
			For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
				For xCol = 0 To UBound(xTempTbl, 2)
					If CStr(xarrTenpoDataTbl(P_IDX_TENPO_CD, xTenpoLoop)) = CStr(xTempTbl(0, xCol)) Then
						xarrTenpoDataTbl(P_IDX_ARARI, xTenpoLoop) = CLng(xarrTenpoDataTbl(P_IDX_ARARI, xTenpoLoop)) - CLng(xTempTbl(1, xCol))	'標準粗利
					End If
				Next
			Next
	End Select
	
	If apintReqKizon = 2 Then
		For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
			If CStr(xarrTenpoDataTbl(P_IDX_NEW_FLG, xTenpoLoop)) = "1" Then
				
				xSqlTemp = ""
				xSqlTemp = xSqlTemp & "("
				xSqlTemp = xSqlTemp & "SELECT 企業CD, 店舗CD, 売上日, 消費税判断日, 原価金額"
				xSqlTemp = xSqlTemp & "  FROM (SELECT WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD, WK_ﾒﾆｭｰ.売上日, WK_ﾒﾆｭｰ.売上日 AS 消費税判断日, SUM(原価金額) AS 原価金額"
				xSqlTemp = xSqlTemp & "          FROM A_日別ﾒﾆｭｰF WK_ﾒﾆｭｰ"
				xSqlTemp = xSqlTemp & "         WHERE 企業CD = " & apstrLoopKigyoCd
				xSqlTemp = xSqlTemp & "           AND 店舗CD = " & xarrTenpoDataTbl(P_IDX_TENPO_CD,xTenpoLoop) 
				xSqlTemp = xSqlTemp & "           AND 売上日 BETWEEN '" & xstrDateFrom & "' AND '" & xstrDateTo & "'"
				xSqlTemp = xSqlTemp & "         GROUP BY"
				xSqlTemp = xSqlTemp & "               WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD, WK_ﾒﾆｭｰ.売上日"
				xSqlTemp = xSqlTemp & "         UNION ALL "
				xSqlTemp = xSqlTemp & "        SELECT WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD, WK_ﾒﾆｭｰ.売上日, WK_ﾒﾆｭｰ.売上日 AS 消費税判断日, SUM(原価金額) AS 原価金額"
				xSqlTemp = xSqlTemp & "          FROM BK_日別ﾒﾆｭｰF WK_ﾒﾆｭｰ"
				xSqlTemp = xSqlTemp & "         WHERE 企業CD = " & apstrLoopKigyoCd
				xSqlTemp = xSqlTemp & "           AND 店舗CD = " & xarrTenpoDataTbl(P_IDX_TENPO_CD,xTenpoLoop) 
				xSqlTemp = xSqlTemp & "           AND 売上日 BETWEEN '" & xstrDateFrom & "' AND '" & xstrDateTo & "'"
				xSqlTemp = xSqlTemp & "         GROUP BY"
				xSqlTemp = xSqlTemp & "               WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD, WK_ﾒﾆｭｰ.売上日"
				xSqlTemp = xSqlTemp & "       ) WK_ﾒﾆｭｰ"
				xSqlTemp = xSqlTemp & " WHERE 企業CD = " & apstrLoopKigyoCd 
				xSqlTemp = xSqlTemp & "   AND 店舗CD = " & xarrTenpoDataTbl(P_IDX_TENPO_CD,xTenpoLoop) 
				If Not (xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop))) Then
					xSqlTemp = xSqlTemp & " AND 売上日 >= '" & afSetDate(xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop),1) & "'"
				End If
				If Not (xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop))) Then
					xSqlTemp = xSqlTemp & " AND 売上日 <= '" & xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop) & "'"
				End If
				xSqlTemp = xSqlTemp & ")"
				
				xSql = ""
				If Not apblnGenkaIncludeTax Then
					'原価が税込みではない場合
					xSql = xSql & "SELECT WK_ﾒﾆｭｰ.店舗CD"
					xSql = xSql & "     , SUM(原価金額)"
					xSql = xSql & "  FROM " & xSqlTemp & " WK_ﾒﾆｭｰ"
					xSql = xSql & " GROUP BY"
					xSql = xSql & "       WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD"
				Else
					'原価が税込みの場合
					xSql = xSql & "SELECT WK_ﾒﾆｭｰ.店舗CD"
					xSql = xSql & "     , SUM(原価)"
					xSql = xSql & "  FROM (SELECT WK_ﾒﾆｭｰ.店舗CD"
					xSql = xSql & "             , (SUM(IsNull(原価金額,0)) / (100+" & xstrNewTaxRate & ")) * 100 AS 原価"
					xSql = xSql & "          FROM " & xSqlTemp & " WK_ﾒﾆｭｰ"
					xSql = xSql & "         WHERE WK_ﾒﾆｭｰ.消費税判断日 >= '" & xstrNewTaxStartDate & "'"
					xSql = xSql & "         GROUP BY"
					xSql = xSql & "               WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD"
					xSql = xSql & "         UNION ALL"
					xSql = xSql & "        SELECT WK_ﾒﾆｭｰ.店舗CD"
					xSql = xSql & "             , (SUM(IsNull(原価金額,0)) / (100+" & xstrOldTaxRate & ")) * 100 AS 原価"
					xSql = xSql & "          FROM " & xSqlTemp & " WK_ﾒﾆｭｰ"
					xSql = xSql & "         WHERE WK_ﾒﾆｭｰ.消費税判断日 <  '" & xstrNewTaxStartDate & "'"
					xSql = xSql & "           AND WK_ﾒﾆｭｰ.消費税判断日 >= '" & xstrOldTaxStartDate & "'"
					xSql = xSql & "         GROUP BY"
					xSql = xSql & "               WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD"
					xSql = xSql & "         UNION ALL"
					xSql = xSql & "        SELECT WK_ﾒﾆｭｰ.店舗CD"
					xSql = xSql & "             , SUM(IsNull(原価金額,0)) AS 原価"
					xSql = xSql & "          FROM " & xSqlTemp & " WK_ﾒﾆｭｰ"
					xSql = xSql & "         WHERE WK_ﾒﾆｭｰ.消費税判断日 < '" & xstrOldTaxStartDate & "'"
					xSql = xSql & "         GROUP BY"
					xSql = xSql & "               WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD"
					xSql = xSql & "       ) WK_ﾒﾆｭｰ"
					xSql = xSql & " GROUP BY"
					xSql = xSql & "       WK_ﾒﾆｭｰ.店舗CD"
				End If
				'SQL実行
				Select case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
						apintErrCd = 99
						Exit Function
					Case SQL_DATA_NONE
					Case SQL_SUCCESS
						xarrTenpoDataTbl(P_IDX_K_ARARI, xTenpoLoop) = CLng(xarrTenpoDataTbl(P_IDX_K_ARARI, xTenpoLoop)) - CLng(xTempTbl(1, 0))	'既存標準粗利
				End Select
			End If
		Next
	End If
	
	
	'勤怠予定を取得 - 【予定労働時間】
	xSql = ""
	xSql = xSql & "SELECT WK_勤怠.店舗CD"
	If apintLoopKintaiKbn = 1 Then
		xSql = xSql & "     , SUM(労働時間)"
		xSql = xSql & "  FROM E_人員配置F WK_勤怠"
	Else
		xSql = xSql & "     , SUM(社員H+PAH)"
		xSql = xSql & "  FROM B_勤怠予定ﾃﾞｰﾀ WK_勤怠"
	End If
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       " & xSqlTenpo
	xSql = xSql & "    ON M_店舗.企業CD = WK_勤怠.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = WK_勤怠.店舗CD"
	xSql = xSql & " WHERE 年月日 BETWEEN '" & xstrWorkDateFrom & "' AND '" & xstrWorkDateTo & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       WK_勤怠.企業CD, WK_勤怠.店舗CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
			For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
				For xCol = 0 To UBound(xTempTbl, 2)
					If CStr(xarrTenpoDataTbl(P_IDX_TENPO_CD, xTenpoLoop)) = CStr(xTempTbl(0, xCol)) Then
						xarrTenpoDataTbl(P_IDX_WORK_Y,xTenpoLoop) = xTempTbl(1,xCol)	'予定労働時間
					End If
				Next
			Next
	End Select
	
	If apintReqKizon = 2 Then
		For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
			If CStr(xarrTenpoDataTbl(P_IDX_NEW_FLG, xTenpoLoop)) = "1" Then
				If apintLoopKintaiKbn = 1 Then
					xSql = "SELECT M_店舗.店舗CD,SUM(労働時間) FROM E_人員配置F"
					xSql = xSql & " INNER JOIN " & xSqlTenpo
					xSql = xSql & "  ON M_店舗.企業CD = E_人員配置F.企業CD"
					xSql = xSql & " AND M_店舗.店舗CD = E_人員配置F.店舗CD"
				Else
					xSql = "SELECT M_店舗.店舗CD,SUM(社員H+PAH) FROM B_勤怠予定ﾃﾞｰﾀ"
					xSql = xSql & " INNER JOIN " & xSqlTenpo
					xSql = xSql & "  ON M_店舗.企業CD = B_勤怠予定ﾃﾞｰﾀ.企業CD"
					xSql = xSql & " AND M_店舗.店舗CD = B_勤怠予定ﾃﾞｰﾀ.店舗CD"
				End If
				xSql = xSql & " WHERE M_店舗.企業CD = " & apstrLoopKigyoCd 
				xSql = xSql & "   AND 年月日 >= '" & xstrWorkDateFrom & "'"
				xSql = xSql & "   AND 年月日 <= '" & xstrWorkDateTo & "'"
				If Not (xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop))) Then
					xSql = xSql & " AND 年月日 >= '" & afSetDate(xarrTenpoDataTbl(P_IDX_START_DATE,xTenpoLoop),1) & "' "
				End If
				If Not (xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop))) Then
					xSql = xSql & " AND 年月日 <= '" & xarrTenpoDataTbl(P_IDX_END_DATE,xTenpoLoop) & "' "
				End If
				xSql = xSql & " GROUP BY M_店舗.企業CD,M_店舗.店舗CD"
				'SQL実行
				Select case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
						apintErrCd = 99
						Exit Function
					Case SQL_DATA_NONE
					Case SQL_SUCCESS
						xarrTenpoDataTbl(P_IDX_K_WORK_Y,xTenpoLoop) = xTempTbl(1,0)	'既存予定労働時間
				End Select
			End If
		Next
	End If
	
	'実働時間Fから取得 - 【人件費】
	xSql = ""
	xSql = xSql & "SELECT WK_実働.店舗CD"
	xSql = xSql & "     , SUM(人件費)"
	xSql = xSql & "  FROM VA_日別実働時間 WK_実働"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       " & xSqlTenpo
	xSql = xSql & "    ON M_店舗.企業CD = WK_実働.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = WK_実働.店舗CD"
	xSql = xSql & " WHERE 年月日 BETWEEN '" & xstrWorkDateFrom & "' AND '" & xstrWorkDateTo & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       WK_実働.企業CD, WK_実働.店舗CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
			For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
				For xCol = 0 To UBound(xTempTbl, 2)
					If CStr(xarrTenpoDataTbl(P_IDX_TENPO_CD, xTenpoLoop)) = CStr(xTempTbl(0, xCol)) Then
						xarrTenpoDataTbl(P_IDX_JINKEN,xTenpoLoop) = xTempTbl(1,xCol)	'人件費
					End If
				Next
			Next
	End Select
	'※既存店舗分は実労働時間と同時に取得
	
	
	'実働時間Fから取得 - 【実労働時間】
	xSql = ""
	xSql = xSql & "SELECT WK_実働.店舗CD"
	xSql = xSql & "     , SUM(実労働時間)"
	If apintReqJyoken = 3 Or apintReqJyoken = 4 Then
		xSql = xSql & "  FROM VA_日別実働時間 WK_実働"
	Else
		xSql = xSql & "  FROM B_月別実働時間F WK_実働"
	End If
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       " & xSqlTenpo
	xSql = xSql & "    ON M_店舗.企業CD = WK_実働.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = WK_実働.店舗CD"
	If apintReqJyoken = 3 Or apintReqJyoken = 4 Then
		xSql = xSql & " WHERE 年月日 BETWEEN '" & xstrDateFrom & "' AND '" & xstrDateTo & "'"
	Else
		xSql = xSql & " WHERE 年月 BETWEEN '" & xstrDateFrom & "' AND '" & xstrDateTo & "'"
	End If
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       WK_実働.企業CD, WK_実働.店舗CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
			For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
				For xCol = 0 To UBound(xTempTbl, 2)
					If CStr(xarrTenpoDataTbl(P_IDX_TENPO_CD, xTenpoLoop)) = CStr(xTempTbl(0, xCol)) Then
						xarrTenpoDataTbl(P_IDX_WORK_J,xTenpoLoop) = xTempTbl(1,xCol)	'実労働時間
					End If
				Next
			Next
	End Select

	If apintReqKizon = 2 Then
		For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
			If CStr(xarrTenpoDataTbl(P_IDX_NEW_FLG, xTenpoLoop)) = "1" Then
				xSql = "SELECT 店舗CD,SUM(実労働時間),SUM(人件費) FROM VA_日別実働時間"
				xSql = xSql & " WHERE 企業CD = " & apstrLoopKigyoCd
				xSql = xSql & " AND 店舗CD = " & xarrTenpoDataTbl(P_IDX_TENPO_CD,xTenpoLoop)
				xSql = xSql & " AND 年月日 >= '" & xstrWorkDateFrom & "'"
				xSql = xSql & " AND 年月日 <= '" & xstrWorkDateTo & "'"
				If Not (xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop))) Then
					xSql = xSql & " AND 年月日 >= '" & afSetDate(xarrTenpoDataTbl(P_IDX_START_DATE,xTenpoLoop),1) & "' "
				End If
				If Not (xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop))) Then
					xSql = xSql & " AND 年月日 <= '" & xarrTenpoDataTbl(P_IDX_END_DATE,xTenpoLoop) & "'"
				End If
				xSql = xSql & " GROUP BY 企業CD,店舗CD"
				'SQL実行
				Select case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
						apintErrCd = 99
						Exit Function
					Case SQL_DATA_NONE
					Case SQL_SUCCESS
						xarrTenpoDataTbl(P_IDX_K_WORK_J,xTenpoLoop) = xTempTbl(1,0)	'既存実労働時間
						xarrTenpoDataTbl(P_IDX_K_JINKEN,xTenpoLoop) = xTempTbl(2,0)	'既存人件費
				End Select
			End If
		Next
	End If
	
	
	'実働時間Fから取得(前年分) - 【前年実労働時間】
	xSql = ""
	xSql = xSql & "SELECT WK_実働.店舗CD"
	xSql = xSql & "     , SUM(実労働時間)"
	If apintReqJyoken = 3 Or apintReqJyoken = 4 Then
		xSql = xSql & "  FROM VA_日別実働時間 WK_実働"
	Else
		xSql = xSql & "  FROM B_月別実働時間F WK_実働"
	End If
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       " & xSqlTenpo
	xSql = xSql & "    ON M_店舗.企業CD = WK_実働.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = WK_実働.店舗CD"
	If apintReqJyoken = 3 Or apintReqJyoken = 4 Then
		xSql = xSql & " WHERE 年月日 BETWEEN '" & xstrZenJskDateFrom & "' AND '" & xstrZenJskDateTo & "'"
	Else
		xSql = xSql & " WHERE 年月 BETWEEN '" & xstrZenJskDateFrom & "' AND '" & xstrZenJskDateTo & "'"
	End If
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       WK_実働.企業CD, WK_実働.店舗CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
			For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
				For xCol = 0 To UBound(xTempTbl, 2)
					If CStr(xarrTenpoDataTbl(P_IDX_TENPO_CD, xTenpoLoop)) = CStr(xTempTbl(0, xCol)) Then
						xarrTenpoDataTbl(P_IDX_ZEN_WORK_J,xTenpoLoop) = xTempTbl(1,xCol)	'前年実労働時間
					End If
				Next
			Next
	End Select

	If apintReqKizon = 2 Then
		For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
			If CStr(xarrTenpoDataTbl(P_IDX_NEW_FLG, xTenpoLoop)) = "1" Then
				xSql = "SELECT 店舗CD,SUM(実労働時間) FROM VA_日別実働時間"
				xSql = xSql & " WHERE 企業CD = " & apstrLoopKigyoCd
				xSql = xSql & " AND 店舗CD = " & xarrTenpoDataTbl(P_IDX_TENPO_CD,xTenpoLoop)
				xSql = xSql & " AND 年月日 >= '" & afSetDate(xstrWorkDateFrom,-1) & "'"
				xSql = xSql & " AND 年月日 <= '" & afSetDate(xstrWorkDateTo,-1) & "'"
				If Not (xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop))) Then
					xSql = xSql & " AND 年月日 >= '" & xarrTenpoDataTbl(P_IDX_START_DATE,xTenpoLoop) & "' "
				End If
				If Not (xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop)) Or xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop) = "9999/99/99") Then
					xSql = xSql & " AND 年月日 <= '" & afSetDate(xarrTenpoDataTbl(P_IDX_END_DATE,xTenpoLoop), -1) & "'"
				End If
				xSql = xSql & " GROUP BY 企業CD,店舗CD"
				'SQL実行
				Select case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
						apintErrCd = 99
						Exit Function
					Case SQL_DATA_NONE
					Case SQL_SUCCESS
						xarrTenpoDataTbl(P_IDX_K_ZEN_WORK_J,xTenpoLoop) = xTempTbl(1,0)	'既存前年実労働時間
				End Select
			End If
		Next
	End If
		
'◎●◎●◎●◎●◎●◎　累計の計算　◎●◎●◎●◎●◎●◎

	'累計表示あり
	If apblnFlgDispRuikei Then	

		'売上予算Fから取得 - 【累計売上予算】
		xSql = ""
		xSql = xSql & "SELECT WK_売上予算.店舗CD"
		xSql = xSql & "     , SUM(金額)"
		xSql = xSql & "  FROM A_" & xSqlTable & "売上予算F WK_売上予算"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       " & xSqlTenpo
		xSql = xSql & "    ON M_店舗.企業CD = WK_売上予算.企業CD"
		xSql = xSql & "   AND M_店舗.店舗CD = WK_売上予算.店舗CD"
		xSql = xSql & " WHERE "& xSqlItem & " BETWEEN '" & apstrLoopRuikeiDateF & "' AND '" & apstrLoopRuikeiDateT & "'"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       WK_売上予算.企業CD, WK_売上予算.店舗CD"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
				apintErrCd = 99
				Exit Function
			Case SQL_DATA_NONE
			Case SQL_SUCCESS
				For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
					For xCol = 0 To UBound(xTempTbl, 2)
						If CStr(xarrTenpoDataTbl(P_IDX_TENPO_CD, xTenpoLoop)) = CStr(xTempTbl(0, xCol)) Then
							xarrTenpoDataTbl(P_IDX_R_URI_Y,xTenpoLoop) = xTempTbl(1,xCol)	'累計売上予算
						End If
					Next
				Next
		End Select

		If apintReqKizon = 2 Then
			For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
				If CStr(xarrTenpoDataTbl(P_IDX_NEW_FLG, xTenpoLoop)) = "1" Then
					xSql = "SELECT 店舗CD,SUM(金額) FROM A_日別売上予算F"
					xSql = xSql & " WHERE 企業CD = " & apstrLoopKigyoCd
					xSql = xSql & " AND 店舗CD = " & xarrTenpoDataTbl(P_IDX_TENPO_CD,xTenpoLoop) 
					xSql = xSql & " AND 売上日 >= '" & xstrWorkRuiDateFrom & "'"
					xSql = xSql & " AND 売上日 <= '" & xstrWorkRuiDateTo & "'"
					If Not (xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop))) Then
						xSql = xSql & " AND 売上日 >= '" & afSetDate(xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop),1) & "'"
					End If
					If Not (xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop))) Then
						xSql = xSql & " AND 売上日 <= '" & xarrTenpoDataTbl(P_IDX_END_DATE,xTenpoLoop) & "'"
					End If
					xSql = xSql & " GROUP BY 企業CD,店舗CD"
					'SQL実行
					Select case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
						Case SQL_NG
							Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
							apintErrCd = 99
							Exit Function
						Case SQL_DATA_NONE
						Case SQL_SUCCESS
							xarrTenpoDataTbl(P_IDX_KR_URI_Y,xTenpoLoop) = xTempTbl(1,0)	'既存累計売上予算
					End Select
				End If
			Next
		End If
		
		
		'売上Fから取得 - 【累計売上実績, 累計客数, 累計件数, 累計標準粗利(計算準備)】
		xSql = ""
		xSql = xSql & "SELECT WK_売上.店舗CD"
''		xSql = xSql & "     , SUM(純売上)"
		xSql = xSql & "     , SUM(" & xSqlUriage & ")"
		xSql = xSql & "     , SUM(客数)"
		If apintReqJyoken = 3 Or apintReqJyoken = 4 Then
			xSql = xSql & "     , COUNT(*)"
		Else
			xSql = xSql & "     , SUM(売上件数)"
		End If
		xSql = xSql & "  FROM A_" & xSqlTable & "売上F AS WK_売上"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       " & xSqlTenpo
		xSql = xSql & "    ON M_店舗.企業CD = WK_売上.企業CD"
		xSql = xSql & "   AND M_店舗.店舗CD = WK_売上.店舗CD"
		xSql = xSql & " WHERE " & xSqlItem & " BETWEEN '" & apstrLoopRuikeiDateF & "' AND '" & apstrLoopRuikeiDateT & "'"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       WK_売上.企業CD, WK_売上.店舗CD"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
				apintErrCd = 99
				Exit Function
			Case SQL_DATA_NONE
			Case SQL_SUCCESS
				For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
					For xCol = 0 To UBound(xTempTbl, 2)
						If CStr(xarrTenpoDataTbl(P_IDX_TENPO_CD, xTenpoLoop)) = CStr(xTempTbl(0, xCol)) Then
							xarrTenpoDataTbl(P_IDX_R_URI_J, xTenpoLoop) = xTempTbl(1, xCol)		'累計売上実績
							xarrTenpoDataTbl(P_IDX_R_ARARI, xTenpoLoop) = xTempTbl(1, xCol)		'累計標準粗利(計算準備)
							xarrTenpoDataTbl(P_IDX_R_KAYKU, xTenpoLoop) = xTempTbl(2, xCol)		'累計客数
							xarrTenpoDataTbl(P_IDX_R_KENSU, xTenpoLoop) = CCur(xTempTbl(3, xCol))	'累計件数
						End If
					Next
				Next
		End Select

		If apintReqKizon = 2 Then
			For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
				If CStr(xarrTenpoDataTbl(P_IDX_NEW_FLG, xTenpoLoop)) = "1" Then
''					xSql = "SELECT 店舗CD,SUM(純売上),SUM(客数),COUNT(*) FROM A_日別売上F"
					xSql = "SELECT 店舗CD,SUM(" & xSqlUriage & "),SUM(客数),COUNT(*) FROM A_日別売上F"
					xSql = xSql & " WHERE 企業CD = " & apstrLoopKigyoCd
					xSql = xSql & " AND 店舗CD = " & xarrTenpoDataTbl(P_IDX_TENPO_CD,xTenpoLoop)
					xSql = xSql & " AND 売上日 >= '" & xstrWorkRuiDateFrom & "'"
					xSql = xSql & " AND 売上日 <= '" & xstrWorkRuiDateTo & "'"
					If Not (xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop))) Then
						xSql = xSql & " AND 売上日 >= '" & afSetDate(xarrTenpoDataTbl(P_IDX_START_DATE,xTenpoLoop),1) & "'"
					End If
					If Not (xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop))) Then
						xSql = xSql & " AND 売上日 <= '" & xarrTenpoDataTbl(P_IDX_END_DATE,xTenpoLoop) & "'"
					End If
					xSql = xSql & " GROUP BY 企業CD,店舗CD"
					'SQL実行
					Select case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
						Case SQL_NG
							Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
							apintErrCd = 99
							Exit Function
						Case SQL_DATA_NONE
						Case SQL_SUCCESS
							xarrTenpoDataTbl(P_IDX_KR_URI_J, xTenpoLoop) = xTempTbl(1, 0)	'既存累計売上実績
							xarrTenpoDataTbl(P_IDX_KR_ARARI, xTenpoLoop) = xTempTbl(1, 0)	'既存累計標準粗利(計算準備)
							xarrTenpoDataTbl(P_IDX_KR_KAYKU, xTenpoLoop) = xTempTbl(2, 0)	'既存累計客数
							xarrTenpoDataTbl(P_IDX_KR_KENSU, xTenpoLoop) = xTempTbl(3, 0)	'既存累計件数
					End Select
				End If
			Next
		End If
		
		
		'売上Fから取得(前年分) - 【累計前年実績, 累計前年客数】
		xSql = ""
		xSql = xSql & "SELECT WK_売上.店舗CD"
''		xSql = xSql & "     , SUM(純売上)"
		xSql = xSql & "     , SUM(" & xSqlUriage & ")"
		xSql = xSql & "     , SUM(客数)"
		xSql = xSql & "  FROM A_" & xSqlTable & "売上F AS WK_売上"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       " & xSqlTenpo
		xSql = xSql & "    ON M_店舗.企業CD = WK_売上.企業CD"
		xSql = xSql & "   AND M_店舗.店舗CD = WK_売上.店舗CD"
		xSql = xSql & " WHERE " & xSqlItem & " BETWEEN '" & xstrZenRuiDateFrom & "' AND '" & xstrZenRuiDateTo & "'"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       WK_売上.企業CD, WK_売上.店舗CD"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
				apintErrCd = 99
				Exit Function
			Case SQL_DATA_NONE
			Case SQL_SUCCESS
				For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
					For xCol = 0 To UBound(xTempTbl, 2)
						If CStr(xarrTenpoDataTbl(P_IDX_TENPO_CD, xTenpoLoop)) = CStr(xTempTbl(0, xCol)) Then
							xarrTenpoDataTbl(P_IDX_R_ZEN_URI_J,xTenpoLoop) = xTempTbl(1,xCol)	'累計前年実績
							xarrTenpoDataTbl(P_IDX_R_ZEN_KYAKU,xTenpoLoop) = xTempTbl(2,xCol)	'累計前年客数
						End If
					Next
				Next
		End Select
		
		If apintReqKizon = 2 Then
			For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
				If CStr(xarrTenpoDataTbl(P_IDX_NEW_FLG, xTenpoLoop)) = "1" Then
''					xSql = "SELECT 店舗CD,SUM(純売上),SUM(客数) FROM A_日別売上F"
					xSql = "SELECT 店舗CD,SUM(" & xSqlUriage & "),SUM(客数) FROM A_日別売上F"
					xSql = xSql & " WHERE 企業CD = " & apstrLoopKigyoCd 
					xSql = xSql & " AND 店舗CD = " & xarrTenpoDataTbl(P_IDX_TENPO_CD,xTenpoLoop) 
					xSql = xSql & " AND 売上日 >= '" & afSetDate(xstrWorkRuiDateFrom,-1) & "'"
					xSql = xSql & " AND 売上日 <= '" & afSetDate(xstrWorkRuiDateTo,-1) & "'"
					If Not (xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop))) Then
						xSql = xSql & " AND 売上日 >= '" & xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop) & "' "
					End If
					If Not (xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop)) Or xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop) = "9999/99/99") Then
						xSql = xSql & " AND 売上日 <= '" & afSetDate(xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop),-1) & "'"
					End If
					xSql = xSql & " GROUP BY 企業CD,店舗CD"
					'SQL実行
					Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
						Case SQL_NG
							Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
							apintErrCd = 99
							Exit Function
						Case SQL_DATA_NONE
						Case SQL_SUCCESS
							xarrTenpoDataTbl(P_IDX_KR_ZEN_URI_J,xTenpoLoop) = xTempTbl(1,0)	'既存累計前年実績
							xarrTenpoDataTbl(P_IDX_KR_ZEN_KYAKU,xTenpoLoop) = xTempTbl(2,0)	'既存累計前年客数
					End Select
				End If
			Next
		End If
		
		
		'仕入伝票HFから取得 - 【仕入】
		xSql = ""
		xSql = xSql & "SELECT WK_仕入.店舗CD"
		xSql = xSql & "     , SUM(店舗伝票合計金額)"
		xSql = xSql & "  FROM S_仕入伝票HF AS WK_仕入"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       " & xSqlTenpo
		xSql = xSql & "    ON M_店舗.企業CD = WK_仕入.企業CD"
		xSql = xSql & "   AND M_店舗.店舗CD = WK_仕入.店舗CD"
		xSql = xSql & " WHERE 精算仕入日 BETWEEN '" & xstrWorkRuiDateFrom & "' AND '" & xstrWorkRuiDateTo & "'"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       WK_仕入.企業CD, WK_仕入.店舗CD"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
				apintErrCd = 99
				Exit Function
			Case SQL_DATA_NONE
			Case SQL_SUCCESS
				For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
					For xCol = 0 To UBound(xTempTbl, 2)
						If CStr(xarrTenpoDataTbl(P_IDX_TENPO_CD, xTenpoLoop)) = CStr(xTempTbl(0, xCol)) Then
							xarrTenpoDataTbl(P_IDX_R_SIIRE, xTenpoLoop) = xTempTbl(1, xCol)	'累計仕入
						End If
					Next
				Next
		End Select

		If apintReqKizon = 2 Then
			For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
				If CStr(xarrTenpoDataTbl(P_IDX_NEW_FLG, xTenpoLoop)) = "1" Then
					xSql = "SELECT 店舗CD,SUM(店舗伝票合計金額) FROM S_仕入伝票HF"
					xSql = xSql & " WHERE 企業CD = " & apstrLoopKigyoCd
					xSql = xSql & " AND 店舗CD = " & xarrTenpoDataTbl(P_IDX_TENPO_CD,xTenpoLoop)
					xSql = xSql & " AND 精算仕入日 >= '" & xstrWorkRuiDateFrom & "'"
					xSql = xSql & " AND 精算仕入日 <= '" & xstrWorkRuiDateTo & "'"
					If Not (xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop))) Then
						xSql = xSql & " AND 精算仕入日 >= '" & afSetDate(xarrTenpoDataTbl(P_IDX_START_DATE,xTenpoLoop),1) & "'"
					End If
					If Not (xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop))) Then
						xSql = xSql & " AND 精算仕入日 <= '" & xarrTenpoDataTbl(P_IDX_END_DATE,xTenpoLoop) & "'"
					End If
					xSql = xSql & " GROUP BY 企業CD,店舗CD"
					'SQL実行
					Select case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
						Case SQL_NG
							Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
							apintErrCd = 99
							Exit Function
						Case SQL_DATA_NONE
						Case SQL_SUCCESS
							xarrTenpoDataTbl(P_IDX_KR_SIIRE, xTenpoLoop) = xTempTbl(1, 0)	'既存累計仕入
					End Select
				End If
			Next
		End If
		
		
		'日別ﾒﾆｭｰFから取得 - 【累計標準粗利】
		xSqlTemp = ""
		If (apintReqJyoken = 3) Or (apintReqJyoken = 4) Then
			xSqlTemp = xSqlTemp & "("
			xSqlTemp = xSqlTemp & "SELECT WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD, WK_ﾒﾆｭｰ.売上日, WK_ﾒﾆｭｰ.売上日 AS 消費税判断日, SUM(原価金額) AS 原価金額"
			xSqlTemp = xSqlTemp & "  FROM A_日別ﾒﾆｭｰF WK_ﾒﾆｭｰ"
			xSqlTemp = xSqlTemp & " INNER JOIN"
			xSqlTemp = xSqlTemp & "       " & xSqlTenpo
			xSqlTemp = xSqlTemp & "    ON M_店舗.企業CD = WK_ﾒﾆｭｰ.企業CD"
			xSqlTemp = xSqlTemp & "   AND M_店舗.店舗CD = WK_ﾒﾆｭｰ.店舗CD"
			xSqlTemp = xSqlTemp & " WHERE 売上日 BETWEEN '" & apstrLoopRuikeiDateF & "' AND '" & apstrLoopRuikeiDateT & "'"
			xSqlTemp = xSqlTemp & " GROUP BY"
			xSqlTemp = xSqlTemp & "       WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD, WK_ﾒﾆｭｰ.売上日"
			xSqlTemp = xSqlTemp & " UNION ALL "
			xSqlTemp = xSqlTemp & "SELECT WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD, WK_ﾒﾆｭｰ.売上日, WK_ﾒﾆｭｰ.売上日 AS 消費税判断日, SUM(原価金額) AS 原価金額"
			xSqlTemp = xSqlTemp & "  FROM BK_日別ﾒﾆｭｰF WK_ﾒﾆｭｰ"
			xSqlTemp = xSqlTemp & " INNER JOIN"
			xSqlTemp = xSqlTemp & "       " & xSqlTenpo
			xSqlTemp = xSqlTemp & "    ON M_店舗.企業CD = WK_ﾒﾆｭｰ.企業CD"
			xSqlTemp = xSqlTemp & "   AND M_店舗.店舗CD = WK_ﾒﾆｭｰ.店舗CD"
			xSqlTemp = xSqlTemp & " WHERE 売上日 BETWEEN '" & apstrLoopRuikeiDateF & "' AND '" & apstrLoopRuikeiDateT & "'"
			xSqlTemp = xSqlTemp & " GROUP BY"
			xSqlTemp = xSqlTemp & "       WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD, WK_ﾒﾆｭｰ.売上日"
			xSqlTemp = xSqlTemp & ")"
		Else
			xSqlTemp = xSqlTemp & "("
			xSqlTemp = xSqlTemp & "SELECT WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD, WK_ﾒﾆｭｰ.売上年月, WK_ﾒﾆｭｰ.売上年月 + '/01' AS 消費税判断日, SUM(原価金額) AS 原価金額"
			xSqlTemp = xSqlTemp & "  FROM A_月別ﾒﾆｭｰF WK_ﾒﾆｭｰ"
			xSqlTemp = xSqlTemp & " INNER JOIN"
			xSqlTemp = xSqlTemp & "       " & xSqlTenpo
			xSqlTemp = xSqlTemp & "    ON M_店舗.企業CD = WK_ﾒﾆｭｰ.企業CD"
			xSqlTemp = xSqlTemp & "   AND M_店舗.店舗CD = WK_ﾒﾆｭｰ.店舗CD"
			xSqlTemp = xSqlTemp & " WHERE 売上年月 BETWEEN '" & apstrLoopRuikeiDateF & "' AND '" & apstrLoopRuikeiDateT & "'"
			xSqlTemp = xSqlTemp & " GROUP BY"
			xSqlTemp = xSqlTemp & "       WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD, WK_ﾒﾆｭｰ.売上年月"
			xSqlTemp = xSqlTemp & ")"
		End If
		xSql = ""
		If Not apblnGenkaIncludeTax Then
			'原価が税込みではない場合
			xSql = xSql & "SELECT WK_ﾒﾆｭｰ.店舗CD"
			xSql = xSql & "     , SUM(IsNull(原価金額,0))"
			xSql = xSql & "  FROM " & xSqlTemp & " WK_ﾒﾆｭｰ"
			xSql = xSql & " GROUP BY"
			xSql = xSql & "       WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD"
		Else
			'原価が税込みの場合
			xSql = xSql & "SELECT WK_ﾒﾆｭｰ.店舗CD"
			xSql = xSql & "     , SUM(原価)"
			xSql = xSql & "  FROM (SELECT WK_ﾒﾆｭｰ.店舗CD"
			xSql = xSql & "             , (SUM(IsNull(原価金額,0)) / (100+" & xstrNewTaxRate & ")) * 100 AS 原価"
			xSql = xSql & "          FROM " & xSqlTemp & " WK_ﾒﾆｭｰ"
			xSql = xSql & "         WHERE WK_ﾒﾆｭｰ.消費税判断日 >= '" & xstrNewTaxStartDate & "'"
			xSql = xSql & "         GROUP BY"
			xSql = xSql & "               WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD"
			xSql = xSql & "         UNION ALL"
			xSql = xSql & "        SELECT WK_ﾒﾆｭｰ.店舗CD"
			xSql = xSql & "             , (SUM(IsNull(原価金額,0)) / (100+" & xstrOldTaxRate & ")) * 100 AS 原価"
			xSql = xSql & "          FROM " & xSqlTemp & " WK_ﾒﾆｭｰ"
			xSql = xSql & "         WHERE WK_ﾒﾆｭｰ.消費税判断日 <  '" & xstrNewTaxStartDate & "'"
			xSql = xSql & "           AND WK_ﾒﾆｭｰ.消費税判断日 >= '" & xstrOldTaxStartDate & "'"
			xSql = xSql & "         GROUP BY"
			xSql = xSql & "               WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD"
			xSql = xSql & "         UNION ALL"
			xSql = xSql & "        SELECT WK_ﾒﾆｭｰ.店舗CD"
			xSql = xSql & "             , SUM(IsNull(原価金額,0)) AS 原価"
			xSql = xSql & "          FROM " & xSqlTemp & " WK_ﾒﾆｭｰ"
			xSql = xSql & "         WHERE WK_ﾒﾆｭｰ.消費税判断日 < '" & xstrOldTaxStartDate & "'"
			xSql = xSql & "         GROUP BY"
			xSql = xSql & "               WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD"
			xSql = xSql & "       ) WK_ﾒﾆｭｰ"
			xSql = xSql & " GROUP BY"
			xSql = xSql & "       WK_ﾒﾆｭｰ.店舗CD"
		End If
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
				apintErrCd = 99
				Exit Function
			Case SQL_DATA_NONE
			Case SQL_SUCCESS
				For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
					For xCol = 0 To UBound(xTempTbl, 2)
						If CStr(xarrTenpoDataTbl(P_IDX_TENPO_CD, xTenpoLoop)) = CStr(xTempTbl(0, xCol)) Then
							xarrTenpoDataTbl(P_IDX_R_ARARI, xTenpoLoop) = CLng(xarrTenpoDataTbl(P_IDX_R_ARARI, xTenpoLoop)) - CLng(xTempTbl(1, xCol))	'累計標準粗利
						End If
					Next
				Next
		End Select
	
		If apintReqKizon = 2 Then
			For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
				If CStr(xarrTenpoDataTbl(P_IDX_NEW_FLG, xTenpoLoop)) = "1" Then
					
					xSqlTemp = ""
					xSqlTemp = xSqlTemp & "("
					xSqlTemp = xSqlTemp & "SELECT 企業CD, 店舗CD, 売上日, 消費税判断日, 原価金額"
					xSqlTemp = xSqlTemp & "  FROM (SELECT WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD, WK_ﾒﾆｭｰ.売上日, WK_ﾒﾆｭｰ.売上日 AS 消費税判断日, SUM(原価金額) AS 原価金額"
					xSqlTemp = xSqlTemp & "          FROM A_日別ﾒﾆｭｰF WK_ﾒﾆｭｰ"
					xSqlTemp = xSqlTemp & "         WHERE 企業CD = " & apstrLoopKigyoCd
					xSqlTemp = xSqlTemp & "           AND 店舗CD = " & xarrTenpoDataTbl(P_IDX_TENPO_CD,xTenpoLoop) 
					xSqlTemp = xSqlTemp & "           AND 売上日 BETWEEN '" & xstrWorkRuiDateFrom & "' AND '" & xstrWorkRuiDateTo & "'"
					xSqlTemp = xSqlTemp & "         GROUP BY"
					xSqlTemp = xSqlTemp & "               WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD, WK_ﾒﾆｭｰ.売上日"
					xSqlTemp = xSqlTemp & "         UNION ALL "
					xSqlTemp = xSqlTemp & "        SELECT WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD, WK_ﾒﾆｭｰ.売上日, WK_ﾒﾆｭｰ.売上日 AS 消費税判断日, SUM(原価金額) AS 原価金額"
					xSqlTemp = xSqlTemp & "          FROM BK_日別ﾒﾆｭｰF WK_ﾒﾆｭｰ"
					xSqlTemp = xSqlTemp & "         WHERE 企業CD = " & apstrLoopKigyoCd
					xSqlTemp = xSqlTemp & "           AND 店舗CD = " & xarrTenpoDataTbl(P_IDX_TENPO_CD,xTenpoLoop) 
					xSqlTemp = xSqlTemp & "           AND 売上日 BETWEEN '" & xstrWorkRuiDateFrom & "' AND '" & xstrWorkRuiDateTo & "'"
					xSqlTemp = xSqlTemp & "         GROUP BY"
					xSqlTemp = xSqlTemp & "               WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD, WK_ﾒﾆｭｰ.売上日"
					xSqlTemp = xSqlTemp & "       ) WK_ﾒﾆｭｰ"
					xSqlTemp = xSqlTemp & " WHERE 企業CD = " & apstrLoopKigyoCd 
					xSqlTemp = xSqlTemp & "   AND 店舗CD = " & xarrTenpoDataTbl(P_IDX_TENPO_CD,xTenpoLoop) 
					If Not (xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop))) Then
						xSqlTemp = xSqlTemp & " AND 売上日 >= '" & afSetDate(xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop),1) & "'"
					End If
					If Not (xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop))) Then
						xSqlTemp = xSqlTemp & " AND 売上日 <= '" & xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop) & "'"
					End If
					xSqlTemp = xSqlTemp & ")"
					
					xSql = ""
					If Not apblnGenkaIncludeTax Then
						'原価が税込みではない場合
						xSql = xSql & "SELECT WK_ﾒﾆｭｰ.店舗CD"
						xSql = xSql & "     , SUM(原価金額)"
						xSql = xSql & "  FROM " & xSqlTemp & " WK_ﾒﾆｭｰ"
						xSql = xSql & " GROUP BY"
						xSql = xSql & "       WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD"
					Else
						'原価が税込みの場合
						xSql = xSql & "SELECT WK_ﾒﾆｭｰ.店舗CD"
						xSql = xSql & "     , SUM(原価)"
						xSql = xSql & "  FROM (SELECT WK_ﾒﾆｭｰ.店舗CD"
						xSql = xSql & "             , (SUM(IsNull(原価金額,0)) / (100+" & xstrNewTaxRate & ")) * 100 AS 原価"
						xSql = xSql & "          FROM " & xSqlTemp & " WK_ﾒﾆｭｰ"
						xSql = xSql & "         WHERE WK_ﾒﾆｭｰ.消費税判断日 >= '" & xstrNewTaxStartDate & "'"
						xSql = xSql & "         GROUP BY"
						xSql = xSql & "               WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD"
						xSql = xSql & "         UNION ALL"
						xSql = xSql & "        SELECT WK_ﾒﾆｭｰ.店舗CD"
						xSql = xSql & "             , (SUM(IsNull(原価金額,0)) / (100+" & xstrOldTaxRate & ")) * 100 AS 原価"
						xSql = xSql & "          FROM " & xSqlTemp & " WK_ﾒﾆｭｰ"
						xSql = xSql & "         WHERE WK_ﾒﾆｭｰ.消費税判断日 <  '" & xstrNewTaxStartDate & "'"
						xSql = xSql & "           AND WK_ﾒﾆｭｰ.消費税判断日 >= '" & xstrOldTaxStartDate & "'"
						xSql = xSql & "         GROUP BY"
						xSql = xSql & "               WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD"
						xSql = xSql & "         UNION ALL"
						xSql = xSql & "        SELECT WK_ﾒﾆｭｰ.店舗CD"
						xSql = xSql & "             , SUM(IsNull(原価金額,0)) AS 原価"
						xSql = xSql & "          FROM " & xSqlTemp & " WK_ﾒﾆｭｰ"
						xSql = xSql & "         WHERE WK_ﾒﾆｭｰ.消費税判断日 < '" & xstrOldTaxStartDate & "'"
						xSql = xSql & "         GROUP BY"
						xSql = xSql & "               WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD"
						xSql = xSql & "       ) WK_ﾒﾆｭｰ"
						xSql = xSql & " GROUP BY"
						xSql = xSql & "       WK_ﾒﾆｭｰ.店舗CD"
					End If
					'SQL実行
					Select case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
						Case SQL_NG
							Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
							apintErrCd = 99
							Exit Function
						Case SQL_DATA_NONE
						Case SQL_SUCCESS
							xarrTenpoDataTbl(P_IDX_KR_ARARI, xTenpoLoop) = CLng(xarrTenpoDataTbl(P_IDX_KR_ARARI, xTenpoLoop)) - CLng(xTempTbl(1, 0))	'既存累計標準粗利
					End Select
				End If
			Next
		End If
	
		
		'勤怠予定を取得 - 【累計予定労働時間】
		xSql = ""
		xSql = xSql & "SELECT WK_勤怠.店舗CD"
		If apintLoopKintaiKbn = 1 Then
			xSql = xSql & "     , SUM(労働時間)"
			xSql = xSql & "  FROM E_人員配置F WK_勤怠"
		Else
			xSql = xSql & "     , SUM(社員H+PAH)"
			xSql = xSql & "  FROM B_勤怠予定ﾃﾞｰﾀ WK_勤怠"
		End If
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       " & xSqlTenpo
		xSql = xSql & "    ON M_店舗.企業CD = WK_勤怠.企業CD"
		xSql = xSql & "   AND M_店舗.店舗CD = WK_勤怠.店舗CD"
		xSql = xSql & " WHERE 年月日 BETWEEN '" & xstrWorkRuiDateFrom & "' AND '" & xstrWorkRuiDateTo & "'"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       WK_勤怠.企業CD, WK_勤怠.店舗CD"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
				apintErrCd = 99
				Exit Function
			Case SQL_DATA_NONE
			Case SQL_SUCCESS
				For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
					For xCol = 0 To UBound(xTempTbl, 2)
						If CStr(xarrTenpoDataTbl(P_IDX_TENPO_CD, xTenpoLoop)) = CStr(xTempTbl(0, xCol)) Then
							xarrTenpoDataTbl(P_IDX_R_WORK_Y,xTenpoLoop) = xTempTbl(1,xCol)	'累計予定労働時間
						End If
					Next
				Next
		End Select
		
		If apintReqKizon = 2 Then
		'前年対比を同一期間で行う場合
			For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
				If CStr(xarrTenpoDataTbl(P_IDX_NEW_FLG, xTenpoLoop)) = "1" Then
					If apintLoopKintaiKbn = 1 Then
						xSql = "SELECT 店舗CD,SUM(労働時間) FROM E_人員配置F"
					Else
						xSql = "SELECT 店舗CD,SUM(社員H+PAH) FROM B_勤怠予定ﾃﾞｰﾀ"
					End If
					xSql = xSql & " WHERE 企業CD = " & apstrLoopKigyoCd
					xSql = xSql & " AND 店舗CD = " & xarrTenpoDataTbl(P_IDX_TENPO_CD,xTenpoLoop)
					xSql = xSql & " AND 年月日 >= '" & xstrWorkRuiDateFrom & "' "
					xSql = xSql & " AND 年月日 <= '" & xstrWorkRuiDateTo & "' "
					If Not (xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop))) Then
						xSql = xSql & " AND 年月日 >= '" & afSetDate(xarrTenpoDataTbl(P_IDX_START_DATE,xTenpoLoop),1) & "'"
					End If
					If Not (xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop))) Then
						xSql = xSql & " AND 年月日 <= '" & xarrTenpoDataTbl(P_IDX_END_DATE,xTenpoLoop) & "'"
					End If
					xSql = xSql & " GROUP BY 企業CD,店舗CD"
					'SQL実行
					Select case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
						Case SQL_NG
							Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
							apintErrCd = 99
							Exit Function
						Case SQL_DATA_NONE
						Case SQL_SUCCESS
							xarrTenpoDataTbl(P_IDX_KR_WORK_Y,xTenpoLoop) = xTempTbl(1,0)	'既存累計予定労働時間
					End Select
				End If
			Next
		End If
		
		'実働時間Fから取得 - 【累計人件費】
		xSql = ""
		xSql = xSql & "SELECT WK_実働.店舗CD"
		xSql = xSql & "     , SUM(人件費)"
		xSql = xSql & "  FROM VA_日別実働時間 WK_実働"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       " & xSqlTenpo
		xSql = xSql & "    ON M_店舗.企業CD = WK_実働.企業CD"
		xSql = xSql & "   AND M_店舗.店舗CD = WK_実働.店舗CD"
		xSql = xSql & " WHERE 年月日 BETWEEN '" & xstrWorkRuiDateFrom & "' AND '" & xstrWorkRuiDateTo & "'"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       WK_実働.企業CD, WK_実働.店舗CD"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
				apintErrCd = 99
				Exit Function
			Case SQL_DATA_NONE
			Case SQL_SUCCESS
				For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
					For xCol = 0 To UBound(xTempTbl, 2)
						If CStr(xarrTenpoDataTbl(P_IDX_TENPO_CD, xTenpoLoop)) = CStr(xTempTbl(0, xCol)) Then
							xarrTenpoDataTbl(P_IDX_R_JINKEN,xTenpoLoop) = xTempTbl(1,xCol)	'累計人件費
						End If
					Next
				Next
		End Select
		'※既存累計人件費は既存累計実労働時間と同時に取得
		
		'実働時間Fから取得 - 【累計実労働時間】
		xSql = ""
		xSql = xSql & "SELECT WK_実働.店舗CD"
		xSql = xSql & "     , SUM(実労働時間)"
		If apintReqJyoken = 3 Or apintReqJyoken = 4 Then
			xSql = xSql & "  FROM VA_日別実働時間 WK_実働"
		Else
			xSql = xSql & "  FROM B_月別実働時間F WK_実働"
		End If
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       " & xSqlTenpo
		xSql = xSql & "    ON M_店舗.企業CD = WK_実働.企業CD"
		xSql = xSql & "   AND M_店舗.店舗CD = WK_実働.店舗CD"
		If apintReqJyoken = 3 Or apintReqJyoken = 4 Then
			xSql = xSql & " WHERE 年月日 BETWEEN '" & apstrLoopRuikeiDateF & "' AND '" & apstrLoopRuikeiDateT & "'"
		Else
			xSql = xSql & " WHERE 年月 BETWEEN '" & apstrLoopRuikeiDateF & "' AND '" & apstrLoopRuikeiDateT & "'"
		End If
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       WK_実働.企業CD, WK_実働.店舗CD"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
				apintErrCd = 99
				Exit Function
			Case SQL_DATA_NONE
			Case SQL_SUCCESS
				For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
					For xCol = 0 To UBound(xTempTbl, 2)
						If CStr(xarrTenpoDataTbl(P_IDX_TENPO_CD, xTenpoLoop)) = CStr(xTempTbl(0, xCol)) Then
							xarrTenpoDataTbl(P_IDX_R_WORK_J,xTenpoLoop) = xTempTbl(1,xCol)	'累計実労働時間
						End If
					Next
				Next
		End Select
		
		If apintReqKizon = 2 Then
			For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
				If CStr(xarrTenpoDataTbl(P_IDX_NEW_FLG, xTenpoLoop)) = "1" Then
					xSql = "SELECT 店舗CD,SUM(実労働時間),SUM(人件費) FROM VA_日別実働時間"
					xSql = xSql & " WHERE 企業CD = " & apstrLoopKigyoCd
					xSql = xSql & " AND 店舗CD = " & xarrTenpoDataTbl(P_IDX_TENPO_CD,xTenpoLoop)
					xSql = xSql & " AND 年月日 >= '" & xstrWorkRuiDateFrom & "'"
					xSql = xSql & " AND 年月日 <= '" & xstrWorkRuiDateTo & "'"
					If Not (xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop))) Then
						xSql = xSql & " AND 年月日 >= '" & afSetDate(xarrTenpoDataTbl(P_IDX_START_DATE,xTenpoLoop),1) & "'"
					End If
					If Not (xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop))) Then
						xSql = xSql & " AND 年月日 <= '" & xarrTenpoDataTbl(P_IDX_END_DATE,xTenpoLoop) & "'"
					End If
					xSql = xSql & " GROUP BY 企業CD,店舗CD"
					'SQL実行
					Select case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
						Case SQL_NG
							Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
							apintErrCd = 99
							Exit Function
						Case SQL_DATA_NONE
						Case SQL_SUCCESS
							xarrTenpoDataTbl(P_IDX_KR_WORK_J,xTenpoLoop) = xTempTbl(1,0)	'既存累計実労働時間
							xarrTenpoDataTbl(P_IDX_KR_JINKEN,xTenpoLoop) = xTempTbl(2,0)	'既存累計人件費
					End Select
				End If
			Next
		End If
		
			
		'実働時間Fから取得(前年分) - 【累計前年実労働時間】
		xSql = ""
		xSql = xSql & "SELECT WK_実働.店舗CD"
		xSql = xSql & "     , SUM(実労働時間)"
		If apintReqJyoken = 3 Or apintReqJyoken = 4 Then
			xSql = xSql & "  FROM VA_日別実働時間 WK_実働"
		Else
			xSql = xSql & "  FROM B_月別実働時間F WK_実働"
		End If
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       " & xSqlTenpo
		xSql = xSql & "    ON M_店舗.企業CD = WK_実働.企業CD"
		xSql = xSql & "   AND M_店舗.店舗CD = WK_実働.店舗CD"
		If apintReqJyoken = 3 Or apintReqJyoken = 4 Then
			xSql = xSql & " WHERE 年月日 BETWEEN '" & xstrZenRuiDateFrom & "' AND '" & xstrZenRuiDateTo & "'"
		Else
			xSql = xSql & " WHERE 年月 BETWEEN '" & xstrZenRuiDateFrom & "' AND '" & xstrZenRuiDateTo & "'"
		End If
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       WK_実働.企業CD, WK_実働.店舗CD"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
				apintErrCd = 99
				Exit Function
			Case SQL_DATA_NONE
			Case SQL_SUCCESS
				For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
					For xCol = 0 To UBound(xTempTbl, 2)
						If CStr(xarrTenpoDataTbl(P_IDX_TENPO_CD, xTenpoLoop)) = CStr(xTempTbl(0, xCol)) Then
							xarrTenpoDataTbl(P_IDX_R_ZEN_WORK_J,xTenpoLoop) = xTempTbl(1,xCol)	'累計前年実労働時間
						End If
					Next
				Next
		End Select

		If apintReqKizon = 2 Then
			For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
				If CStr(xarrTenpoDataTbl(P_IDX_NEW_FLG, xTenpoLoop)) = "1" Then
					xSql = "SELECT 店舗CD,SUM(実労働時間) FROM VA_日別実働時間"
					xSql = xSql & " WHERE 企業CD = " & apstrLoopKigyoCd
					xSql = xSql & " AND 店舗CD = " & xarrTenpoDataTbl(P_IDX_TENPO_CD,xTenpoLoop)
					xSql = xSql & " AND 年月日 >= '" & afSetDate(xstrWorkRuiDateFrom,-1) & "'"
					xSql = xSql & " AND 年月日 <= '" & afSetDate(xstrWorkRuiDateTo,-1) & "'"
					If Not (xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop))) Then
						xSql = xSql & " AND 年月日 >= '" & xarrTenpoDataTbl(P_IDX_START_DATE,xTenpoLoop) & "' "
					End If
					If Not (xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop)) Or xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop) = "9999/99/99") Then
						xSql = xSql & " AND 年月日 <= '" & afSetDate(xarrTenpoDataTbl(P_IDX_END_DATE,xTenpoLoop), -1) & "'"
					End If
					xSql = xSql & " GROUP BY 企業CD,店舗CD"
					'SQL実行
					Select case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
						Case SQL_NG
							Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
							apintErrCd = 99
							Exit Function
						Case SQL_DATA_NONE
						Case SQL_SUCCESS
							xarrTenpoDataTbl(P_IDX_KR_ZEN_WORK_J,xTenpoLoop) = xTempTbl(1,0)	'既存累計前年実労働時間
					End Select
				End If
			Next
		End If
		
	End If
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	'ワークに登録
	For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
		'INSERT文の生成
		xSql = ""
		xSql = xSql & "INSERT INTO SVA_売上報告書"
		xSql = xSql & "     ( SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , 企業名称"
		xSql = xSql & "     , 業態CD"					'0	↓店舗情報配列のインデックス
		xSql = xSql & "     , 業態名称"					'1
		xSql = xSql & "     , 店舗CD"					'2
		xSql = xSql & "     , 店舗名称"					'3
		xSql = xSql & "     , 売上予算"					'4
		xSql = xSql & "     , 売上実績"					'5
		xSql = xSql & "     , 前年実績"					'6
		xSql = xSql & "     , 仕入"						'7
		xSql = xSql & "     , 標準粗利"					'8
		xSql = xSql & "     , 客数"						'9
		xSql = xSql & "     , 前年客数"					'10
		xSql = xSql & "     , 件数"						'11
		xSql = xSql & "     , 人件費"					'12
		xSql = xSql & "     , 予定労働時間"				'13
		xSql = xSql & "     , 実労働時間"				'14
		xSql = xSql & "     , 前年実労働時間"			'15
		xSql = xSql & "     , 既存売上予算"				'16
		xSql = xSql & "     , 既存売上実績"				'17
		xSql = xSql & "     , 既存前年実績"				'18
		xSql = xSql & "     , 既存仕入"					'19
		xSql = xSql & "     , 既存標準粗利"				'20
		xSql = xSql & "     , 既存客数"					'21
		xSql = xSql & "     , 既存前年客数"				'22
		xSql = xSql & "     , 既存件数"					'23
		xSql = xSql & "     , 既存人件費"				'14
		xSql = xSql & "     , 既存予定労働時間"			'25
		xSql = xSql & "     , 既存実労働時間"			'26
		xSql = xSql & "     , 既存前年実労働時間"		'27
		xSql = xSql & "     , 累計売上予算"				'28
		xSql = xSql & "     , 累計売上実績"				'29
		xSql = xSql & "     , 累計前年実績"				'30
		xSql = xSql & "     , 累計仕入"					'31
		xSql = xSql & "     , 累計標準粗利"				'32
		xSql = xSql & "     , 累計客数"					'33
		xSql = xSql & "     , 累計前年客数"				'34
		xSql = xSql & "     , 累計件数"					'35
		xSql = xSql & "     , 累計人件費"				'36
		xSql = xSql & "     , 累計予定労働時間"			'37
		xSql = xSql & "     , 累計実労働時間"			'38
		xSql = xSql & "     , 累計前年実労働時間"		'39
		xSql = xSql & "     , 既存累計売上予算"			'40
		xSql = xSql & "     , 既存累計売上実績"			'41
		xSql = xSql & "     , 既存累計前年実績"			'42
		xSql = xSql & "     , 既存累計仕入"				'43
		xSql = xSql & "     , 既存累計標準粗利"			'44
		xSql = xSql & "     , 既存累計客数"				'45
		xSql = xSql & "     , 既存累計前年客数"			'46
		xSql = xSql & "     , 既存累計件数"				'47
		xSql = xSql & "     , 既存累計人件費"			'48
		xSql = xSql & "     , 既存累計予定労働時間"		'49
		xSql = xSql & "     , 既存累計実労働時間"		'50
		xSql = xSql & "     , 既存累計前年実労働時間"	'51
		xSql = xSql & "     , 席数"						'52
		xSql = xSql & "     , 新店ﾌﾗｸﾞ"					'53
		xSql = xSql & "     , 開始日"					'54
		xSql = xSql & "     , 終了日"					'55
		xSql = xSql & ") VALUES ("
		xSql = xSql & "       '" & apstrSessionID & "'"
		xSql = xSql & "     , '" & apstrSysDate & "'"
		xSql = xSql & "     ,  " & apstrLoopKigyoCd
		If apstrProcIdExtention = "3" Then
			'SVR機能時、企業名を出力しない
			xSql = xSql & "     , NULL"
		Else
			xSql = xSql & "     , '" & apstrLoopKigyoNM & "'"
		End If
		xSql = xSql & "     ,  " & xarrTenpoDataTbl(P_IDX_GYOTAI_CD, xTenpoLoop)
		xSql = xSql & "     , '" & xarrTenpoDataTbl(P_IDX_GYOTAI_NM, xTenpoLoop) & "'"
		xSql = xSql & "     ,  " & xarrTenpoDataTbl(P_IDX_TENPO_CD, xTenpoLoop)
		xSql = xSql & "     , '" & xarrTenpoDataTbl(P_IDX_TENPO_NM, xTenpoLoop) & "'"
		For xCol = 4 To 53
			xSql = xSql & "      , " & xarrTenpoDataTbl(xCol, xTenpoLoop)
		Next
		xSql = xSql & "     , '" & xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop) & "'"
		If xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop) <> "9999/99/99" Then
			xSql = xSql & "     , '" & xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop) & "'"
		Else
			xSql = xSql & "     , ''"
		End If
		xSql = xSql & ")"
		'SQL実行
		If cfExecSql(xSql) = False Then 
			Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
			apintErrCd = 99
			Exit Function
		End If
	Next
	
	If apintReqJyoken = 3 Or apintReqJyoken = 4 Then
		'対象日が1日の時は曜日の取得
		If CStr(xstrDateFrom) = CStr(xstrDateTo) Then
			apstrYoubi = "(" & WeekdayName(Weekday(xstrDateFrom), True) & ")"
			If apintReqJyoken = 3 Then
				apstrYoubi = apstrYoubi & " 　【前年実績：同日】"
			Else
				apstrYoubi = apstrYoubi & " 　【前年実績：同曜日】"
			End If
		End If	
	End If
	
	'正常終了
	afInsertMeisaiWorkData = True
	
End Function
%>


<% 
function afSetDate(pDate,pSpanYear)
Dim xDate
Dim xDiff

	xDate=Dateadd("yyyy",pSpanYear,pDate)
	if apintReqJyoken = "4" then
		xDiff=WeekDay(xDate)-WeekDay(pDate)
		if Abs(xDiff)<4 then
			xDate=Format(DateAdd("d",-xDiff,xDate),"yyyy/mm/dd")
		else
			xDate=Format(DateAdd("d",7-xDiff,xDate),"yyyy/mm/dd")
		end if
	end if

	afSetDate=xDate
	
end function
%>


<%
Function afUpdateWorkData()
'************************************************************************
'*  関数名      : Function afUpdateWorkData()
'*  版数        : 001
'*  機能概要    : SVA_売上報告書の更新
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : 2006/06/16 Ver 6.6.16 ActiveReport2.0対応 by T.Yoshimura
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xarrComItem(10)
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM
	
On Error Resume Next
	
	afUpdateWorkData = False
	
	
	'---------------------------------------------------
	' 帳票表示名称を更新
	'---------------------------------------------------
	If Not cfGetRptDispConf(aplngLogonKigyoCd, Session("wk_BrcCd"), Session("wk_ComType"), "SVA_売上報告書", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afUpdateWorkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gar050")
		apintErrCd = 99
		Exit Function
	End If
	
	xSql = ""
	xSql = xSql & "UPDATE SVA_売上報告書"
	xSql = xSql & "   SET 企業CDL   = IsNull(" & xstrItemKigyoCD_L & ", 0)"
	xSql = xSql & "     , 企業名称L = " & xstrItemKigyoNM_L
	Select Case apstrProcIdExtention
		Case "0"	'通常機能
			xSql = xSql & "     , 企業名称R = " & xstrItemKigyoDisp_R
			xSql = xSql & "     , 企業ヘッダ名称 = NULL"
		Case "1", "2"	'FCｼﾞｰｻﾞｰ機能
			xSql = xSql & "     , 企業名称R = NULL"
			xSql = xSql & "     , 企業ヘッダ名称 = IsNull(" & xstrItemKigyoDisp_R & ", '企業     : ' + Right('       ' + Convert(Varchar,M_企業.企業CD), 8) + ' ' + M_企業.企業略称)"
		Case "3"	'SVR機能
			xSql = xSql & "     , 企業名称R = NULL"
			xSql = xSql & "     , 企業ヘッダ名称 = NULL"
	End Select
	xSql = xSql & "  FROM SVA_売上報告書"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業"
	xSql = xSql & "    ON SVA_売上報告書.企業CD = M_企業.企業CD"
	xSql = xSql & xstrJoinSql
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afUpdateWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
		apintErrCd = 99
		Exit Function
	End If
	
	
	'---------------------------------------------------
	' 店舗別の情報(比率/平均/単価)を更新
	'---------------------------------------------------
	xSql = ""
	xSql = xSql & "UPDATE SVA_売上報告書"
	xSql = xSql & "   SET 売上予算比     = CASE WHEN 売上予算=0     THEN 0 ELSE 売上実績/売上予算*100       END"
	xSql = xSql & "     , 平均売上       = CASE WHEN 件数=0         THEN 0 ELSE 売上実績/件数               END"
	xSql = xSql & "     , 売上前年比     = CASE WHEN 前年実績=0     THEN 0 ELSE 売上実績/前年実績*100       END"
	xSql = xSql & "     , 客数前年比     = CASE WHEN 前年客数=0     THEN 0 ELSE 客数/前年客数*100           END"
	xSql = xSql & "     , 仕入率         = CASE WHEN 売上実績=0     THEN 0 ELSE 仕入/売上実績*100           END"
	xSql = xSql & "     , 標準粗利率     = CASE WHEN 売上実績=0     THEN 0 ELSE 標準粗利/売上実績*100       END"
	xSql = xSql & "     , 客単価         = CASE WHEN 客数=0         THEN 0 ELSE 売上実績/客数               END"
	xSql = xSql & "     , 労働予算比     = CASE WHEN 予定労働時間=0 THEN 0 ELSE 実労働時間/予定労働時間*100 END"
	xSql = xSql & "     , 予定人時売上   = CASE WHEN 予定労働時間=0 THEN 0 ELSE 売上予算/予定労働時間       END"
	xSql = xSql & "     , 実績人時売上   = CASE WHEN 実労働時間=0   THEN 0 ELSE 売上実績/実労働時間         END"
	xSql = xSql & "     , 回転率         = CASE WHEN 件数*席数=0    THEN 0 ELSE 客数/(件数*席数)            END"
	xSql = xSql & "     , 労働時間差異   = 実労働時間 - 前年実労働時間"
	If apblnFlgDispRuikei Then
		xSql = xSql & "     , 累計売上予算比     = CASE WHEN 累計売上予算=0     THEN 0 ELSE 累計売上実績/累計売上予算*100       END"
		xSql = xSql & "     , 累計平均売上       = CASE WHEN 累計件数=0         THEN 0 ELSE 累計売上実績/累計件数               END"
		xSql = xSql & "     , 累計売上前年比     = CASE WHEN 累計前年実績=0     THEN 0 ELSE 累計売上実績/累計前年実績*100       END"
		xSql = xSql & "     , 累計客数前年比     = CASE WHEN 累計前年客数=0     THEN 0 ELSE 累計客数/累計前年客数*100           END"
		xSql = xSql & "     , 累計仕入率         = CASE WHEN 累計売上実績=0     THEN 0 ELSE 累計仕入/累計売上実績*100           END"
		xSql = xSql & "     , 累計標準粗利率     = CASE WHEN 累計売上実績=0     THEN 0 ELSE 累計標準粗利/累計売上実績*100       END"
		xSql = xSql & "     , 累計客単価         = CASE WHEN 累計客数=0         THEN 0 ELSE 累計売上実績/累計客数               END"
		xSql = xSql & "     , 累計労働予算比     = CASE WHEN 累計予定労働時間=0 THEN 0 ELSE 累計実労働時間/累計予定労働時間*100 END"
		xSql = xSql & "     , 累計予定人時売上   = CASE WHEN 累計予定労働時間=0 THEN 0 ELSE 累計売上予算/累計予定労働時間       END"
		xSql = xSql & "     , 累計実績人時売上   = CASE WHEN 累計実労働時間=0   THEN 0 ELSE 累計売上実績/累計実労働時間         END"
		xSql = xSql & "     , 累計回転率         = CASE WHEN 累計件数*席数=0    THEN 0 ELSE 累計客数/(累計件数*席数)            END"
		xSql = xSql & "     , 累計労働時間差異   = 累計実労働時間 - 累計前年実労働時間"
	End If
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	'SQL実行
	If Not cfExecSql(xSql) Then
		Call csOutputLogTxt(err.number, "afUpdateWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
		apintErrCd = 99
		Exit Function
	End If
	'残りのupdate
	xSql = ""
	xSql = xSql & "UPDATE SVA_売上報告書"
	xSql = xSql & "   SET 人時売上予算比 = CASE WHEN 予定人時売上=0 THEN 0 ELSE 実績人時売上/予定人時売上*100 END"
	If apblnFlgDispRuikei Then
		xSql = xSql & "     , 累計人時売上予算比 = CASE WHEN 累計予定人時売上=0 THEN 0 ELSE 累計実績人時売上/累計予定人時売上*100 END"
	End If
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	'SQL実行
	If Not cfExecSql(xSql) Then
		Call csOutputLogTxt(err.number, "afUpdateWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
		apintErrCd = 99
		Exit Function
	End If
	
	'---------------------------------------------------
	' 地区・業態別の情報(合計)を更新
	'---------------------------------------------------
	If apintReqSort <> 3 Then
		xSql = ""
		xSql = xSql & "UPDATE SVA_売上報告書"
		xSql = xSql & "   SET 売上予算合計         = W_売上予算合計"
		xSql = xSql & "     , 売上実績合計         = W_売上実績合計"
		xSql = xSql & "     , 仕入合計             = W_仕入合計"
		xSql = xSql & "     , 標準粗利合計         = W_標準粗利合計"
		xSql = xSql & "     , 件数合計             = W_件数合計"
		xSql = xSql & "     , 前年実績合計         = W_前年実績合計"
		xSql = xSql & "     , 客数合計             = W_客数合計"
		xSql = xSql & "     , 前年客数合計         = W_前年客数合計"
		xSql = xSql & "     , 人件費合計           = W_人件費合計"
		xSql = xSql & "     , 予定労働時間合計     = W_予定労働時間合計"
		xSql = xSql & "     , 実労働時間合計       = W_実労働時間合計"
		xSql = xSql & "     , 前年実労働時間合計   = W_前年実労働時間合計"
		xSql = xSql & "     , 件数ｘ席数合計       = W_件数ｘ席数合計"
		If apintReqKizon <> 0 Then
			xSql = xSql & "     , 既存売上予算合計       = W_既存売上予算合計"
			xSql = xSql & "     , 既存売上実績合計       = W_既存売上実績合計"
			xSql = xSql & "     , 既存仕入合計           = W_既存仕入合計"
			xSql = xSql & "     , 既存標準粗利合計       = W_既存標準粗利合計"
			xSql = xSql & "     , 既存件数合計           = W_既存件数合計"
			xSql = xSql & "     , 既存前年実績合計       = W_既存前年実績合計"
			xSql = xSql & "     , 既存客数合計           = W_既存客数合計"
			xSql = xSql & "     , 既存前年客数合計       = W_既存前年客数合計"
			xSql = xSql & "     , 既存人件費合計         = W_既存人件費合計"
			xSql = xSql & "     , 既存予定労働時間合計   = W_既存予定労働時間合計"
			xSql = xSql & "     , 既存実労働時間合計     = W_既存実労働時間合計"
			xSql = xSql & "     , 既存前年実労働時間合計 = W_既存前年実労働時間合計"
			xSql = xSql & "     , 既存件数ｘ席数合計     = W_既存件数ｘ席数合計"
			xSql = xSql & "     , 新店数合計             = W_新店数合計"
		End If
		If apblnFlgDispRuikei Then
			xSql = xSql & "     , 累計売上予算合計         = W_累計売上予算合計"
			xSql = xSql & "     , 累計売上実績合計         = W_累計売上実績合計"
			xSql = xSql & "     , 累計仕入合計             = W_累計仕入合計"
			xSql = xSql & "     , 累計標準粗利合計         = W_累計標準粗利合計"
			xSql = xSql & "     , 累計件数合計             = W_累計件数合計"
			xSql = xSql & "     , 累計前年実績合計         = W_累計前年実績合計"
			xSql = xSql & "     , 累計客数合計             = W_累計客数合計"
			xSql = xSql & "     , 累計前年客数合計         = W_累計前年客数合計"
			xSql = xSql & "     , 累計人件費合計           = W_累計人件費合計"
			xSql = xSql & "     , 累計予定労働時間合計     = W_累計予定労働時間合計"
			xSql = xSql & "     , 累計実労働時間合計       = W_累計実労働時間合計"
			xSql = xSql & "     , 累計前年実労働時間合計   = W_累計前年実労働時間合計"
			xSql = xSql & "     , 累計件数ｘ席数合計       = W_累計件数ｘ席数合計"
			If apintReqKizon <> 0 Then
				xSql = xSql & "     , 既存累計売上予算合計       = W_既存累計売上予算合計"
				xSql = xSql & "     , 既存累計売上実績合計       = W_既存累計売上実績合計"
				xSql = xSql & "     , 既存累計仕入合計           = W_既存累計仕入合計"
				xSql = xSql & "     , 既存累計標準粗利合計       = W_既存累計標準粗利合計"
				xSql = xSql & "     , 既存累計件数合計           = W_既存累計件数合計"
				xSql = xSql & "     , 既存累計前年実績合計       = W_既存累計前年実績合計"
				xSql = xSql & "     , 既存累計客数合計           = W_既存累計客数合計"
				xSql = xSql & "     , 既存累計前年客数合計       = W_既存累計前年客数合計"
				xSql = xSql & "     , 既存累計人件費合計         = W_既存累計人件費合計"
				xSql = xSql & "     , 既存累計予定労働時間合計   = W_既存累計予定労働時間合計"
				xSql = xSql & "     , 既存累計実労働時間合計     = W_既存累計実労働時間合計"
				xSql = xSql & "     , 既存累計前年実労働時間合計 = W_既存累計前年実労働時間合計"
				xSql = xSql & "     , 既存累計件数ｘ席数合計     = W_既存累計件数ｘ席数合計"
			End If
		End If
		xSql = xSql & "  FROM (SELECT SESSIONID"
		xSql = xSql & "             , 作成日時"
		xSql = xSql & "             , 企業CD"
		xSql = xSql & "             , 業態CD"
		xSql = xSql & "             , SUM(売上予算) AS W_売上予算合計"
		xSql = xSql & "             , SUM(売上実績) AS W_売上実績合計"
		xSql = xSql & "             , SUM(仕入) AS W_仕入合計"
		xSql = xSql & "             , SUM(標準粗利) AS W_標準粗利合計"
		xSql = xSql & "             , SUM(件数) AS W_件数合計"
		xSql = xSql & "             , SUM(前年実績) AS W_前年実績合計"
		xSql = xSql & "             , SUM(客数) AS W_客数合計"
		xSql = xSql & "             , SUM(前年客数) AS W_前年客数合計"
		xSql = xSql & "             , SUM(人件費) AS W_人件費合計"
		xSql = xSql & "             , SUM(予定労働時間) AS W_予定労働時間合計"
		xSql = xSql & "             , SUM(実労働時間) AS W_実労働時間合計"
		xSql = xSql & "             , SUM(前年実労働時間) AS W_前年実労働時間合計"
		xSql = xSql & "             , SUM(件数*席数) AS W_件数ｘ席数合計"
		xSql = xSql & "             , SUM(新店ﾌﾗｸﾞ) AS W_新店数合計"
		xSql = xSql & "             , SUM(W_既存売上予算) AS W_既存売上予算合計"
		xSql = xSql & "             , SUM(W_既存売上実績) AS W_既存売上実績合計"
		xSql = xSql & "             , SUM(W_既存仕入) AS W_既存仕入合計"
		xSql = xSql & "             , SUM(W_既存標準粗利) AS W_既存標準粗利合計"
		xSql = xSql & "             , SUM(W_既存件数) AS W_既存件数合計"
		xSql = xSql & "             , SUM(W_既存前年実績) AS W_既存前年実績合計"
		xSql = xSql & "             , SUM(W_既存客数) AS W_既存客数合計"
		xSql = xSql & "             , SUM(W_既存前年客数) AS W_既存前年客数合計"
		xSql = xSql & "             , SUM(W_既存人件費) AS W_既存人件費合計"
		xSql = xSql & "             , SUM(W_既存予定労働時間) AS W_既存予定労働時間合計"
		xSql = xSql & "             , SUM(W_既存実労働時間) AS W_既存実労働時間合計"
		xSql = xSql & "             , SUM(W_既存前年実労働時間) AS W_既存前年実労働時間合計"
		xSql = xSql & "             , SUM(W_既存件数ｘ席数) AS W_既存件数ｘ席数合計"
		If apblnFlgDispRuikei Then
			xSql = xSql & "             , SUM(累計売上予算) AS W_累計売上予算合計"
			xSql = xSql & "             , SUM(累計売上実績) AS W_累計売上実績合計"
			xSql = xSql & "             , SUM(累計仕入) AS W_累計仕入合計"
			xSql = xSql & "             , SUM(累計標準粗利) AS W_累計標準粗利合計"
			xSql = xSql & "             , SUM(累計件数) AS W_累計件数合計"
			xSql = xSql & "             , SUM(累計前年実績) AS W_累計前年実績合計"
			xSql = xSql & "             , SUM(累計客数) AS W_累計客数合計"
			xSql = xSql & "             , SUM(累計前年客数) AS W_累計前年客数合計"
			xSql = xSql & "             , SUM(累計人件費) AS W_累計人件費合計"
			xSql = xSql & "             , SUM(累計予定労働時間) AS W_累計予定労働時間合計"
			xSql = xSql & "             , SUM(累計実労働時間) AS W_累計実労働時間合計"
			xSql = xSql & "             , SUM(累計前年実労働時間) AS W_累計前年実労働時間合計"
			xSql = xSql & "             , SUM(累計件数*席数) AS W_累計件数ｘ席数合計"
			xSql = xSql & "             , SUM(W_既存累計売上予算) AS W_既存累計売上予算合計"
			xSql = xSql & "             , SUM(W_既存累計売上実績) AS W_既存累計売上実績合計"
			xSql = xSql & "             , SUM(W_既存累計仕入) AS W_既存累計仕入合計"
			xSql = xSql & "             , SUM(W_既存累計標準粗利) AS W_既存累計標準粗利合計"
			xSql = xSql & "             , SUM(W_既存累計件数) AS W_既存累計件数合計"
			xSql = xSql & "             , SUM(W_既存累計前年実績) AS W_既存累計前年実績合計"
			xSql = xSql & "             , SUM(W_既存累計客数) AS W_既存累計客数合計"
			xSql = xSql & "             , SUM(W_既存累計前年客数) AS W_既存累計前年客数合計"
			xSql = xSql & "             , SUM(W_既存累計人件費) AS W_既存累計人件費合計"
			xSql = xSql & "             , SUM(W_既存累計予定労働時間) AS W_既存累計予定労働時間合計"
			xSql = xSql & "             , SUM(W_既存累計実労働時間) AS W_既存累計実労働時間合計"
			xSql = xSql & "             , SUM(W_既存累計前年実労働時間) AS W_既存累計前年実労働時間合計"
			xSql = xSql & "             , SUM(W_既存累計件数ｘ席数) AS W_既存累計件数ｘ席数合計"
		End If
		xSql = xSql & "          FROM (SELECT SESSIONID"
		xSql = xSql & "                     , 作成日時"
		xSql = xSql & "                     , 企業CD"
		xSql = xSql & "                     , 業態CD"
		xSql = xSql & "                     , 売上予算"
		xSql = xSql & "                     , 売上実績"
		xSql = xSql & "                     , 仕入"
		xSql = xSql & "                     , 標準粗利"
		xSql = xSql & "                     , 件数"
		xSql = xSql & "                     , 前年実績"
		xSql = xSql & "                     , 客数"
		xSql = xSql & "                     , 前年客数"
		xSql = xSql & "                     , 人件費"
		xSql = xSql & "                     , 予定労働時間"
		xSql = xSql & "                     , 実労働時間"
		xSql = xSql & "                     , 前年実労働時間"
		xSql = xSql & "                     , 席数"
		xSql = xSql & "                     , 新店ﾌﾗｸﾞ"
		If apintReqKizon = 2 then
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存売上予算       ELSE 売上予算       END) AS W_既存売上予算"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存売上実績       ELSE 売上実績       END) AS W_既存売上実績"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存仕入           ELSE 仕入           END) AS W_既存仕入"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存標準粗利       ELSE 標準粗利       END) AS W_既存標準粗利"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存件数           ELSE 件数           END) AS W_既存件数"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存前年実績       ELSE 前年実績       END) AS W_既存前年実績"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存客数           ELSE 客数           END) AS W_既存客数"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存前年客数       ELSE 前年客数       END) AS W_既存前年客数"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存人件費         ELSE 人件費         END) AS W_既存人件費"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存予定労働時間   ELSE 予定労働時間   END) AS W_既存予定労働時間"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存実労働時間     ELSE 実労働時間     END) AS W_既存実労働時間"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存前年実労働時間 ELSE 前年実労働時間 END) AS W_既存前年実労働時間"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存件数*席数      ELSE 件数*席数      END) AS W_既存件数ｘ席数"
		Else
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 売上予算       END) AS W_既存売上予算"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 売上実績       END) AS W_既存売上実績"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 仕入           END) AS W_既存仕入"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 標準粗利       END) AS W_既存標準粗利"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 件数           END) AS W_既存件数"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 前年実績       END) AS W_既存前年実績"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 客数           END) AS W_既存客数"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 前年客数       END) AS W_既存前年客数"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 人件費         END) AS W_既存人件費"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 予定労働時間   END) AS W_既存予定労働時間"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 実労働時間     END) AS W_既存実労働時間"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 前年実労働時間 END) AS W_既存前年実労働時間"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 件数*席数      END) AS W_既存件数ｘ席数"
		End If
		If apblnFlgDispRuikei Then
			xSql = xSql & "                     , 累計売上予算"
			xSql = xSql & "                     , 累計売上実績"
			xSql = xSql & "                     , 累計仕入"
			xSql = xSql & "                     , 累計標準粗利"
			xSql = xSql & "                     , 累計件数"
			xSql = xSql & "                     , 累計前年実績"
			xSql = xSql & "                     , 累計客数"
			xSql = xSql & "                     , 累計前年客数"
			xSql = xSql & "                     , 累計人件費"
			xSql = xSql & "                     , 累計予定労働時間"
			xSql = xSql & "                     , 累計実労働時間"
			xSql = xSql & "                     , 累計前年実労働時間"
			If apintReqKizon = 2 Then
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計売上予算       ELSE 累計売上予算       END) AS W_既存累計売上予算"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計売上実績       ELSE 累計売上実績       END) AS W_既存累計売上実績"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計仕入           ELSE 累計仕入           END) AS W_既存累計仕入"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計標準粗利       ELSE 累計標準粗利       END) AS W_既存累計標準粗利"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計件数           ELSE 累計件数           END) AS W_既存累計件数"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計前年実績       ELSE 累計前年実績       END) AS W_既存累計前年実績"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計客数           ELSE 累計客数           END) AS W_既存累計客数"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計前年客数       ELSE 累計前年客数       END) AS W_既存累計前年客数"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計人件費         ELSE 累計人件費         END) AS W_既存累計人件費"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計予定労働時間   ELSE 累計予定労働時間   END) AS W_既存累計予定労働時間"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計実労働時間     ELSE 累計実労働時間     END) AS W_既存累計実労働時間"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計前年実労働時間 ELSE 累計前年実労働時間 END) AS W_既存累計前年実労働時間"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計件数*席数      ELSE 累計件数*席数      END) AS W_既存累計件数ｘ席数"
			Else
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計売上予算       END) AS W_既存累計売上予算"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計売上実績       END) AS W_既存累計売上実績"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計仕入           END) AS W_既存累計仕入"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計標準粗利       END) AS W_既存累計標準粗利"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計件数           END) AS W_既存累計件数"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計前年実績       END) AS W_既存累計前年実績"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計客数           END) AS W_既存累計客数"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計前年客数       END) AS W_既存累計前年客数"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計人件費         END) AS W_既存累計人件費"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計予定労働時間   END) AS W_既存累計予定労働時間"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計実労働時間     END) AS W_既存累計実労働時間"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計前年実労働時間 END) AS W_既存累計前年実労働時間"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計件数*席数      END) AS W_既存累計件数ｘ席数"
			End If
		End If
		xSql = xSql & "                  FROM SVA_売上報告書"
		xSql = xSql & "                 WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "                   AND 作成日時 = '" & apstrSysDate & "'"
		xSql = xSql & "               ) AS W_地区業態0"
		xSql = xSql & "         GROUP BY"
		xSql = xSql & "               SESSIONID"
		xSql = xSql & "             , 作成日時"
		xSql = xSql & "             , 企業CD"
		xSql = xSql & "             , 業態CD"
		xSql = xSql & "       ) AS W_地区業態"
		xSql = xSql & " WHERE SVA_売上報告書.SESSIONID = W_地区業態.SESSIONID"
		xSql = xSql & "   AND SVA_売上報告書.作成日時  = W_地区業態.作成日時"
		xSql = xSql & "   AND SVA_売上報告書.企業CD    = W_地区業態.企業CD"
		xSql = xSql & "   AND SVA_売上報告書.業態CD    = W_地区業態.業態CD"
		'SQL実行
		If Not cfExecSql(xSql) Then
			Call csOutputLogTxt(err.number, "afUpdateWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
			apintErrCd = 99
			Exit Function
		End If
	End If
	
	'---------------------------------------------------
	' 地区・業態別の情報(比率/平均/単価)を更新
	'---------------------------------------------------
	If apintReqSort <> 3 Then
		xSql = ""
		xSql = xSql & "UPDATE SVA_売上報告書"
		xSql = xSql & "   SET 売上予算比合計         = CASE WHEN 売上予算合計=0         THEN 0 ELSE 売上実績合計/売上予算合計*100                 END"
		xSql = xSql & "     , 平均売上合計           = CASE WHEN 件数合計=0             THEN 0 ELSE 売上実績合計/件数合計                         END"
		xSql = xSql & "     , 売上前年比合計         = CASE WHEN 前年実績合計=0         THEN 0 ELSE 売上実績合計/前年実績合計*100                 END"
		xSql = xSql & "     , 客数前年比合計         = CASE WHEN 前年客数合計=0         THEN 0 ELSE 客数合計/前年客数合計*100                     END"
		xSql = xSql & "     , 仕入率合計             = CASE WHEN 売上実績合計=0         THEN 0 ELSE 仕入合計/売上実績合計*100                 END"
		xSql = xSql & "     , 標準粗利率合計         = CASE WHEN 売上実績合計=0         THEN 0 ELSE 標準粗利合計/売上実績合計*100                 END"
		xSql = xSql & "     , 客単価合計             = CASE WHEN 客数合計=0             THEN 0 ELSE 売上実績合計/客数合計                         END"
		xSql = xSql & "     , 労働予算比合計         = CASE WHEN 予定労働時間合計=0     THEN 0 ELSE 実労働時間合計/予定労働時間合計*100           END"
		xSql = xSql & "     , 予定人時売上合計       = CASE WHEN 予定労働時間合計=0     THEN 0 ELSE 売上予算合計/予定労働時間合計                 END"
		xSql = xSql & "     , 実績人時売上合計       = CASE WHEN 実労働時間合計=0       THEN 0 ELSE 売上実績合計/実労働時間合計                   END"
		xSql = xSql & "     , 回転率合計             = CASE WHEN 件数ｘ席数合計=0       THEN 0 ELSE 客数合計/件数ｘ席数合計                       END"
		xSql = xSql & "     , 労働時間差異合計       = 実労働時間合計 - 前年実労働時間合計"
		If apintReqKizon <> 0 Then
			xSql = xSql & "     , 既存売上予算比合計     = CASE WHEN 既存売上予算合計=0     THEN 0 ELSE 既存売上実績合計/既存売上予算合計*100         END"
			xSql = xSql & "     , 既存平均売上合計       = CASE WHEN 既存件数合計=0         THEN 0 ELSE 既存売上実績合計/既存件数合計                 END"
			xSql = xSql & "     , 既存売上前年比合計     = CASE WHEN 既存前年実績合計=0     THEN 0 ELSE 既存売上実績合計/既存前年実績合計*100         END"
			xSql = xSql & "     , 既存客数前年比合計     = CASE WHEN 既存前年客数合計=0     THEN 0 ELSE 既存客数合計/既存前年客数合計*100             END"
			xSql = xSql & "     , 既存仕入率合計         = CASE WHEN 既存売上実績合計=0     THEN 0 ELSE 既存仕入合計/既存売上実績合計*100         END"
			xSql = xSql & "     , 既存標準粗利率合計     = CASE WHEN 既存売上実績合計=0     THEN 0 ELSE 既存標準粗利合計/既存売上実績合計*100         END"
			xSql = xSql & "     , 既存客単価合計         = CASE WHEN 既存客数合計=0         THEN 0 ELSE 既存売上実績合計/既存客数合計                 END"
			xSql = xSql & "     , 既存労働予算比合計     = CASE WHEN 既存予定労働時間合計=0 THEN 0 ELSE 既存実労働時間合計/既存予定労働時間合計*100   END"
			xSql = xSql & "     , 既存予定人時売上合計   = CASE WHEN 既存予定労働時間合計=0 THEN 0 ELSE 既存売上予算合計/既存予定労働時間合計         END"
			xSql = xSql & "     , 既存実績人時売上合計   = CASE WHEN 既存実労働時間合計=0   THEN 0 ELSE 既存売上実績合計/既存実労働時間合計           END"
			xSql = xSql & "     , 既存回転率合計         = CASE WHEN 既存件数ｘ席数合計=0   THEN 0 ELSE 既存客数合計/既存件数ｘ席数合計               END"
			xSql = xSql & "     , 既存労働時間差異合計   = 既存実労働時間合計 - 既存前年実労働時間合計"
		End If
		If apblnFlgDispRuikei Then
			xSql = xSql & "     , 累計売上予算比合計         = CASE WHEN 累計売上予算合計=0         THEN 0 ELSE 累計売上実績合計/累計売上予算合計*100                 END"
			xSql = xSql & "     , 累計平均売上合計           = CASE WHEN 累計件数合計=0             THEN 0 ELSE 累計売上実績合計/累計件数合計                         END"
			xSql = xSql & "     , 累計売上前年比合計         = CASE WHEN 累計前年実績合計=0         THEN 0 ELSE 累計売上実績合計/累計前年実績合計*100                 END"
			xSql = xSql & "     , 累計客数前年比合計         = CASE WHEN 累計前年客数合計=0         THEN 0 ELSE 累計客数合計/累計前年客数合計*100                     END"
			xSql = xSql & "     , 累計仕入率合計             = CASE WHEN 累計売上実績合計=0         THEN 0 ELSE 累計仕入合計/累計売上実績合計*100                 END"
			xSql = xSql & "     , 累計標準粗利率合計         = CASE WHEN 累計売上実績合計=0         THEN 0 ELSE 累計標準粗利合計/累計売上実績合計*100                 END"
			xSql = xSql & "     , 累計客単価合計             = CASE WHEN 累計客数合計=0             THEN 0 ELSE 累計売上実績合計/累計客数合計                         END"
			xSql = xSql & "     , 累計労働予算比合計         = CASE WHEN 累計予定労働時間合計=0     THEN 0 ELSE 累計実労働時間合計/累計予定労働時間合計*100           END"
			xSql = xSql & "     , 累計予定人時売上合計       = CASE WHEN 累計予定労働時間合計=0     THEN 0 ELSE 累計売上予算合計/累計予定労働時間合計                 END"
			xSql = xSql & "     , 累計実績人時売上合計       = CASE WHEN 累計実労働時間合計=0       THEN 0 ELSE 累計売上実績合計/累計実労働時間合計                   END"
			xSql = xSql & "     , 累計回転率合計             = CASE WHEN 累計件数ｘ席数合計=0       THEN 0 ELSE 累計客数合計/累計件数ｘ席数合計                       END"
			xSql = xSql & "     , 累計労働時間差異合計       = 累計実労働時間合計 - 累計前年実労働時間合計"
			If apintReqKizon <> 0 Then
				xSql = xSql & "     , 既存累計売上予算比合計     = CASE WHEN 既存累計売上予算合計=0     THEN 0 ELSE 既存累計売上実績合計/既存累計売上予算合計*100         END"
				xSql = xSql & "     , 既存累計平均売上合計       = CASE WHEN 既存累計件数合計=0         THEN 0 ELSE 既存累計売上実績合計/既存累計件数合計                 END"
				xSql = xSql & "     , 既存累計売上前年比合計     = CASE WHEN 既存累計前年実績合計=0     THEN 0 ELSE 既存累計売上実績合計/既存累計前年実績合計*100         END"
				xSql = xSql & "     , 既存累計客数前年比合計     = CASE WHEN 既存累計前年客数合計=0     THEN 0 ELSE 既存累計客数合計/既存累計前年客数合計*100             END"
				xSql = xSql & "     , 既存累計仕入率合計         = CASE WHEN 既存累計売上実績合計=0     THEN 0 ELSE 既存累計仕入合計/既存累計売上実績合計*100         END"
				xSql = xSql & "     , 既存累計標準粗利率合計     = CASE WHEN 既存累計売上実績合計=0     THEN 0 ELSE 既存累計標準粗利合計/既存累計売上実績合計*100         END"
				xSql = xSql & "     , 既存累計客単価合計         = CASE WHEN 既存累計客数合計=0         THEN 0 ELSE 既存累計売上実績合計/既存累計客数合計                 END"
				xSql = xSql & "     , 既存累計労働予算比合計     = CASE WHEN 既存累計予定労働時間合計=0 THEN 0 ELSE 既存累計実労働時間合計/既存累計予定労働時間合計*100   END"
				xSql = xSql & "     , 既存累計予定人時売上合計   = CASE WHEN 既存累計予定労働時間合計=0 THEN 0 ELSE 既存累計売上予算合計/既存累計予定労働時間合計         END"
				xSql = xSql & "     , 既存累計実績人時売上合計   = CASE WHEN 既存累計実労働時間合計=0   THEN 0 ELSE 既存累計売上実績合計/既存累計実労働時間合計           END"
				xSql = xSql & "     , 既存累計回転率合計         = CASE WHEN 既存累計件数ｘ席数合計=0   THEN 0 ELSE 既存累計客数合計/既存累計件数ｘ席数合計               END"
				xSql = xSql & "     , 既存累計労働時間差異合計   = 既存累計実労働時間合計 - 既存累計前年実労働時間合計"
			End If
		End If
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
		'SQL実行
		If Not cfExecSql(xSql) Then
			Call csOutputLogTxt(err.number, "afUpdateWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
			apintErrCd = 99
			Exit Function
		End If
		'残りのupdate
		xSql = ""
		xSql = xSql & "UPDATE SVA_売上報告書"
		xSql = xSql & "   SET 人時売上予算比合計     = CASE WHEN 予定人時売上合計=0     THEN 0 ELSE 実績人時売上合計/予定人時売上合計*100         END"
		If apintReqKizon <> 0 Then
			xSql = xSql & "     , 既存人時売上予算比合計 = CASE WHEN 既存予定人時売上合計=0 THEN 0 ELSE 既存実績人時売上合計/既存予定人時売上合計*100 END"
		End If
		If apblnFlgDispRuikei Then
			xSql = xSql & "     , 累計人時売上予算比合計     = CASE WHEN 累計予定人時売上合計=0     THEN 0 ELSE 累計実績人時売上合計/累計予定人時売上合計*100       END"
			If apintReqKizon <> 0 Then
				xSql = xSql & "     , 既存累計人時売上予算比合計 = CASE WHEN 既存累計予定人時売上合計=0 THEN 0 ELSE 既存累計実績人時売上合計/既存累計予定人時売上合計*100 END"
			End If
		End If
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
		'SQL実行
		If Not cfExecSql(xSql) Then
			Call csOutputLogTxt(err.number, "afUpdateWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
			apintErrCd = 99
			Exit Function
		End If
	End If
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'---------------------------------------------------
	' 企業別の情報(合計)を更新
	'　　※SVR機能時は企業計を出力しない
	'---------------------------------------------------
	If apstrProcIdExtention <> "3" Then
		xSql = ""
		xSql = xSql & "UPDATE SVA_売上報告書"
		xSql = xSql & "   SET 売上予算企業合計         = W_売上予算企業合計"
		xSql = xSql & "     , 売上実績企業合計         = W_売上実績企業合計"
		xSql = xSql & "     , 仕入企業合計             = W_仕入企業合計"
		xSql = xSql & "     , 標準粗利企業合計         = W_標準粗利企業合計"
		xSql = xSql & "     , 件数企業合計             = W_件数企業合計"
		xSql = xSql & "     , 前年実績企業合計         = W_前年実績企業合計"
		xSql = xSql & "     , 客数企業合計             = W_客数企業合計"
		xSql = xSql & "     , 前年客数企業合計         = W_前年客数企業合計"
		xSql = xSql & "     , 人件費企業合計           = W_人件費企業合計"
		xSql = xSql & "     , 予定労働時間企業合計     = W_予定労働時間企業合計"
		xSql = xSql & "     , 実労働時間企業合計       = W_実労働時間企業合計"
		xSql = xSql & "     , 前年実労働時間企業合計   = W_前年実労働時間企業合計"
		xSql = xSql & "     , 件数ｘ席数企業合計       = W_件数ｘ席数企業合計"
		If apintReqKizon <> 0 Then
			xSql = xSql & "     , 既存売上予算企業合計       = W_既存売上予算企業合計"
			xSql = xSql & "     , 既存売上実績企業合計       = W_既存売上実績企業合計"
			xSql = xSql & "     , 既存仕入企業合計           = W_既存仕入企業合計"
			xSql = xSql & "     , 既存標準粗利企業合計       = W_既存標準粗利企業合計"
			xSql = xSql & "     , 既存件数企業合計           = W_既存件数企業合計"
			xSql = xSql & "     , 既存前年実績企業合計       = W_既存前年実績企業合計"
			xSql = xSql & "     , 既存客数企業合計           = W_既存客数企業合計"
			xSql = xSql & "     , 既存前年客数企業合計       = W_既存前年客数企業合計"
			xSql = xSql & "     , 既存人件費企業合計         = W_既存人件費企業合計"
			xSql = xSql & "     , 既存予定労働時間企業合計   = W_既存予定労働時間企業合計"
			xSql = xSql & "     , 既存実労働時間企業合計     = W_既存実労働時間企業合計"
			xSql = xSql & "     , 既存前年実労働時間企業合計 = W_既存前年実労働時間企業合計"
			xSql = xSql & "     , 既存件数ｘ席数企業合計     = W_既存件数ｘ席数企業合計"
			xSql = xSql & "     , 新店数企業合計             = W_新店数企業合計"
		End If
		If apblnFlgDispRuikei Then
			xSql = xSql & "     , 累計売上予算企業合計       = W_累計売上予算企業合計"
			xSql = xSql & "     , 累計売上実績企業合計       = W_累計売上実績企業合計"
			xSql = xSql & "     , 累計仕入企業合計           = W_累計仕入企業合計"
			xSql = xSql & "     , 累計標準粗利企業合計       = W_累計標準粗利企業合計"
			xSql = xSql & "     , 累計件数企業合計           = W_累計件数企業合計"
			xSql = xSql & "     , 累計前年実績企業合計       = W_累計前年実績企業合計"
			xSql = xSql & "     , 累計客数企業合計           = W_累計客数企業合計"
			xSql = xSql & "     , 累計前年客数企業合計       = W_累計前年客数企業合計"
			xSql = xSql & "     , 累計人件費企業合計         = W_累計人件費企業合計"
			xSql = xSql & "     , 累計予定労働時間企業合計   = W_累計予定労働時間企業合計"
			xSql = xSql & "     , 累計実労働時間企業合計     = W_累計実労働時間企業合計"
			xSql = xSql & "     , 累計前年実労働時間企業合計 = W_累計前年実労働時間企業合計"
			xSql = xSql & "     , 累計件数ｘ席数企業合計     = W_累計件数ｘ席数企業合計"
			If apintReqKizon <> 0 Then
				xSql = xSql & "     , 既存累計売上予算企業合計       = W_既存累計売上予算企業合計"
				xSql = xSql & "     , 既存累計売上実績企業合計       = W_既存累計売上実績企業合計"
				xSql = xSql & "     , 既存累計仕入企業合計           = W_既存累計仕入企業合計"
				xSql = xSql & "     , 既存累計標準粗利企業合計       = W_既存累計標準粗利企業合計"
				xSql = xSql & "     , 既存累計件数企業合計           = W_既存累計件数企業合計"
				xSql = xSql & "     , 既存累計前年実績企業合計       = W_既存累計前年実績企業合計"
				xSql = xSql & "     , 既存累計客数企業合計           = W_既存累計客数企業合計"
				xSql = xSql & "     , 既存累計前年客数企業合計       = W_既存累計前年客数企業合計"
				xSql = xSql & "     , 既存累計人件費企業合計         = W_既存累計人件費企業合計"
				xSql = xSql & "     , 既存累計予定労働時間企業合計   = W_既存累計予定労働時間企業合計"
				xSql = xSql & "     , 既存累計実労働時間企業合計     = W_既存累計実労働時間企業合計"
				xSql = xSql & "     , 既存累計前年実労働時間企業合計 = W_既存累計前年実労働時間企業合計"
				xSql = xSql & "     , 既存累計件数ｘ席数企業合計     = W_既存累計件数ｘ席数企業合計"
			End If
		End If
		xSql = xSql & "  FROM (SELECT SESSIONID"
		xSql = xSql & "             , 作成日時"
		xSql = xSql & "             , 企業CD"
		xSql = xSql & "             , SUM(売上予算)             AS W_売上予算企業合計"
		xSql = xSql & "             , SUM(売上実績)             AS W_売上実績企業合計"
		xSql = xSql & "             , SUM(仕入)                 AS W_仕入企業合計"
		xSql = xSql & "             , SUM(標準粗利)             AS W_標準粗利企業合計"
		xSql = xSql & "             , SUM(件数)                 AS W_件数企業合計"
		xSql = xSql & "             , SUM(前年実績)             AS W_前年実績企業合計"
		xSql = xSql & "             , SUM(客数)                 AS W_客数企業合計"
		xSql = xSql & "             , SUM(前年客数)             AS W_前年客数企業合計"
		xSql = xSql & "             , SUM(人件費)               AS W_人件費企業合計"
		xSql = xSql & "             , SUM(予定労働時間)         AS W_予定労働時間企業合計"
		xSql = xSql & "             , SUM(実労働時間)           AS W_実労働時間企業合計"
		xSql = xSql & "             , SUM(前年実労働時間)       AS W_前年実労働時間企業合計"
		xSql = xSql & "             , SUM(件数*席数)            AS W_件数ｘ席数企業合計"
		xSql = xSql & "             , SUM(W_既存売上予算)       AS W_既存売上予算企業合計"
		xSql = xSql & "             , SUM(W_既存売上実績)       AS W_既存売上実績企業合計"
		xSql = xSql & "             , SUM(W_既存仕入)           AS W_既存仕入企業合計"
		xSql = xSql & "             , SUM(W_既存標準粗利)       AS W_既存標準粗利企業合計"
		xSql = xSql & "             , SUM(W_既存件数)           AS W_既存件数企業合計"
		xSql = xSql & "             , SUM(W_既存前年実績)       AS W_既存前年実績企業合計"
		xSql = xSql & "             , SUM(W_既存客数)           AS W_既存客数企業合計"
		xSql = xSql & "             , SUM(W_既存前年客数)       AS W_既存前年客数企業合計"
		xSql = xSql & "             , SUM(W_既存人件費)         AS W_既存人件費企業合計"
		xSql = xSql & "             , SUM(W_既存予定労働時間)   AS W_既存予定労働時間企業合計"
		xSql = xSql & "             , SUM(W_既存実労働時間)     AS W_既存実労働時間企業合計"
		xSql = xSql & "             , SUM(W_既存前年実労働時間) AS W_既存前年実労働時間企業合計"
		xSql = xSql & "             , SUM(W_既存件数ｘ席数)     AS W_既存件数ｘ席数企業合計"
		xSql = xSql & "             , SUM(新店ﾌﾗｸﾞ)             AS W_新店数企業合計"
		If apblnFlgDispRuikei Then
			xSql = xSql & "             , SUM(累計売上予算)             AS W_累計売上予算企業合計"
			xSql = xSql & "             , SUM(累計売上実績)             AS W_累計売上実績企業合計"
			xSql = xSql & "             , SUM(累計仕入)                 AS W_累計仕入企業合計"
			xSql = xSql & "             , SUM(累計標準粗利)             AS W_累計標準粗利企業合計"
			xSql = xSql & "             , SUM(累計件数)                 AS W_累計件数企業合計"
			xSql = xSql & "             , SUM(累計前年実績)             AS W_累計前年実績企業合計"
			xSql = xSql & "             , SUM(累計客数)                 AS W_累計客数企業合計"
			xSql = xSql & "             , SUM(累計前年客数)             AS W_累計前年客数企業合計"
			xSql = xSql & "             , SUM(累計人件費)               AS W_累計人件費企業合計"
			xSql = xSql & "             , SUM(累計予定労働時間)         AS W_累計予定労働時間企業合計"
			xSql = xSql & "             , SUM(累計実労働時間)           AS W_累計実労働時間企業合計"
			xSql = xSql & "             , SUM(累計前年実労働時間)       AS W_累計前年実労働時間企業合計"
			xSql = xSql & "             , SUM(累計件数*席数)            AS W_累計件数ｘ席数企業合計"
			xSql = xSql & "             , SUM(W_既存累計売上予算)       AS W_既存累計売上予算企業合計"
			xSql = xSql & "             , SUM(W_既存累計売上実績)       AS W_既存累計売上実績企業合計"
			xSql = xSql & "             , SUM(W_既存累計仕入)           AS W_既存累計仕入企業合計"
			xSql = xSql & "             , SUM(W_既存累計標準粗利)       AS W_既存累計標準粗利企業合計"
			xSql = xSql & "             , SUM(W_既存累計件数)           AS W_既存累計件数企業合計"
			xSql = xSql & "             , SUM(W_既存累計前年実績)       AS W_既存累計前年実績企業合計"
			xSql = xSql & "             , SUM(W_既存累計客数)           AS W_既存累計客数企業合計"
			xSql = xSql & "             , SUM(W_既存累計前年客数)       AS W_既存累計前年客数企業合計"
			xSql = xSql & "             , SUM(W_既存累計人件費)         AS W_既存累計人件費企業合計"
			xSql = xSql & "             , SUM(W_既存累計予定労働時間)   AS W_既存累計予定労働時間企業合計"
			xSql = xSql & "             , SUM(W_既存累計実労働時間)     AS W_既存累計実労働時間企業合計"
			xSql = xSql & "             , SUM(W_既存累計前年実労働時間) AS W_既存累計前年実労働時間企業合計"
			xSql = xSql & "             , SUM(W_既存累計件数ｘ席数)     AS W_既存累計件数ｘ席数企業合計"
		End If
		xSql = xSql & "          FROM (SELECT SESSIONID"
		xSql = xSql & "                     , 作成日時"
		xSql = xSql & "                     , 企業CD"
		xSql = xSql & "                     , 売上予算"
		xSql = xSql & "                     , 売上実績"
		xSql = xSql & "                     , 仕入"
		xSql = xSql & "                     , 標準粗利"
		xSql = xSql & "                     , 件数"
		xSql = xSql & "                     , 前年実績"
		xSql = xSql & "                     , 客数"
		xSql = xSql & "                     , 前年客数"
		xSql = xSql & "                     , 人件費"
		xSql = xSql & "                     , 予定労働時間"
		xSql = xSql & "                     , 実労働時間"
		xSql = xSql & "                     , 前年実労働時間"
		xSql = xSql & "                     , 席数"
		xSql = xSql & "                     , 新店ﾌﾗｸﾞ"
		If apintReqKizon = 2 Then
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存売上予算       ELSE 売上予算       END) AS W_既存売上予算"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存売上実績       ELSE 売上実績       END) AS W_既存売上実績"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存仕入           ELSE 仕入           END) AS W_既存仕入"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存標準粗利       ELSE 標準粗利       END) AS W_既存標準粗利"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存件数           ELSE 件数           END) AS W_既存件数"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存前年実績       ELSE 前年実績       END) AS W_既存前年実績"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存客数           ELSE 客数           END) AS W_既存客数"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存前年客数       ELSE 前年客数       END) AS W_既存前年客数"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存人件費         ELSE 人件費         END) AS W_既存人件費"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存予定労働時間   ELSE 予定労働時間   END) AS W_既存予定労働時間"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存実労働時間     ELSE 実労働時間     END) AS W_既存実労働時間"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存前年実労働時間 ELSE 前年実労働時間 END) AS W_既存前年実労働時間"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存件数*席数      ELSE 件数*席数      END) AS W_既存件数ｘ席数"
		Else
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 売上予算       END) AS W_既存売上予算"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 売上実績       END) AS W_既存売上実績"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 仕入           END) AS W_既存仕入"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 標準粗利       END) AS W_既存標準粗利"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 件数           END) AS W_既存件数"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 前年実績       END) AS W_既存前年実績"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 客数           END) AS W_既存客数"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 前年客数       END) AS W_既存前年客数"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 人件費         END) AS W_既存人件費"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 予定労働時間   END) AS W_既存予定労働時間"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 実労働時間     END) AS W_既存実労働時間"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 前年実労働時間 END) AS W_既存前年実労働時間"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 件数*席数      END) AS W_既存件数ｘ席数"
		End If
		If apblnFlgDispRuikei Then
			xSql = xSql & "                     , 累計売上予算"
			xSql = xSql & "                     , 累計売上実績"
			xSql = xSql & "                     , 累計仕入"
			xSql = xSql & "                     , 累計標準粗利"
			xSql = xSql & "                     , 累計件数"
			xSql = xSql & "                     , 累計前年実績"
			xSql = xSql & "                     , 累計客数"
			xSql = xSql & "                     , 累計前年客数"
			xSql = xSql & "                     , 累計人件費"
			xSql = xSql & "                     , 累計予定労働時間"
			xSql = xSql & "                     , 累計実労働時間"
			xSql = xSql & "                     , 累計前年実労働時間"
			If apintReqKizon = 2 Then
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計売上予算       ELSE 累計売上予算       END) AS W_既存累計売上予算"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計売上実績       ELSE 累計売上実績       END) AS W_既存累計売上実績"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計仕入           ELSE 累計仕入           END) AS W_既存累計仕入"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計標準粗利       ELSE 累計標準粗利       END) AS W_既存累計標準粗利"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計件数           ELSE 累計件数           END) AS W_既存累計件数"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計前年実績       ELSE 累計前年実績       END) AS W_既存累計前年実績"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計客数           ELSE 累計客数           END) AS W_既存累計客数"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計前年客数       ELSE 累計前年客数       END) AS W_既存累計前年客数"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計人件費         ELSE 累計人件費         END) AS W_既存累計人件費"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計予定労働時間   ELSE 累計予定労働時間   END) AS W_既存累計予定労働時間"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計実労働時間     ELSE 累計実労働時間     END) AS W_既存累計実労働時間"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計前年実労働時間 ELSE 累計前年実労働時間 END) AS W_既存累計前年実労働時間"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計件数*席数      ELSE 累計件数*席数      END) AS W_既存累計件数ｘ席数"
			Else
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計売上予算       END) AS W_既存累計売上予算"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計売上実績       END) AS W_既存累計売上実績"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計仕入           END) AS W_既存累計仕入"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計標準粗利       END) AS W_既存累計標準粗利"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計件数           END) AS W_既存累計件数"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計前年実績       END) AS W_既存累計前年実績"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計客数           END) AS W_既存累計客数"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計前年客数       END) AS W_既存累計前年客数"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計人件費         END) AS W_既存累計人件費"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計予定労働時間   END) AS W_既存累計予定労働時間"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計実労働時間     END) AS W_既存累計実労働時間"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計前年実労働時間 END) AS W_既存累計前年実労働時間"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計件数*席数      END) AS W_既存累計件数ｘ席数"
			End If
		End If
		xSql = xSql & "                  FROM SVA_売上報告書"
		xSql = xSql & "                 WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "                   AND 作成日時  = '" & apstrSysDate & "'"
		xSql = xSql & "               ) AS W_企業0"
		xSql = xSql & "         GROUP BY"
		xSql = xSql & "               SESSIONID"
		xSql = xSql & "             , 作成日時"
		xSql = xSql & "             , 企業CD"
		xSql = xSql & "       ) AS W_企業"
		xSql = xSql & " WHERE SVA_売上報告書.SESSIONID = W_企業.SESSIONID"
		xSql = xSql & "   AND SVA_売上報告書.作成日時  = W_企業.作成日時"
		xSql = xSql & "   AND SVA_売上報告書.企業CD    = W_企業.企業CD"
		'SQL実行
		If Not cfExecSql(xSql) Then
			Call csOutputLogTxt(err.number, "afUpdateWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
			apintErrCd = 99
			Exit Function
		End If
	End If
	
	'---------------------------------------------------
	' 企業別の情報(比率/平均/単価)を更新
	'　　※SVR機能時は企業計を出力しない
	'---------------------------------------------------
	If apstrProcIdExtention <> "3" Then
		xSql = ""
		xSql = xSql & "UPDATE SVA_売上報告書"
		xSql = xSql & "   SET 売上予算比企業合計         = CASE WHEN 売上予算企業合計=0         THEN 0 ELSE 売上実績企業合計/売上予算企業合計*100                 END"
		xSql = xSql & "     , 平均売上企業合計           = CASE WHEN 件数企業合計=0             THEN 0 ELSE 売上実績企業合計/件数企業合計                         END"
		xSql = xSql & "     , 売上前年比企業合計         = CASE WHEN 前年実績企業合計=0         THEN 0 ELSE 売上実績企業合計/前年実績企業合計*100                 END"
		xSql = xSql & "     , 客数前年比企業合計         = CASE WHEN 前年客数企業合計 =0        THEN 0 ELSE 客数企業合計 /前年客数企業合計 *100                   END"
		xSql = xSql & "     , 仕入率企業合計             = CASE WHEN 売上実績企業合計 =0        THEN 0 ELSE 仕入企業合計 /売上実績企業合計 *100               END"
		xSql = xSql & "     , 標準粗利率企業合計         = CASE WHEN 売上実績企業合計 =0        THEN 0 ELSE 標準粗利企業合計 /売上実績企業合計 *100               END"
		xSql = xSql & "     , 客単価企業合計             = CASE WHEN 客数企業合計=0             THEN 0 ELSE 売上実績企業合計/客数企業合計                         END"
		xSql = xSql & "     , 労働予算比企業合計         = CASE WHEN 予定労働時間企業合計=0     THEN 0 ELSE 実労働時間企業合計/予定労働時間企業合計*100           END"
		xSql = xSql & "     , 予定人時売上企業合計       = CASE WHEN 予定労働時間企業合計=0     THEN 0 ELSE 売上予算企業合計/予定労働時間企業合計                 END"
		xSql = xSql & "     , 実績人時売上企業合計       = CASE WHEN 実労働時間企業合計=0       THEN 0 ELSE 売上実績企業合計/実労働時間企業合計                   END"
		xSql = xSql & "     , 回転率企業合計             = CASE WHEN 件数ｘ席数企業合計=0       THEN 0 ELSE 客数企業合計/件数ｘ席数企業合計                       END"
		xSql = xSql & "     , 労働時間差異企業合計       = 実労働時間企業合計 - 前年実労働時間企業合計"
		If apintReqKizon <> 0 Then
			xSql = xSql & "     , 既存売上予算比企業合計     = CASE WHEN 既存売上予算企業合計=0     THEN 0 ELSE 既存売上実績企業合計/既存売上予算企業合計*100         END"
			xSql = xSql & "     , 既存平均売上企業合計       = CASE WHEN 既存件数企業合計=0         THEN 0 ELSE 既存売上実績企業合計/既存件数企業合計                 END"
			xSql = xSql & "     , 既存売上前年比企業合計     = CASE WHEN 既存前年実績企業合計=0     THEN 0 ELSE 既存売上実績企業合計/既存前年実績企業合計*100         END"
			xSql = xSql & "     , 既存客数前年比企業合計     = CASE WHEN 既存前年客数企業合計 =0    THEN 0 ELSE 既存客数企業合計 /既存前年客数企業合計 *100           END"
			xSql = xSql & "     , 既存仕入率企業合計         = CASE WHEN 既存売上実績企業合計 =0    THEN 0 ELSE 既存仕入企業合計 /既存売上実績企業合計 *100       END"
			xSql = xSql & "     , 既存標準粗利率企業合計     = CASE WHEN 既存売上実績企業合計 =0    THEN 0 ELSE 既存標準粗利企業合計 /既存売上実績企業合計 *100       END"
			xSql = xSql & "     , 既存客単価企業合計         = CASE WHEN 既存客数企業合計=0         THEN 0 ELSE 既存売上実績企業合計/既存客数企業合計                 END"
			xSql = xSql & "     , 既存労働予算比企業合計     = CASE WHEN 既存予定労働時間企業合計=0 THEN 0 ELSE 既存実労働時間企業合計/既存予定労働時間企業合計*100   END"
			xSql = xSql & "     , 既存予定人時売上企業合計   = CASE WHEN 既存予定労働時間企業合計=0 THEN 0 ELSE 既存売上予算企業合計/既存予定労働時間企業合計         END"
			xSql = xSql & "     , 既存実績人時売上企業合計   = CASE WHEN 既存実労働時間企業合計=0   THEN 0 ELSE 既存売上実績企業合計/既存実労働時間企業合計           END"
			xSql = xSql & "     , 既存回転率企業合計         = CASE WHEN 既存件数ｘ席数企業合計=0   THEN 0 ELSE 既存客数企業合計/既存件数ｘ席数企業合計               END"
			xSql = xSql & "     , 既存労働時間差異企業合計   = 既存実労働時間企業合計 - 既存前年実労働時間企業合計"
		End If
		If apblnFlgDispRuikei Then
			xSql = xSql & "     , 累計売上予算比企業合計         = CASE WHEN 累計売上予算企業合計=0         THEN 0 ELSE 累計売上実績企業合計/累計売上予算企業合計*100               END"
			xSql = xSql & "     , 累計平均売上企業合計           = CASE WHEN 累計件数企業合計=0             THEN 0 ELSE 累計売上実績企業合計/累計件数企業合計                       END"
			xSql = xSql & "     , 累計売上前年比企業合計         = CASE WHEN 累計前年実績企業合計=0         THEN 0 ELSE 累計売上実績企業合計/累計前年実績企業合計*100               END"
			xSql = xSql & "     , 累計客数前年比企業合計         = CASE WHEN 累計前年客数企業合計 =0        THEN 0 ELSE 累計客数企業合計 /累計前年客数企業合計 *100                 END"
			xSql = xSql & "     , 累計仕入率企業合計             = CASE WHEN 累計売上実績企業合計 =0        THEN 0 ELSE 累計仕入企業合計 /累計売上実績企業合計 *100             END"
			xSql = xSql & "     , 累計標準粗利率企業合計         = CASE WHEN 累計売上実績企業合計 =0        THEN 0 ELSE 累計標準粗利企業合計 /累計売上実績企業合計 *100             END"
			xSql = xSql & "     , 累計客単価企業合計             = CASE WHEN 累計客数企業合計=0             THEN 0 ELSE 累計売上実績企業合計/累計客数企業合計                       END"
			xSql = xSql & "     , 累計労働予算比企業合計         = CASE WHEN 累計予定労働時間企業合計=0     THEN 0 ELSE 累計実労働時間企業合計/累計予定労働時間企業合計*100         END"
			xSql = xSql & "     , 累計予定人時売上企業合計       = CASE WHEN 累計予定労働時間企業合計=0     THEN 0 ELSE 累計売上予算企業合計/累計予定労働時間企業合計               END"
			xSql = xSql & "     , 累計実績人時売上企業合計       = CASE WHEN 累計実労働時間企業合計=0       THEN 0 ELSE 累計売上実績企業合計/累計実労働時間企業合計                 END"
			xSql = xSql & "     , 累計回転率企業合計             = CASE WHEN 累計件数ｘ席数企業合計=0       THEN 0 ELSE 累計客数企業合計/累計件数ｘ席数企業合計                     END"
			xSql = xSql & "     , 累計労働時間差異企業合計       = 累計実労働時間企業合計 - 累計前年実労働時間企業合計"
			If apintReqKizon <> 0 Then
				xSql = xSql & "     , 既存累計売上予算比企業合計     = CASE WHEN 既存累計売上予算企業合計=0     THEN 0 ELSE 既存累計売上実績企業合計/既存累計売上予算企業合計*100       END"
				xSql = xSql & "     , 既存累計平均売上企業合計       = CASE WHEN 既存累計件数企業合計=0         THEN 0 ELSE 既存累計売上実績企業合計/既存累計件数企業合計               END"
				xSql = xSql & "     , 既存累計売上前年比企業合計     = CASE WHEN 既存累計前年実績企業合計=0     THEN 0 ELSE 既存累計売上実績企業合計/既存累計前年実績企業合計*100       END"
				xSql = xSql & "     , 既存累計客数前年比企業合計     = CASE WHEN 既存累計前年客数企業合計 =0    THEN 0 ELSE 既存累計客数企業合計 /既存累計前年客数企業合計 *100         END"
				xSql = xSql & "     , 既存累計仕入率企業合計         = CASE WHEN 既存累計売上実績企業合計 =0    THEN 0 ELSE 既存累計仕入企業合計 /既存累計売上実績企業合計 *100     END"
				xSql = xSql & "     , 既存累計標準粗利率企業合計     = CASE WHEN 既存累計売上実績企業合計 =0    THEN 0 ELSE 既存累計標準粗利企業合計 /既存累計売上実績企業合計 *100     END"
				xSql = xSql & "     , 既存累計客単価企業合計         = CASE WHEN 既存累計客数企業合計=0         THEN 0 ELSE 既存累計売上実績企業合計/既存累計客数企業合計               END"
				xSql = xSql & "     , 既存累計労働予算比企業合計     = CASE WHEN 既存累計予定労働時間企業合計=0 THEN 0 ELSE 既存累計実労働時間企業合計/既存累計予定労働時間企業合計*100 END"
				xSql = xSql & "     , 既存累計予定人時売上企業合計   = CASE WHEN 既存累計予定労働時間企業合計=0 THEN 0 ELSE 既存累計売上予算企業合計/既存累計予定労働時間企業合計       END"
				xSql = xSql & "     , 既存累計実績人時売上企業合計   = CASE WHEN 既存累計実労働時間企業合計=0   THEN 0 ELSE 既存累計売上実績企業合計/既存累計実労働時間企業合計         END"
				xSql = xSql & "     , 既存累計回転率企業合計         = CASE WHEN 既存累計件数ｘ席数企業合計=0   THEN 0 ELSE 既存累計客数企業合計/既存累計件数ｘ席数企業合計             END"
				xSql = xSql & "     , 既存累計労働時間差異企業合計   = 既存累計実労働時間企業合計 - 既存累計前年実労働時間企業合計"
			End If
		End If
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
		'SQL実行
		If Not cfExecSql(xSql) Then
			Call csOutputLogTxt(err.number, "afUpdateWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
			apintErrCd = 99
			Exit Function
		End If
		'残りのupdate
		xSql = ""
		xSql = xSql & "UPDATE SVA_売上報告書"
		xSql = xSql & "   SET 人時売上予算比企業合計     = CASE WHEN 予定人時売上企業合計=0     THEN 0 ELSE 実績人時売上企業合計/予定人時売上企業合計*100         END"
		If apintReqKizon <> 0 Then
			xSql = xSql & "     , 既存人時売上予算比企業合計 = CASE WHEN 既存予定人時売上企業合計=0 THEN 0 ELSE 既存実績人時売上企業合計/既存予定人時売上企業合計*100 END"
		End If
		If apblnFlgDispRuikei Then
			xSql = xSql & "     , 累計人時売上予算比企業合計     = CASE WHEN 累計予定人時売上企業合計=0     THEN 0 ELSE 累計実績人時売上企業合計/累計予定人時売上企業合計*100       END"
			If apintReqKizon <> 0 Then
				xSql = xSql & "     , 既存累計人時売上予算比企業合計 = CASE WHEN 既存累計予定人時売上企業合計=0 THEN 0 ELSE 既存累計実績人時売上企業合計/既存累計予定人時売上企業合計*100 END"
			End If
		End If
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
		'SQL実行
		If Not cfExecSql(xSql) Then
			Call csOutputLogTxt(err.number, "afUpdateWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
			apintErrCd = 99
			Exit Function
		End If
	End If
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'総合計を表示する場合
	If apblnFlgDispGokei Then
		
		'---------------------------------------------------
		' 総計の情報(合計)を更新
		'---------------------------------------------------
		xSql = ""
		xSql = xSql & "UPDATE SVA_売上報告書"
		xSql = xSql & "   SET 売上予算全合計       = W_売上予算全合計"
		xSql = xSql & "     , 売上実績全合計       = W_売上実績全合計"
		xSql = xSql & "     , 仕入全合計           = W_仕入全合計"
		xSql = xSql & "     , 標準粗利全合計       = W_標準粗利全合計"
		xSql = xSql & "     , 件数全合計           = W_件数全合計"
		xSql = xSql & "     , 前年実績全合計       = W_前年実績全合計"
		xSql = xSql & "     , 客数全合計           = W_客数全合計"
		xSql = xSql & "     , 前年客数全合計       = W_前年客数全合計"
		xSql = xSql & "     , 人件費全合計         = W_人件費全合計"
		xSql = xSql & "     , 予定労働時間全合計   = W_予定労働時間全合計"
		xSql = xSql & "     , 実労働時間全合計     = W_実労働時間全合計"
		xSql = xSql & "     , 前年実労働時間全合計 = W_前年実労働時間全合計"
		xSql = xSql & "     , 件数ｘ席数全合計     = W_件数ｘ席数全合計"
		If apintReqKizon <> 0 Then
			xSql = xSql & "     , 既存売上予算全合計       = W_既存売上予算全合計"
			xSql = xSql & "     , 既存売上実績全合計       = W_既存売上実績全合計"
			xSql = xSql & "     , 既存仕入全合計           = W_既存仕入全合計"
			xSql = xSql & "     , 既存標準粗利全合計       = W_既存標準粗利全合計"
			xSql = xSql & "     , 既存件数全合計           = W_既存件数全合計"
			xSql = xSql & "     , 既存前年実績全合計       = W_既存前年実績全合計"
			xSql = xSql & "     , 既存客数全合計           = W_既存客数全合計"
			xSql = xSql & "     , 既存前年客数全合計       = W_既存前年客数全合計"
			xSql = xSql & "     , 既存人件費全合計         = W_既存人件費全合計"
			xSql = xSql & "     , 既存予定労働時間全合計   = W_既存予定労働時間全合計"
			xSql = xSql & "     , 既存実労働時間全合計     = W_既存実労働時間全合計"
			xSql = xSql & "     , 既存前年実労働時間全合計 = W_既存前年実労働時間全合計"
			xSql = xSql & "     , 既存件数ｘ席数全合計     = W_既存件数ｘ席数全合計"
			xSql = xSql & "     , 新店数全合計             = W_新店数全合計"
		End If
		If apblnFlgDispRuikei Then
			xSql = xSql & "     , 累計売上予算全合計       = W_累計売上予算全合計"
			xSql = xSql & "     , 累計売上実績全合計       = W_累計売上実績全合計"
			xSql = xSql & "     , 累計仕入全合計           = W_累計仕入全合計"
			xSql = xSql & "     , 累計標準粗利全合計       = W_累計標準粗利全合計"
			xSql = xSql & "     , 累計件数全合計           = W_累計件数全合計"
			xSql = xSql & "     , 累計前年実績全合計       = W_累計前年実績全合計"
			xSql = xSql & "     , 累計客数全合計           = W_累計客数全合計"
			xSql = xSql & "     , 累計前年客数全合計       = W_累計前年客数全合計"
			xSql = xSql & "     , 累計人件費全合計         = W_累計人件費全合計"
			xSql = xSql & "     , 累計予定労働時間全合計   = W_累計予定労働時間全合計"
			xSql = xSql & "     , 累計実労働時間全合計     = W_累計実労働時間全合計"
			xSql = xSql & "     , 累計前年実労働時間全合計 = W_累計前年実労働時間全合計"
			xSql = xSql & "     , 累計件数ｘ席数全合計     = W_累計件数ｘ席数全合計"
			If apintReqKizon <> 0 Then
				xSql = xSql & "     , 既存累計売上予算全合計       = W_既存累計売上予算全合計"
				xSql = xSql & "     , 既存累計売上実績全合計       = W_既存累計売上実績全合計"
				xSql = xSql & "     , 既存累計仕入全合計           = W_既存累計仕入全合計"
				xSql = xSql & "     , 既存累計標準粗利全合計       = W_既存累計標準粗利全合計"
				xSql = xSql & "     , 既存累計件数全合計           = W_既存累計件数全合計"
				xSql = xSql & "     , 既存累計前年実績全合計       = W_既存累計前年実績全合計"
				xSql = xSql & "     , 既存累計客数全合計           = W_既存累計客数全合計"
				xSql = xSql & "     , 既存累計前年客数全合計       = W_既存累計前年客数全合計"
				xSql = xSql & "     , 既存累計人件費全合計         = W_既存累計人件費全合計"
				xSql = xSql & "     , 既存累計予定労働時間全合計   = W_既存累計予定労働時間全合計"
				xSql = xSql & "     , 既存累計実労働時間全合計     = W_既存累計実労働時間全合計"
				xSql = xSql & "     , 既存累計前年実労働時間全合計 = W_既存累計前年実労働時間全合計"
				xSql = xSql & "     , 既存累計件数ｘ席数全合計     = W_既存累計件数ｘ席数全合計"
			End If
		End If
		xSql = xSql & "  FROM (SELECT SESSIONID"
		xSql = xSql & "             , 作成日時"
		xSql = xSql & "             , SUM(売上予算)             AS W_売上予算全合計"
		xSql = xSql & "             , SUM(売上実績)             AS W_売上実績全合計"
		xSql = xSql & "             , SUM(仕入)                 AS W_仕入全合計"
		xSql = xSql & "             , SUM(標準粗利)             AS W_標準粗利全合計"
		xSql = xSql & "             , SUM(件数)                 AS W_件数全合計"
		xSql = xSql & "             , SUM(前年実績)             AS W_前年実績全合計"
		xSql = xSql & "             , SUM(客数)                 AS W_客数全合計"
		xSql = xSql & "             , SUM(前年客数)             AS W_前年客数全合計"
		xSql = xSql & "             , SUM(人件費)               AS W_人件費全合計"
		xSql = xSql & "             , SUM(予定労働時間)         AS W_予定労働時間全合計"
		xSql = xSql & "             , SUM(実労働時間)           AS W_実労働時間全合計"
		xSql = xSql & "             , SUM(前年実労働時間)       AS W_前年実労働時間全合計"
		xSql = xSql & "             , SUM(件数*席数)            AS W_件数ｘ席数全合計"
		xSql = xSql & "             , SUM(W_既存売上予算)       AS W_既存売上予算全合計"
		xSql = xSql & "             , SUM(W_既存売上実績)       AS W_既存売上実績全合計"
		xSql = xSql & "             , SUM(W_既存仕入)           AS W_既存仕入全合計"
		xSql = xSql & "             , SUM(W_既存標準粗利)       AS W_既存標準粗利全合計"
		xSql = xSql & "             , SUM(W_既存件数)           AS W_既存件数全合計"
		xSql = xSql & "             , SUM(W_既存前年実績)       AS W_既存前年実績全合計"
		xSql = xSql & "             , SUM(W_既存客数)           AS W_既存客数全合計"
		xSql = xSql & "             , SUM(W_既存前年客数)       AS W_既存前年客数全合計"
		xSql = xSql & "             , SUM(W_既存人件費)         AS W_既存人件費全合計"
		xSql = xSql & "             , SUM(W_既存予定労働時間)   AS W_既存予定労働時間全合計"
		xSql = xSql & "             , SUM(W_既存実労働時間)     AS W_既存実労働時間全合計"
		xSql = xSql & "             , SUM(W_既存前年実労働時間) AS W_既存前年実労働時間全合計"
		xSql = xSql & "             , SUM(W_既存件数ｘ席数)     AS W_既存件数ｘ席数全合計"
		xSql = xSql & "             , SUM(新店ﾌﾗｸﾞ)             AS W_新店数全合計"
		If apblnFlgDispRuikei Then
			xSql = xSql & "             , SUM(累計売上予算)             AS W_累計売上予算全合計"
			xSql = xSql & "             , SUM(累計売上実績)             AS W_累計売上実績全合計"
			xSql = xSql & "             , SUM(累計仕入)                 AS W_累計仕入全合計"
			xSql = xSql & "             , SUM(累計標準粗利)             AS W_累計標準粗利全合計"
			xSql = xSql & "             , SUM(累計件数)                 AS W_累計件数全合計"
			xSql = xSql & "             , SUM(累計前年実績)             AS W_累計前年実績全合計"
			xSql = xSql & "             , SUM(累計客数)                 AS W_累計客数全合計"
			xSql = xSql & "             , SUM(累計前年客数)             AS W_累計前年客数全合計"
			xSql = xSql & "             , SUM(累計人件費)               AS W_累計人件費全合計"
			xSql = xSql & "             , SUM(累計予定労働時間)         AS W_累計予定労働時間全合計"
			xSql = xSql & "             , SUM(累計実労働時間)           AS W_累計実労働時間全合計"
			xSql = xSql & "             , SUM(累計前年実労働時間)       AS W_累計前年実労働時間全合計"
			xSql = xSql & "             , SUM(累計件数*席数)            AS W_累計件数ｘ席数全合計"
			xSql = xSql & "             , SUM(W_既存累計売上予算)       AS W_既存累計売上予算全合計"
			xSql = xSql & "             , SUM(W_既存累計売上実績)       AS W_既存累計売上実績全合計"
			xSql = xSql & "             , SUM(W_既存累計仕入)           AS W_既存累計仕入全合計"
			xSql = xSql & "             , SUM(W_既存累計標準粗利)       AS W_既存累計標準粗利全合計"
			xSql = xSql & "             , SUM(W_既存累計件数)           AS W_既存累計件数全合計"
			xSql = xSql & "             , SUM(W_既存累計前年実績)       AS W_既存累計前年実績全合計"
			xSql = xSql & "             , SUM(W_既存累計客数)           AS W_既存累計客数全合計"
			xSql = xSql & "             , SUM(W_既存累計前年客数)       AS W_既存累計前年客数全合計"
			xSql = xSql & "             , SUM(W_既存累計人件費)         AS W_既存累計人件費全合計"
			xSql = xSql & "             , SUM(W_既存累計予定労働時間)   AS W_既存累計予定労働時間全合計"
			xSql = xSql & "             , SUM(W_既存累計実労働時間)     AS W_既存累計実労働時間全合計"
			xSql = xSql & "             , SUM(W_既存累計前年実労働時間) AS W_既存累計前年実労働時間全合計"
			xSql = xSql & "             , SUM(W_既存累計件数ｘ席数)     AS W_既存累計件数ｘ席数全合計"
		End If
		xSql = xSql & "          FROM (SELECT SESSIONID"
		xSql = xSql & "                     , 作成日時"
		xSql = xSql & "                     , 売上予算"
		xSql = xSql & "                     , 売上実績"
		xSql = xSql & "                     , 仕入"
		xSql = xSql & "                     , 標準粗利"
		xSql = xSql & "                     , 件数"
		xSql = xSql & "                     , 前年実績"
		xSql = xSql & "                     , 客数"
		xSql = xSql & "                     , 前年客数"
		xSql = xSql & "                     , 人件費"
		xSql = xSql & "                     , 予定労働時間"
		xSql = xSql & "                     , 実労働時間"
		xSql = xSql & "                     , 前年実労働時間"
		xSql = xSql & "                     , 席数"
		xSql = xSql & "                     , 新店ﾌﾗｸﾞ"
		If apintReqKizon = 2 Then
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存売上予算       ELSE 売上予算       END) AS W_既存売上予算"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存売上実績       ELSE 売上実績       END) AS W_既存売上実績"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存仕入           ELSE 仕入           END) AS W_既存仕入"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存標準粗利       ELSE 標準粗利       END) AS W_既存標準粗利"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存件数           ELSE 件数           END) AS W_既存件数"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存前年実績       ELSE 前年実績       END) AS W_既存前年実績"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存客数           ELSE 客数           END) AS W_既存客数"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存前年客数       ELSE 前年客数       END) AS W_既存前年客数"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存人件費         ELSE 人件費         END) AS W_既存人件費"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存予定労働時間   ELSE 予定労働時間   END) AS W_既存予定労働時間"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存実労働時間     ELSE 実労働時間     END) AS W_既存実労働時間"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存前年実労働時間 ELSE 前年実労働時間 END) AS W_既存前年実労働時間"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存件数*席数      ELSE 件数*席数      END) AS W_既存件数ｘ席数"
		Else
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 売上予算       END) AS W_既存売上予算"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 売上実績       END) AS W_既存売上実績"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 仕入           END) AS W_既存仕入"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 標準粗利       END) AS W_既存標準粗利"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 件数           END) AS W_既存件数"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 前年実績       END) AS W_既存前年実績"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 客数           END) AS W_既存客数"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 前年客数       END) AS W_既存前年客数"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 人件費         END) AS W_既存人件費"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 予定労働時間   END) AS W_既存予定労働時間"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 実労働時間     END) AS W_既存実労働時間"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 前年実労働時間 END) AS W_既存前年実労働時間"
			xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 件数*席数      END) AS W_既存件数ｘ席数"
		End If
		If apblnFlgDispRuikei Then
			xSql = xSql & "                     , 累計売上予算"
			xSql = xSql & "                     , 累計売上実績"
			xSql = xSql & "                     , 累計仕入"
			xSql = xSql & "                     , 累計標準粗利"
			xSql = xSql & "                     , 累計件数"
			xSql = xSql & "                     , 累計前年実績"
			xSql = xSql & "                     , 累計客数"
			xSql = xSql & "                     , 累計前年客数"
			xSql = xSql & "                     , 累計人件費"
			xSql = xSql & "                     , 累計予定労働時間"
			xSql = xSql & "                     , 累計実労働時間"
			xSql = xSql & "                     , 累計前年実労働時間"
			If apintReqKizon = 2 Then
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計売上予算       ELSE 累計売上予算       END) AS W_既存累計売上予算"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計売上実績       ELSE 累計売上実績       END) AS W_既存累計売上実績"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計仕入           ELSE 累計仕入           END) AS W_既存累計仕入"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計標準粗利       ELSE 累計標準粗利       END) AS W_既存累計標準粗利"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計件数           ELSE 累計件数           END) AS W_既存累計件数"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計前年実績       ELSE 累計前年実績       END) AS W_既存累計前年実績"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計客数           ELSE 累計客数           END) AS W_既存累計客数"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計前年客数       ELSE 累計前年客数       END) AS W_既存累計前年客数"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計人件費         ELSE 累計人件費         END) AS W_既存累計人件費"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計予定労働時間   ELSE 累計予定労働時間   END) AS W_既存累計予定労働時間"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計実労働時間     ELSE 累計実労働時間     END) AS W_既存累計実労働時間"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計前年実労働時間 ELSE 累計前年実労働時間 END) AS W_既存累計前年実労働時間"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計件数*席数      ELSE 累計件数*席数      END) AS W_既存累計件数ｘ席数"
			Else
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計売上予算       END) AS W_既存累計売上予算"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計売上実績       END) AS W_既存累計売上実績"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計仕入           END) AS W_既存累計仕入"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計標準粗利       END) AS W_既存累計標準粗利"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計件数           END) AS W_既存累計件数"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計前年実績       END) AS W_既存累計前年実績"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計客数           END) AS W_既存累計客数"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計前年客数       END) AS W_既存累計前年客数"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計人件費         END) AS W_既存累計人件費"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計予定労働時間   END) AS W_既存累計予定労働時間"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計実労働時間     END) AS W_既存累計実労働時間"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計前年実労働時間 END) AS W_既存累計前年実労働時間"
				xSql = xSql & "                     , (CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計件数*席数      END) AS W_既存累計件数ｘ席数"
			End If
		End If
		xSql = xSql & "                  FROM SVA_売上報告書"
		xSql = xSql & "                 WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "                   AND 作成日時  = '" & apstrSysDate & "'"
		xSql = xSql & "               ) AS W_総合計0"
		xSql = xSql & "         GROUP BY"
		xSql = xSql & "               SESSIONID"
		xSql = xSql & "             , 作成日時"
		xSql = xSql & "       ) AS W_総合計"
		xSql = xSql & " WHERE SVA_売上報告書.SESSIONID = W_総合計.SESSIONID"
		xSql = xSql & "   AND SVA_売上報告書.作成日時  = W_総合計.作成日時"
		'SQL実行
		If Not cfExecSql(xSql) Then
			Call csOutputLogTxt(err.number, "afUpdateWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
			apintErrCd = 99
			Exit Function
		End If
		
		
		'---------------------------------------------------
		' 総計の情報(比率/平均/単価)を更新
		'---------------------------------------------------
		xSql = ""
		xSql = xSql & "UPDATE SVA_売上報告書"
		xSql = xSql & "   SET 売上予算比全合計         = CASE WHEN 売上予算全合計=0         THEN 0 ELSE 売上実績全合計/売上予算全合計*100                 END"
		xSql = xSql & "     , 平均売上全合計           = CASE WHEN 件数全合計=0             THEN 0 ELSE 売上実績全合計/件数全合計                         END"
		xSql = xSql & "     , 売上前年比全合計         = CASE WHEN 前年実績全合計=0         THEN 0 ELSE 売上実績全合計/前年実績全合計*100                 END"
		xSql = xSql & "     , 客数前年比全合計         = CASE WHEN 前年客数全合計=0         THEN 0 ELSE 客数全合計/前年客数全合計*100                     END"
		xSql = xSql & "     , 仕入率全合計             = CASE WHEN 売上実績全合計=0         THEN 0 ELSE 仕入全合計/売上実績全合計*100                 END"
		xSql = xSql & "     , 標準粗利率全合計         = CASE WHEN 売上実績全合計=0         THEN 0 ELSE 標準粗利全合計/売上実績全合計*100                 END"
		xSql = xSql & "     , 客単価全合計             = CASE WHEN 客数全合計=0             THEN 0 ELSE 売上実績全合計/客数全合計                         END"
		xSql = xSql & "     , 労働予算比全合計         = CASE WHEN 予定労働時間全合計=0     THEN 0 ELSE 実労働時間全合計/予定労働時間全合計*100           END"
		xSql = xSql & "     , 予定人時売上全合計       = CASE WHEN 予定労働時間全合計=0     THEN 0 ELSE 売上予算全合計/予定労働時間全合計                 END"
		xSql = xSql & "     , 実績人時売上全合計       = CASE WHEN 実労働時間全合計=0       THEN 0 ELSE 売上実績全合計/実労働時間全合計                   END"
		xSql = xSql & "     , 回転率全合計             = CASE WHEN 件数ｘ席数全合計=0       THEN 0 ELSE 客数全合計/件数ｘ席数全合計                       END"
		xSql = xSql & "     , 労働時間差異全合計       = 実労働時間全合計 - 前年実労働時間全合計"
		If apintReqKizon <> 0 Then
			xSql = xSql & "     , 既存売上予算比全合計     = CASE WHEN 既存売上予算全合計=0     THEN 0 ELSE 既存売上実績全合計/既存売上予算全合計*100         END"
			xSql = xSql & "     , 既存平均売上全合計       = CASE WHEN 既存件数全合計=0         THEN 0 ELSE 既存売上実績全合計/既存件数全合計                 END"
			xSql = xSql & "     , 既存売上前年比全合計     = CASE WHEN 既存前年実績全合計=0     THEN 0 ELSE 既存売上実績全合計/既存前年実績全合計*100         END"
			xSql = xSql & "     , 既存客数前年比全合計     = CASE WHEN 既存前年客数全合計=0     THEN 0 ELSE 既存客数全合計/既存前年客数全合計*100             END"
			xSql = xSql & "     , 既存仕入率全合計         = CASE WHEN 既存売上実績全合計=0     THEN 0 ELSE 既存仕入全合計/既存売上実績全合計*100         END"
			xSql = xSql & "     , 既存標準粗利率全合計     = CASE WHEN 既存売上実績全合計=0     THEN 0 ELSE 既存標準粗利全合計/既存売上実績全合計*100         END"
			xSql = xSql & "     , 既存客単価全合計         = CASE WHEN 既存客数全合計=0         THEN 0 ELSE 既存売上実績全合計/既存客数全合計                 END"
			xSql = xSql & "     , 既存労働予算比全合計     = CASE WHEN 既存予定労働時間全合計=0 THEN 0 ELSE 既存実労働時間全合計/既存予定労働時間全合計*100   END"
			xSql = xSql & "     , 既存予定人時売上全合計   = CASE WHEN 既存予定労働時間全合計=0 THEN 0 ELSE 既存売上予算全合計/既存予定労働時間全合計         END"
			xSql = xSql & "     , 既存実績人時売上全合計   = CASE WHEN 既存実労働時間全合計=0   THEN 0 ELSE 既存売上実績全合計/既存実労働時間全合計           END"
			xSql = xSql & "     , 既存回転率全合計         = CASE WHEN 既存件数ｘ席数全合計=0   THEN 0 ELSE 既存客数全合計/既存件数ｘ席数全合計               END"
			xSql = xSql & "     , 既存労働時間差異全合計   = 既存実労働時間全合計 - 既存前年実労働時間全合計"
		End If
		If apblnFlgDispRuikei Then
			xSql = xSql & "     , 累計売上予算比全合計         = CASE WHEN 累計売上予算全合計=0         THEN 0 ELSE 累計売上実績全合計/累計売上予算全合計*100                 END"
			xSql = xSql & "     , 累計平均売上全合計           = CASE WHEN 累計件数全合計=0             THEN 0 ELSE 累計売上実績全合計/累計件数全合計                         END"
			xSql = xSql & "     , 累計売上前年比全合計         = CASE WHEN 累計前年実績全合計=0         THEN 0 ELSE 累計売上実績全合計/累計前年実績全合計*100                 END"
			xSql = xSql & "     , 累計客数前年比全合計         = CASE WHEN 累計前年客数全合計=0         THEN 0 ELSE 累計客数全合計/累計前年客数全合計*100                     END"
			xSql = xSql & "     , 累計仕入率全合計             = CASE WHEN 累計売上実績全合計=0         THEN 0 ELSE 累計仕入全合計/累計売上実績全合計*100                 END"
			xSql = xSql & "     , 累計標準粗利率全合計         = CASE WHEN 累計売上実績全合計=0         THEN 0 ELSE 累計標準粗利全合計/累計売上実績全合計*100                 END"
			xSql = xSql & "     , 累計客単価全合計             = CASE WHEN 累計客数全合計=0             THEN 0 ELSE 累計売上実績全合計/累計客数全合計                         END"
			xSql = xSql & "     , 累計労働予算比全合計         = CASE WHEN 累計予定労働時間全合計=0     THEN 0 ELSE 累計実労働時間全合計/累計予定労働時間全合計*100           END"
			xSql = xSql & "     , 累計予定人時売上全合計       = CASE WHEN 累計予定労働時間全合計=0     THEN 0 ELSE 累計売上予算全合計/累計予定労働時間全合計                 END"
			xSql = xSql & "     , 累計実績人時売上全合計       = CASE WHEN 累計実労働時間全合計=0       THEN 0 ELSE 累計売上実績全合計/累計実労働時間全合計                   END"
			xSql = xSql & "     , 累計回転率全合計             = CASE WHEN 累計件数ｘ席数全合計=0       THEN 0 ELSE 累計客数全合計/累計件数ｘ席数全合計                       END"
			xSql = xSql & "     , 累計労働時間差異全合計       = 累計実労働時間全合計 - 累計前年実労働時間全合計"
			If apintReqKizon <> 0 Then
				xSql = xSql & "     , 既存累計売上予算比全合計     = CASE WHEN 既存累計売上予算全合計=0     THEN 0 ELSE 既存累計売上実績全合計/既存累計売上予算全合計*100         END"
				xSql = xSql & "     , 既存累計平均売上全合計       = CASE WHEN 既存累計件数全合計=0         THEN 0 ELSE 既存累計売上実績全合計/既存累計件数全合計                 END"
				xSql = xSql & "     , 既存累計売上前年比全合計     = CASE WHEN 既存累計前年実績全合計=0     THEN 0 ELSE 既存累計売上実績全合計/既存累計前年実績全合計*100         END"
				xSql = xSql & "     , 既存累計客数前年比全合計     = CASE WHEN 既存累計前年客数全合計=0     THEN 0 ELSE 既存累計客数全合計/既存累計前年客数全合計*100             END"
				xSql = xSql & "     , 既存累計仕入率全合計         = CASE WHEN 既存累計売上実績全合計=0     THEN 0 ELSE 既存累計仕入全合計/既存累計売上実績全合計*100         END"
				xSql = xSql & "     , 既存累計標準粗利率全合計     = CASE WHEN 既存累計売上実績全合計=0     THEN 0 ELSE 既存累計標準粗利全合計/既存累計売上実績全合計*100         END"
				xSql = xSql & "     , 既存累計客単価全合計         = CASE WHEN 既存累計客数全合計=0         THEN 0 ELSE 既存累計売上実績全合計/既存累計客数全合計                 END"
				xSql = xSql & "     , 既存累計労働予算比全合計     = CASE WHEN 既存累計予定労働時間全合計=0 THEN 0 ELSE 既存累計実労働時間全合計/既存累計予定労働時間全合計*100   END"
				xSql = xSql & "     , 既存累計予定人時売上全合計   = CASE WHEN 既存累計予定労働時間全合計=0 THEN 0 ELSE 既存累計売上予算全合計/既存累計予定労働時間全合計         END"
				xSql = xSql & "     , 既存累計実績人時売上全合計   = CASE WHEN 既存累計実労働時間全合計=0   THEN 0 ELSE 既存累計売上実績全合計/既存累計実労働時間全合計           END"
				xSql = xSql & "     , 既存累計回転率全合計         = CASE WHEN 既存累計件数ｘ席数全合計=0   THEN 0 ELSE 既存累計客数全合計/既存累計件数ｘ席数全合計               END"
				xSql = xSql & "     , 既存累計労働時間差異全合計   = 既存累計実労働時間全合計 - 既存累計前年実労働時間全合計"
			End If
		End If
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
		'SQL実行
		If Not cfExecSql(xSql) Then
			Call csOutputLogTxt(err.number, "afUpdateWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
			apintErrCd = 99
			Exit Function
		End If
		'残りのupdate
		xSql = ""
		xSql = xSql & "UPDATE SVA_売上報告書"
		xSql = xSql & "   SET 人時売上予算比全合計     = CASE WHEN 予定人時売上全合計=0     THEN 0 ELSE 実績人時売上全合計/予定人時売上全合計*100         END"
		If apintReqKizon <> 0 Then
			xSql = xSql & "     , 既存人時売上予算比全合計 = CASE WHEN 既存予定人時売上全合計=0 THEN 0 ELSE 既存実績人時売上全合計/既存予定人時売上全合計*100 END"
		End If
		If apblnFlgDispRuikei Then
			xSql = xSql & "     , 累計人時売上予算比全合計     = CASE WHEN 累計予定人時売上全合計=0     THEN 0 ELSE 累計実績人時売上全合計/累計予定人時売上全合計*100       END"
			If apintReqKizon <> 0 Then
				xSql = xSql & "     , 既存累計人時売上予算比全合計 = CASE WHEN 既存累計予定人時売上全合計=0 THEN 0 ELSE 既存累計実績人時売上全合計/既存累計予定人時売上全合計*100 END"
			End If
		End If
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
		'SQL実行
		If Not cfExecSql(xSql) Then
			Call csOutputLogTxt(err.number, "afUpdateWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar050")
			apintErrCd = 99
			Exit Function
		End If
		
	End If
	
	'正常終了
	afUpdateWorkData = True
	
End Function
%>


<%
Function afOpenRpt()
'************************************************************************
'*  関数名		: Function afOpenRpt() 
'*  版数		: 003
'*  機能概要	: レポート表示
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2001/07/25 Ver 001 版数を001とする  by 林田
'*              : 2006/06/16 Ver 6.6.16 検索条件の「業態別」「地区別」に「店舗別」追加
'*              :                       検索条件に「店舗順、金額順、客数順、客単価順」追加
'*              :                       ActiveReport2.0対応 by T.Yoshimura
'*              : 2010/04/16 Ver 003 SVF化 by 鈴木
'************************************************************************
	Dim xSql
	Dim xobjSvf

On Error Resume Next
	
	afOpenRpt = False
	
	'抽出SQL作成
	xSql = ""
	xSql = xSql & "SELECT *"
	If apintReqSort <> 3 Then
		xSql = xSql & ", 業態CD AS 表示業態CD, 業態名称 AS 表示業態名称"
	Else
		xSql = xSql & ", NULL AS 表示業態CD, NULL AS 表示業態名称"
	End If
	xSql = xSql & "  FROM SVA_売上報告書 WITH (NOLOCK)"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE 企業CD END "
	If apintReqSort <> 3 Then
		xSql = xSql & ",業態CD"
	End If
	Select Case apintReqSequence
		Case 2	'金額
			xSql = xSql & ",売上実績 DESC"
		Case 3	'客数
			xSql = xSql & ",客数 DESC"
		Case 4	'客単価
			xSql = xSql & ",客単価 DESC"
	End Select
	xSql = xSql & ",店舗CD"
	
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
	If apintFormat = 0 Then
		If apblnFlgDispRuikei = False Then
			xobjSvf.pLayoutFileName = "gar050_1.xml"
		Else
			xobjSvf.pLayoutFileName = "gar050_2.xml"
		End If
	Else
		If apblnFlgDispRuikei = False Then
			xobjSvf.pLayoutFileName = "gar050_3.xml"
		Else
			xobjSvf.pLayoutFileName = "gar050_4.xml"
		End If
	End If
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	xobjSvf.AddItemAssign "検索条件" , apintReqSort
	xobjSvf.AddItemAssign "既存店合計区分" , apintReqKizon
	xobjSvf.AddItemAssign "期間表示" , apstrLoopHeader & apstrYoubi
	xobjSvf.AddItemAssign "前年表示ﾌﾗｸﾞ" , apintZennenKbn
	xobjSvf.AddItemAssign "表示金額ﾌﾗｸﾞ" , apstrReqUriage
	
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If
	
	'******* 進捗バー 終了 *******
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
	
%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%	
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview();")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afOpenRpt = True
End Function
%>



<%
Sub asErrorHTML()
'************************************************************************
'*  関数名      : Sub asErrorHTML()
'*  版数        : 001
'*  機能概要    : DBエラー時のHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2004/06/04 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xMsg

	If apintErrCd <> 99 Then
		'操作監視履歴(検索終了)
		If PG_KANSHI="ON" Then
			call cfSrchWriteEndLog(False, apstrSysDate)
		End If
	End If
	
	Select Case apintErrCd
		Case 1
			xMsg = "検索データはありませんでした"
		Case Else
			xMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	End Select

	'******* 進捗バー 終了 *******
	Call csSetPGSTATUS_F()
	
%>
<body onload="ajPrevOn();">
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<tr align="center">
	<td nowrap align="center">
		<font color="red"><strong><% = xMsg%><strong></font>
	</td>
</tr>
</table>
</body>
</html>
<%
End Sub
%>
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
<!--#include FILE="../../../food/common/CfxIE.inc"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->			
<!--#INCLUDE FILE="../../../food/common/fccommon.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common/multidevice.asp"-->

<!--#INCLUDE FILE="error.asp"-->
<!--#INCLUDE FILE="crw_js.asp"-->
<!--#INCLUDE FILE="error_js.asp"-->
<%
'************************************************************************
'*  ファイル名　  : crw.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 予算実績表(月別)の検索結果・帳票・グラフ表示
'*  備考　　　　　:
'*  更新履歴　    : Rev 11.8.5 版数を001とする  by T.Yamamura
'*                : Rev 14.10.21 includeファイルの変更  by 末永
'************************************************************************
%>
<%
Dim Fnm
Dim aglngKigyoCd				'所属企業コード
Dim agstrTenpoData				'店舗選択ﾃﾞｰﾀ(一次元配列)
Dim apintTenpoKbn				'店舗区分(0:店舗 1:本部 2:配送部門)
Dim apstrPrcID					'起動元ﾌﾟﾛｸﾞﾗﾑ名(tar210:通常 tar211:FCｼﾞｰ tar212:FCｻﾞｰ tar213:SVR)				
Dim apintScreenId				'呼出元判別用CD(0:tar210 1:tar211 2:tar212 2:tar213)
Dim apstrUserID					'ﾕｰｻﾞｰID
Dim agintSort					'表示順
Dim agstrSQL
Dim agintEditFlg				'検索結果表示方法
Dim apstrKiten					'基点日
Dim apstrSelKigyoCd				'選択企業コード
Dim apstrselTenpoCd				'選択店舗リスト
Dim apstrDispKigyoNm			'明細表示用企業名称

Const agHYOJI_KENSAKU = "1"		'検索結果表示：通常
Const agHYOJI_PREVIEW = "2"		'検索結果表示：プレビュー
Const agHYOJI_GRAPH   = "3"		'検索結果表示：グラフ

Dim agstrSearch					'検索条件(グラフタイトル表示)

Dim agstrKessanD				'決算日
Dim agstrKessanM				'決算月
Dim agintNendoFlg
Dim agstrNendo
Dim agintGetudoFlg
Dim agstrGetudo
Dim agstrDateN_F				'対象期間年度FROM
Dim agstrDateN_T				'対象期間年度TO
Dim agstrMonthFrom
Dim agstrMonthTo

Dim aglngTotalData				'検索データ総数
Dim agstrTblData()				'検索結果データ
Dim agstrSessionID				'SESSIONID
Dim agstrSystemDate				'ｼｽﾃﾑ日付	

'work編集用
Dim aplngKigyo					'企業CD(Key)
Dim aplngTenp					'店舗CD(Key)
Dim apstrKigyo					'企業名称
Dim apstrTenp					'店舗名称
Dim apintYm						'年月(Key)
Dim apintYmFlg()				'金額or客数ソート時(1:ﾚｺｰﾄﾞ在り,0:無し)
Dim apstrSelTenpoCd_Meisai		'明細選択店舗ｺｰﾄﾞ
Dim apstrSelKigyoCd_Meisai		'明細選択企業ｺｰﾄﾞ
Dim apintUriage					'1:純売上(税込) 2:純売上(税抜) 3:総売上(税込) 4:総売上(税込)
Dim apintDateJyoken				'1:年度指定 2:月度指定
Dim apintMeisai					'0：明細のみ 1：総合計のみ 2：明細+総合計

'合計用変数
Dim apcurKei()					'各店舗の年合計
const WORK_SET_ERR = -500		'Work作成時のエラー
Dim apintLinkFlg				'1:予算実績表(店舗別)からのﾘﾝｸ時
Dim agstrSysDate

Dim agintYear					'対象年
Dim agstrGrfTitle				'グラフタイトル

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
Dim apintSelTenpoCnt            '明細店舗カウント
Dim apstrSelTenpoData()           '明細店舗データ
Dim apintSelectIdx				'店舗指定インデックス
Dim apintPageMode
Dim apstrDateTime
Dim apstrHeader					'明細期間

'----------------------------------------------
'　明細部の色
'----------------------------------------------
Const P_CON_DISP_WHITE = "cell_field_even"
Const P_CON_DISP_YELLOW = "cell_field_odd"

call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
'************************************************************************
Dim apintExistFlg	'明細存在ﾌﾗｸﾞ
Dim apstrDateF_Last	'対象期間開始日
Dim apstrDateT_Last	'対象期間終了日
Dim apintYm
Dim xDateFrom
Dim xDateTo
Dim xSumCount

Dim xIdx				'ﾙｰﾌﾟｶｳﾝﾀ
Dim xTempFromDate		'一時保存用変数(対象日From)
Dim xTempEndDate		'一時保存用変数(対象日To)
	
On Error Resume Next

	'----------------------------------------------
	'　画面出力準備
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

	'ｾｯｼｮﾝﾁｪｯｸ
	'if not cfSessionChk then exit sub
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If

	agintEditFlg    = Request("hidEditFlg")			'検索結果表示方法	(1:検索,2:ｸﾞﾗﾌ,3:ﾌﾟﾚﾋﾞｭｰ)

	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	agstrSystemDate  = cfSetDatetime()							'ｼｽﾃﾑ日付	

	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(true,agstrSystemDate)
	end if
	
	aglngKigyoCd	 = Session("wk_ComCD")						'企業CD
	aplngKigyoCd     = Session("wk_ComCD")
	agstrSessionID   = Session.SessionID						'SESSIONID
	apstrPrcID       = LCase(SESSION("PROCID"))					'起動元ﾌﾟﾛｸﾞﾗﾑ名(tar210:通常 tar211:FCｼﾞｰ tar212:FCｻﾞｰ tar213:SVR)
	apintScreenId    = Right(SESSION("PROCID"),1)				'呼出元判別用CD(0:tar210 1:tar211 2:tar212 2:tar213)
	apstrUserID      = Session("LogonId")						'ﾕｰｻﾞID
	agintYear		 = Request("Taisyo_Year")					'対象年
	agstrKessanD     = right("00" & Request("Taisyo_Month"),2)	'決算日
	agstrKessanM     = right("00" & Request("Taisyo_Date"),2)	'決算月
	agintNendoFlg    = Request("hidNendoFlg")					'年度ﾌﾗｸﾞ
	agintGetudoFlg   = Request("hidGetsudoFlg")					'月度ﾌﾗｸﾞ
	apintTenpoKbn    = Cint(Request("TenpoKbn"))				'店舗区分

	apstrTenpoCd     = Session("wk_BrcCD")			'店舗CD
	apstrKigyoKbn    = Session("wk_ComType")		'企業区分

	agintSort        = Request("HyoujiJun")						'ｿｰﾄ順(1:月順,2:金額順,3:客数順)
	apintUriage		 = Request("HyoujiJoken")
	apintDateJyoken	 = Request("DateJoken")	
	apintMeisai		 = Request("Meisai")
	apintPageMode    = Cint(Request("PageMoveMode"))			'ﾍﾟｰｼﾞﾓｰﾄﾞ(1:前へ/次へﾎﾞﾀﾝで遷移)
	apblnFlgOutputSumKigyo = Request("FlgOutputSumKigyo")
	
'	if apintDateJyoken = "1" then						'予算実績表(店舗別)からのﾘﾝｸ時のﾃﾞﾌｫﾙﾄ表示
'		agintNendoFlg = Request("hidNendoFlg")
'		call csChangeNendo(agintYear,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg,xDateFrom,xDateTo)
'		call csGetGetudo(xDateFrom,agstrKessanD,agintGetudoFlg,agstrMonthFrom)
'		Response.Write xDateFrom & "," & agstrKessanD & "," & agintGetudoFlg & "," & agstrMonthFrom
'		agstrMonthTo    = left(Dateadd("m",11,agstrMonthFrom & "/01"),7)
'	else

		'年→月に検索条件を変更
'		agstrMonthFrom  = Request("Taisyo_Year") & "/" & right("00" & Request("Taisyo_Month"),2)
'		agstrMonthTo    = left(Dateadd("m",11,agstrMonthFrom & "/01"),7)
'		agintYear	= Request("Taisyo_Year")		'対象年
'		agintNendoFlg = Request("hidNendoFlg")
'	end if

	if apintPageMode = "0" then
		apstrDateTime    = cfSetDatetime							'現在日時
	else
		apstrDateTime    = Request("DateTime")						'現在日時
	end if

	'----------------------------------------------
	'　引継ぎ項目の設定
	'----------------------------------------------
	'リスト選択企業コード
	apstrselKigyoCd	 = Request("selKigyoList")

	'リスト選択店舗コード
	If apintTenpoKbn = 1 Then
		'本部ログインの場合
		apstrselTenpoCd = Request("selMeisaiList")
		if Request("MeisaiSelTenpo") <> "" and _
		   Request("MeisaiSelKigyo") <> "" then
			apstrSelTenpoCd_Meisai = CLng(Request("MeisaiSelTenpo"))
			apstrSelKigyoCd_Meisai = CLng(Request("MeisaiSelKigyo"))
		end if
	else
		'店舗ログインの場合
		apstrselTenpoCd = Request("selMeisaiList")
		apstrSelTenpoCd_Meisai = aplngTenpoCd
		apstrSelKigyoCd_Meisai = aplngKigyoCd
	end if

	'カウンタ初期化
	agDataNon = 0
	if apintPageMode = "0" then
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
'			If apblnFlgOutputSumKigyo Then
'				If xTempFromDate = "" Then
'					'初回、一時変数に保存
'					xTempFromDate = agstrDate_F
'					xTempEndDate  = agstrDate_T
'				Else
'					'2回目以降、期間チェック、対象期間のFROMとTOが同じかどうか
'					apblnFlgOutputSumKigyo = (xTempFromDate = agstrDate_F) And (xTempEndDate = agstrDate_T)
'				End If
'			End If
			
			'■ﾃﾞｰﾀ抽出■
			if afGetData = false then
				call asErrorHTML()
				exit sub
			end If
			
		End If
		
	Next
	'△△△△ 企業毎ループここまで △△△△	

	'----------------------------------------------
	'　グラフデータ・合計データ出力処理
	'----------------------------------------------
	select case agintEditFlg
	'ｸﾞﾗﾌ
	case agHYOJI_GRAPH
			'『グラフ』押下時、グラフ用データの出力
			'If (apintKigyoCdLoopCnt = 1) Or apblnFlgOutputSumKigyo Then
				'出力対象企業が一つだけ、または複数でも企業計出力が可能な場合のみデータを作成
		xSumCount = afJudgeGoukeiOutput()
		Select Case xSumCount
			Case SQL_NG
			'ｴﾗｰ
				Call asErrorHTML()
				Exit Sub
			Case SQL_DATA_NONE
			'ｸﾞﾗﾌ(総合計)ﾃﾞｰﾀ無し
				apintError = 10
				Call asErrorHTML()
				Exit Sub
			Case Else
				If (xSumCount > 1) Then
					apblnFlgOutputSumKigyo = False 
					apintError = 11
					Call asErrorHTML()
					Exit Sub
				Else
					If (afInsertWkData_Graph() = False) Then
						Call asErrorHTML()
						Exit Sub
					End If
				End If
		End Select		
	'ﾌﾟﾚﾋﾞｭｰ
	Case Else
'	case agHYOJI_PREVIEW
		'『プレビュー』押下時、合計データの登録
'		If apblnFlgOutputSumKigyo Or apblnFlgOutputSumTenpo Then
	If apintTenpoKbn = 1 Then
		xSumCount = afJudgeGoukeiOutput()
		Select Case xSumCount
			Case SQL_NG
			'ｴﾗｰ
				Call asErrorHTML()
				Exit Sub
			Case SQL_DATA_NONE
			'ｸﾞﾗﾌ(総合計)ﾃﾞｰﾀ無し
				apintError = 10
				Call asErrorHTML()
				Exit Sub
			Case Else
				If Cstr(apintMeisai) = "1" Or Cstr(apintMeisai) = "2" Then
					If (xSumCount > 1) Then
						apblnFlgOutputSumKigyo = False 
						If Cstr(apintMeisai) = "1" Then
							apintError = 11
							Call asErrorHTML()
							Exit Sub
						End If 
					Else
					apblnFlgOutputSumKigyo = true 
					'合計データ出力フラグが立っている場合のみ
						'■総合計ﾜｰｸ作成■
						If afInsertWkDataSummary = false then
							call asErrorHTML()
							exit sub
						End if
					End If
				End If
		End Select		
	End If
	end select

	End If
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
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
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
	xstrReqSelKigyoCSV = Replace(CStr(Request("selKigyoList")), " ", "")
	'店舗CD
	xstrReqSelTenpoCSV = Replace(CStr(Request("selMeisaiList")), " ", "")

	select case Session("PROCID") 
	case P_CON_PROGRAM_ID_SVR
		apstrSelKigyoCd	 = "0"
		'apstrReqSelKigyo = "0"
	case else
		apstrSelKigyoCd	 = Request("selKigyoList")		'引継選択企業CD
		'apstrReqSelKigyo = Replace(CStr(Request("selKigyoList")), " ", "")	'選択企業CD
	end select

	'----------------------------------------------
	'　引継ぎ項目の設定
	'----------------------------------------------
	'リスト選択企業コード
	apstrselKigyoCd	 = Request("selKigyoList")
				
	xSql = ""
	xSql = xSql & "SELECT M_企業.企業CD"
	xSql = xSql & "     , M_店舗.店舗CD"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_企業.企業CD = M_店舗.企業CD"
	'店舗絞込み
	xSql = xSql & " INNER JOIN ("
	xSql = xSql &   cfGetSelectedTenpoSubQuery(apintScreenId, aglngKigyoCd, apstrUserID, 0, "", Cstr(apstrselKigyoCd),Cstr(Request("selMeisaiList")))
	xSql = xSql & " ) WK_選択店舗 "
	xSql = xSql & " ON "
	xSql = xSql & "     M_店舗.企業CD = WK_選択店舗.企業CD "
	xSql = xSql & " AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_企業.企業CD"

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, true)	
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afSetOutputKigyoTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar210")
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

	'店舗選択無しの場合、合計フラグの設定を行う
	If apblnFlgTenpoNoSelect Then
		apblnFlgOutputSumKigyo = (apintKigyoCdLoopCnt <> 1)
		apblnFlgOutputSumTenpo = (apintKigyoCdLoopCnt = 1)
		apblnFlgOutputSumKigyo = True
		apblnFlgOutputSumTenpo = True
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
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
'************************************************************************
Dim apstrSql				'SQL文字列
Dim apintKensu				'件数
Dim apstrData()				'決算ﾃﾞｰﾀ
Dim i
Dim xTemp
Dim xDateTo
Dim xDateFrom
	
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
	
	agstrGetudo=cfChangeNengetudo(agstrSysDate,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	call csChangeNendo(agintYear,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg,xDateFrom,xDateTo)
	call csGetGetudo(xDateFrom,agstrKessanD,agintGetudoFlg,agstrMonthFrom)
	
	If apintDateJyoken = "2" Then
		agstrMonthFrom  = Request("Taisyo_Year") & "/" & right("00" & Request("Taisyo_Month"),2)
		agintYear	= Request("Taisyo_Year")		'対象年
	End If

	agstrMonthTo    = left(Dateadd("m",11,agstrMonthFrom & "/01"),7)
	
	'年度を検索
	agstrNendo= left(agstrGetudo,4)
	
	call csGetGetudoDate(agstrMonthFrom,agstrKessanD,agintGetudoFlg,agstrDateH_F,xTemp)
	call csGetGetudoDate(agstrMonthTo,agstrKessanD,agintGetudoFlg,xTemp,agstrDateH_T)
			
	'対象年度の日付範囲取得(yyyy/mm/dd→"yyyymm")
	'※月度ﾌﾗｸﾞがなんであれ、日付範囲の月が月初めとなる
	agstrDateN_F = Replace(agstrMonthFrom,"/","")
	agstrDateN_T = Replace(agstrMonthTo,"/","")
	agstrDate_F = Replace(agstrDateH_F,"/","")
	agstrDate_T = Replace(agstrDateH_T,"/","")
		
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
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
'************************************************************************
	dim apstrResultFlg
	dim apstrSql				'検索SQL文
	dim apintIdx				'ｶｳﾝﾀ
	dim apintIni				'iniｶｳﾝﾀ
	dim apintTenpoData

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
		Call csOutputLogTxt(err.number, "afGetData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","tar210")
		Exit Function
	End If

	'売上区分
	apintUriage = Request("HyoujiJoken")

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
	'apstrSql = apstrSql & " FROM A_月別売上予算F"
	apstrSql = apstrSql & " FROM " & cfGetJissekiDataSubQuery("A_月別売上予算F",agintYear-4,agintYear+1,apintScreenId,aglngKigyoCd,apstrUserID,9,apstrselKigyoCd,apstrselTenpoCd,"",true)
	apstrSql = apstrSql & " WHERE 企業CD = " & apstrKigyoCdLoop
	apstrSql = apstrSql & " AND 売上年月 BETWEEN '" & agstrMonthFrom & "' AND '" & agstrMonthTo & "'"
'検索条件の変更対応 --e
	'A_月別売上F(対象年度)
	apstrSql = apstrSql & " UNION"
	apstrSql = apstrSql & " SELECT 企業CD,店舗CD,LEFT(売上年月,4) + RIGHT(売上年月,2) AS 売上年月"
	apstrSql = apstrSql & ",0 AS 予算客数,0 AS 予算金額,"

'売上区分判定
	Select Case apintUriage
		Case 1
			apstrSql = apstrSql & " 純売上 + 消費税 AS 前年純売上,"
		Case 2
			apstrSql = apstrSql & " 純売上 AS 前年純売上,"
		Case 3
			apstrSql = apstrSql & " 総売上 + 消費税+ 値割引税 AS 前年純売上,"
		Case else
			apstrSql = apstrSql & " 総売上 AS 前年純売上,"
	End Select

	apstrSql = apstrSql & " 客数,0 AS 前年純売上,0 AS 前年客数,売上件数"
	'apstrSql = apstrSql & " FROM A_月別売上F"
	apstrSql = apstrSql & " FROM " & cfGetJissekiDataSubQuery("A_月別売上F",agintYear-4,agintYear+1,apintScreenId,aglngKigyoCd,apstrUserID,9,apstrselKigyoCd,apstrselTenpoCd,"",true)
	apstrSql = apstrSql & " WHERE 企業CD = " & apstrKigyoCdLoop
	apstrSql = apstrSql & " AND 売上年月 BETWEEN '" & agstrMonthFrom & "' AND '" & agstrMonthTo & "'"
	'A_月別売上F(前年度)
	apstrSql = apstrSql & " UNION"
	apstrSql = apstrSql & " SELECT 企業CD,店舗CD,STR(LEFT(売上年月,4) + 1,4) + RIGHT(売上年月,2) AS 売上年月"
	apstrSql = apstrSql & ",0 AS 予算客数,0 AS 予算金額,0 AS 純売上,0 AS 客数,"

'売上区分判定
	Select Case apintUriage
		Case 1
			apstrSql = apstrSql & " 純売上 + 消費税 AS 前年純売上,"
		Case 2
			apstrSql = apstrSql & " 純売上 AS 前年純売上,"
		Case 3
			apstrSql = apstrSql & " 総売上 + 消費税+ 値割引税 AS 前年純売上,"
		Case else
			apstrSql = apstrSql & " 総売上 AS 前年純売上,"
	End Select
		
	apstrSql = apstrSql & " 客数 AS 前年客数,0 AS 売上件数"
	apstrSql = apstrSql & " FROM " & cfGetJissekiDataSubQuery("A_月別売上F",agintYear-4,agintYear+1,apintScreenId,aglngKigyoCd,apstrUserID,9,apstrselKigyoCd,apstrselTenpoCd,"",true)
	apstrSql = apstrSql & " WHERE 企業CD = " & apstrKigyoCdLoop
	apstrSql = apstrSql & " AND 売上年月 BETWEEN '" & LEFT(Format(DateAdd("yyyy",-1,agstrMonthFrom & "/01"),"yyyy/mm/dd"),7) & "' AND '" & LEFT(Format(DateAdd("yyyy",-1,agstrMonthTo & "/01"),"yyyy/mm/dd"),7) & "'"
	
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
		apstrSql = apstrSql & ",実績金額 DESC,売上年月"
	'実績金額
	else
		apstrSql = apstrSql & ",実績客数 DESC,売上年月"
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
		call csOutputLogTxt(Err.Number,"afGetData(craw.asp):" & Err.Description & "【SQL】" & apstrSql, "Error", "tar210")
		exit function	
	end select
	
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
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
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
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
'************************************************************************
dim apintCnt		'ｶｳﾝﾀ
dim agstrSQL
Dim xKikan1
Dim xKikan2
	
	afInsWork = false
	
	If (Cstr(apintDateJyoken) = "1") Then
		xKikan1 = agintYear & "年度" 
		xKikan2 = left(agstrDateH_F,4) & "年" & mid(agstrDateH_F,6,2) & "月" & right(agstrDateH_F,2) & "日" & " ～ " & left(agstrDateH_T,4) & "年" & mid(agstrDateH_T,6,2) & "月" & right(agstrDateH_T,2) & "日"
	Else
		xKikan1 = left(agstrMonthFrom,4) & "年" &  right(agstrMonthFrom,2) & "月度" & " ～ " & left(agstrMonthTo,4) & "年" &  right(agstrMonthTo,2) & "月度"
		xKikan2 = left(agstrDateH_F,4) & "年" & mid(agstrDateH_F,6,2) & "月" & right(agstrDateH_F,2) & "日" & " ～ " & left(agstrDateH_T,4) & "年" & mid(agstrDateH_T,6,2) & "月" & right(agstrDateH_T,2) & "日"	
	End If
	
	agstrSql = "INSERT INTO SVA_月別予算実績表"
	agstrSql = agstrSql & "(SESSIONID,作成日時,企業CD,企業CDL,企業名称L,店舗CD,NO,店舗名称,企業名称R,実年,年,月,検索条件"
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
		'-----実際の年
		agstrSql = agstrSql & "," & left(apintYm,4)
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
		'-----実際の年
		'if cint(agintNendoFlg) = 1 then
		'	If cint(right(apintYm,2)) =< Cint(right(agstrMonthTo,2)) Then
		'		agstrSql = agstrSql & "," & cint(left(agstrDateN_T,4)) + 1
		'	Else
		'		agstrSql = agstrSql & "," & cint(left(agstrDateN_T,4))
		'	End If			
		'else
		'	If cint(right(apintYm,2)) =< Cint(right(agstrMonthTo,2)) Then
		'		agstrSql = agstrSql & "," & cint(left(agstrDateN_F,4)) + 1
		'	Else
		'		agstrSql = agstrSql & "," & cint(left(agstrDateN_F,4))
		'	End If			
		'end if 		
		agstrSql = agstrSql & "," & left(apintYm,4)
		if cint(agintNendoFlg) = 1 then
			agstrSql = agstrSql & "," & cint(left(agstrDateN_T,4))
		else
			agstrSql = agstrSql & "," & cint(left(agstrDateN_F,4))
		end if 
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
		agstrSql = agstrSql & ", NULL"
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
		call csOutputLogTxt(Err.Number,"afInsWork(craw.asp):" & Err.Description & "【SQL】" & agstrSql, "Error", "tar210")
		exit function
	end if
	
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
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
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
			Call csOutputLogTxt(err.number, "afInsertWkDataSummary(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tar210")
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
	'xSql = xSql & "     , 年"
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
		'If apintKigyoCdLoopCnt = 1 Then
			xSql = xSql & "     , 企業CDL"
			xSql = xSql & "     , 企業名称L"
		'Else
		'	xSql = xSql & "     , NULL"
		'	xSql = xSql & "     , NULL"
		'End If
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
		'xSql = xSql & "     , 年"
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
		'If apintKigyoCdLoopCnt = 1 Then
			xSql = xSql & "     , 企業CDL"
			xSql = xSql & "     , 企業名称L"
		'End If
		xSql = xSql & "     , NO"
		If Not apblnFlgOutputSumKigyo Then
			xSql = xSql & "     , 企業名称R"
		End If
		'xSql = xSql & "     , 年"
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
		'If apintKigyoCdLoopCnt = 1 Then
			xSql = xSql & "     , 企業CDL"
			xSql = xSql & "     , 企業名称L"
		'Else
		'	xSql = xSql & "     , NULL"
		'	xSql = xSql & "     , NULL"
		'End If
		xSql = xSql & "     , 店舗CD"
		'実績客数
		if Cstr(agintSort) = "2" then
			xSql = xSql & "     , row_number() over(order by 実績金額 desc) as NO"
		elseif Cstr(agintSort) = "3" then
			xSql = xSql & "     , row_number() over(order by 実績客数 desc) as NO"
		end if
		xSql = xSql & "     , 店舗名称"
		If apblnFlgOutputSumKigyo Then
			'企業Rを非表示
			xSql = xSql & "     , NULL AS 企業名称R"
		Else
			'企業Rを通常表示
			xSql = xSql & "     , 企業名称R"
		End If
		'xSql = xSql & "     , 年"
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
		'If apintKigyoCdLoopCnt = 1 Then
			xSql = xSql & "     , 企業CDL"
			xSql = xSql & "     , 企業名称L"
		'Else
		'	xSql = xSql & "     , NULL"
		'	xSql = xSql & "     , NULL"
		'End If
		'店舗名に『総合計』表示
		xSql = xSql & "     , 99999 AS 店舗CD"
		if agintSort = 1 then
			'月順の場合
			xSql = xSql & "     , NO"
		end if
		xSql = xSql & "     , '' AS 店舗名称"
		If apblnFlgOutputSumKigyo Then
			'企業Rを非表示
			xSql = xSql & "     , NULL AS 企業名称R"
		Else
			'企業Rを通常表示
			xSql = xSql & "     , 企業名称R"
		End If
		'xSql = xSql & "     , 年"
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
		'If apintKigyoCdLoopCnt = 1 Then
			xSql = xSql & "     , 企業CDL"
			xSql = xSql & "     , 企業名称L"
		'End If
		If Not apblnFlgOutputSumKigyo Then
			xSql = xSql & "     , 企業名称R"
		End If
		'xSql = xSql & "     , 年"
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
		'If apintKigyoCdLoopCnt = 1 Then
			xSql = xSql & "     , 企業CDL"
			xSql = xSql & "     , 企業名称L"
		'Else
		'	xSql = xSql & "     , NULL"
		'	xSql = xSql & "     , NULL"
		'End If
		xSql = xSql & "     , 店舗CD"
		xSql = xSql & "     , 13 as NO"
		xSql = xSql & "     , 店舗名称"
		If apblnFlgOutputSumKigyo Then
			'企業Rを非表示
			xSql = xSql & "     , NULL AS 企業名称R"
		Else
			'企業Rを通常表示
			xSql = xSql & "     , 企業名称R"
		End If
		'xSql = xSql & "     , 年"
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
		'If apintKigyoCdLoopCnt = 1 Then
			xSql = xSql & "     , 企業CDL"
			xSql = xSql & "     , 企業名称L"
		'Else
		'	xSql = xSql & "     , NULL"
		'	xSql = xSql & "     , NULL"
		'End If
		'店舗名に『総合計』表示
		xSql = xSql & "     , 99999 AS 店舗CD"
		xSql = xSql & "     , '' AS 店舗名称"
		If apblnFlgOutputSumKigyo Then
			'企業Rを非表示
			xSql = xSql & "     , NULL AS 企業名称R"
		Else
			'企業Rを通常表示
			xSql = xSql & "     , 企業名称R"
		End If
		'xSql = xSql & "     , 年"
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
		'If apintKigyoCdLoopCnt = 1 Then
			xSql = xSql & "     , 企業CDL"
			xSql = xSql & "     , 企業名称L"
		'End If
		If Not apblnFlgOutputSumKigyo Then
			xSql = xSql & "     , 企業名称R"
		End If
		'xSql = xSql & "     , 年"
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
		call csOutputLogTxt(Err.Number,"afInsWork(craw.asp):" & Err.Description & "【SQL】" & agstrSql, "Error", "tar210")
		exit function
	end if
	
	'ﾃﾞｰﾀﾍﾞｰｽ接続解除
	call cfCloseDatabase
	
	If err <> 0 Then
		'エラー
	    apintError = 99
		Call csOutputLogTxt(err.number, "afInsertWkDataSummary(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tar210")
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
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
'************************************************************************
	Dim xSql
	Dim xstrTitle
	Dim apstrSelTenpo
	Dim apstrSelTenpo_Array
	
	afInsertWkData_Graph = False

On Error Resume Next
	

	'グラフタイトル(店舗名称)設定
	apstrSelTenpo	= Request("selMeisaiList")

	'(店舗起動)
	if Cstr(apintTenpoKbn) = "0" then
		apstrSelTenpo	= Session("wk_BrcCD")
	end if 
	apstrSelTenpo_Array  = split(cstr(apstrSelTenpo),",")
	
	'(全店舗選択)
	if apstrSelTenpo = "NOSELECT" or apstrSelTenpo = "0" then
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
	case "2"	'金額順
		agstrSearch = agstrSearch & "(金額順)"
	case "3"	'客数順
		agstrSearch = agstrSearch & "(客数順)"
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
		call csOutputLogTxt(Err.Number,"afInsWork(craw.asp):" & Err.Description & "【SQL】" & agstrSql, "Error", "tar210")
		exit function
	end if
	
	'ﾃﾞｰﾀﾍﾞｰｽ接続解除
	call cfCloseDatabase

	If err <> 0 Then
		'エラー
	    apintError = 99
		Call csOutputLogTxt(err.number, "afInsertWkData_Graph(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tar210")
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
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
'************************************************************************
	Dim xSql
	Dim xUriageNm
	Dim xSortNm
	Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afGraphHTML = False
	
	'グラフデータ抽出用SQL
	'グラフの表示は月を基本とする
	xSql = ""
	xSql = xSql & "SELECT タイトル, CONVERT(VARCHAR,月) + '月' AS 月, SUM(予算客数) AS 予算客数, SUM(予算金額) AS 予算金額"
	xSql = xSql & "     , SUM(実績客数) AS 実績客数, SUM(実績金額) AS 実績金額"
	xSql = xSql & "     , SUM(前年実績客数) AS 前年実績客数, SUM(前年実績金額) AS 前年実績金額"
	if agintSort = 1 then
		'月順の場合
		xSql = xSql & "		, [NO]"
	end if
	xSql = xSql & "  FROM SVA_G月別予算実績表"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrSystemDate & "'"
	xSql = xSql & " GROUP BY タイトル, 月"
	'月順の場合
	If agintSort = 1 Then
		xSql = xSql & " , NO"
		xSql = xSql & " HAVING NO <= 12"'合計行以外
		xSql = xSql & " ORDER BY NO"
	Else
		xSql = xSql & " HAVING 月 <> 99"'合計行以外
		If agintSort = 2 Then
			xSql = xSql & " ORDER BY 実績金額 DESC "
		Else 
			xSql = xSql & " ORDER BY 実績客数 DESC "
		End If		
	End If

	'グラフデータの存在チェック
	Select Case csIsReportDataExist(xSql, True)
		Case SQL_NG
			'SQLエラー
			apintError = 99
			Call csOutputLogTxt(err.number, "afGraphHTML(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tar210")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			apintError = SQL_DATA_NONE
			Exit Function
	End Select
		
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "tar210g.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	Select Case apintUriage
		Case "1"
			xUriageNm = "純売上(税込)金額"		
		Case "2"
			xUriageNm = "純売上(税抜)金額"
		Case "3"
			xUriageNm = "総売上(税込)金額"
		Case else
			xUriageNm = "総売上(税抜)金額"		
	End Select

	xobjSvf.AddItemAssign "横軸1", xUriageNm
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, agstrSystemDate)
	End If

	'帳票表示HTMLの生成
'	If bRunSuccess Then
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示%>
		<script language="javascript">
		<!--
			var jOption
			jOption = ''
			jOption = jOption +  'width = 900'
			jOption = jOption + ',height = 600'
			jOption = jOption + ',left = 50'
			jOption = jOption + ',top = 50'
			jOption = jOption + ',menubar = no'
			jOption = jOption + ',toolbar = no'
			jOption = jOption + ',location = no'
			jOption = jOption + ',status = no'
			jOption = jOption + ',resizable = yes'
			jOption = jOption + ',scrollbars = no'
			SubPdfWin = window.open('../tar210/pop_pdf.asp?hidPdfName=<%=fName%>&hidType=0','',jOption)
		-->
		</script>
<%	'Else
		'出力ｴﾗｰ
	'	Call SendRunReportError()
	'End If
	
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
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
'************************************************************************
	Dim xSql
	Dim xUriageNm
	Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afReportHTML = False
	
	
	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー"
	xSql = xSql & "     , case when 企業CD=" & aglngKigyoCd & " then 0 else 企業CD end as SORT企業CD "
	xSql = xSql & "  FROM SVA_月別予算実績表"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrSystemDate & "'"
	If apintTenpoKbn = 1 Then
		'本部ログインの場合
		If Request("MeisaiSelTenpo") <> "" And _
		   Request("MeisaiSelKigyo") <> "" Then
			xSql = xSql & "   AND 企業CD = '" & Request("MeisaiSelKigyo") & "'"
			xSql = xSql & "   AND 店舗CD = '" & Request("MeisaiSelTenpo") & "'"
		End if
	End IF
	If apintMeisai = 1 Then
			xSql = xSql & "   AND 企業CD = '99999999'"
			xSql = xSql & "   AND 店舗CD = '99999'"
	End If

	xSql = xSql & " ORDER BY"
	'xSql = xSql & "       企業CD"
	xSql = xSql & "       SORT企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , NO"
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, True)
		Case SQL_NG
			'SQLエラー
			apintError = 99
			Call csOutputLogTxt(err.number, "afReportHTML(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tar210")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			apintError = SQL_DATA_NONE
			Exit Function
	End Select
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "tar210.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")

	Select Case apintUriage
		Case "1"
			xUriageNm = "（純売上(税込)表示）"		
		Case "2"
			xUriageNm = "（純売上(税抜)表示）"
		Case "3"
			xUriageNm = "（総売上(税込)表示）"
		Case else
			xUriageNm = "（総売上(税抜)表示）"		
	End Select	
	xobjSvf.AddItemAssign "売上実績", xUriageNm

	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, agstrSystemDate)
	End If
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示%>
		<script language="javascript">
		<!--
			var jOption
			jOption = ''
			jOption = jOption +  'width = 900'
			jOption = jOption + ',height = 600'
			jOption = jOption + ',left = 50'
			jOption = jOption + ',top = 50'
			jOption = jOption + ',menubar = no'
			jOption = jOption + ',toolbar = no'
			jOption = jOption + ',location = no'
			jOption = jOption + ',status = no'
			jOption = jOption + ',resizable = yes'
			jOption = jOption + ',scrollbars = no'
			SubPdfWin = window.open('../tar210/pop_pdf.asp?hidPdfName=<%=fName%>&hidType=1','',jOption)
		-->
		</script>
<%	Else
		'出力ｴﾗｰ
		Call SendRunReportError()
	End If
%>
<%
	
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
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
'************************************************************************
	Dim asintCnt
	Dim asintCnt2
	Dim asstrResultFlg
	Dim asstrlinkHtml
	Dim asstrPara0
	Dim asstrPara1
	Dim asstrPara2
	Dim asstrPara3
	Dim asstrText(15)		'1～15：予算客数～前年比
	Dim agstrSQL
	Dim xstrBGColor
	Dim xintCnt
	Dim xIdx

	Dim apstrGoukeiTbl() '合計
	Dim xstrBackBtn
	Dim xstrNextBtn
	Dim xstrBtnTable
	Dim xintSelectIdx
	Dim xintNextNedFlg
	
On error Resume next
	redim preserve apstrGoukeiTbl(15,0)
	
	'操作監視履歴(検索終了)
	if PG_KANSHI="ON" then
		Call cfSrchWriteEndLog(false,agstrSysDate)
	end if
	
	'個別JavaScript読み込み
	Call asCreateJavascript_crw

	'初期化
	xstrBackBtn = "hidden"
	xstrNextBtn = "hidden"
	'xstrBtnTable = "display:none;"

	'明細店舗名称取得
	Call afGetTenpoData
	If apintTenpoKbn = 1 Then
		'店舗セレクトボックスの現在選択されているデータ位置を取得(本部ログイン時のみ)
		xintSelectIdx = 0
		apintSelectIdx = 0
		xintCnt = 0
		For xIdx = 1 To Ubound(apstrSelTenpoData, 2)
			If Cstr( right(("0000000" & apstrSelTenpoData(2, xIdx-1)),8) & right(("00000" & apstrSelTenpoData(0, xIdx-1)),5)) <>  Cstr( right(("0000000" & apstrSelTenpoData(0, xIdx)),8) & right(("00000" & apstrSelTenpoData(0, xIdx)),5)) then
				xintCnt = xintCnt + 1
				If Cstr(apstrSelTenpoData(0, xIdx)) = Cstr(apstrSelTenpoCd_Meisai) And Cstr(apstrSelTenpoData(2, xIdx)) = Cstr(apstrSelKigyoCd_Meisai) then  
					xintSelectIdx = xintCnt
					apintSelectIdx = xintCnt
				End IF
			End If
		Next

		'現在の選択位置が0よりも大きい場合は、「前へ」を表示
		If 0 < xintSelectIdx Then
			xstrBackBtn = "visible"
		End If 
	
		'現在の選択位置が総選択肢件数よりも小さい場合は、「次へ」を表示
		If xintSelectIdx < xintCnt Then
			xstrNextBtn = "visible"
		End If
	End if
	
	If Cstr(apstrSelTenpoCd_Meisai) = "" Then
		'初回起動時の場合、検索対象の店舗CDを設定
		apstrSelTenpoCd_Meisai = apstrSelTenpoData(0,0)
		apstrSelKigyoCd_Meisai = apstrSelTenpoData(2,0)
	End If

		'-----ﾜｰｸ抽出SQL作成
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
		agstrSQL = agstrSQL & ",実年"
		agstrSQL = agstrSQL & " FROM SVA_月別予算実績表"
		agstrSQL = agstrSQL & " WHERE SESSIONID = '" & agstrSessionID & "'"
		agstrSQL = agstrSQL & " AND 作成日時 = '" & apstrDateTime & "'"
		agstrSQL = agstrSQL & " AND 店舗CD = '" & Cstr(apstrSelTenpoCd_Meisai) & "'"
		agstrSQL = agstrSQL & " AND 企業CD = '" & Cstr(apstrSelKigyoCd_Meisai) & "'"
		
		If Cstr(apintMeisai) = "0" Then
			agstrSQL = agstrSQL & "   AND 企業CD <> '99999999'"
			agstrSQL = agstrSQL & "   AND 店舗CD <> '99999'"
		End If

		If Cstr(apintMeisai) = "1" Then
			agstrSQL = agstrSQL & "   AND 企業CD = '99999999'"
			agstrSQL = agstrSQL & "   AND 店舗CD = '99999'"
		End If
		'agstrSQL = agstrSQL & " AND 企業CD = " & apstrKigyoCdLoop
		agstrSQL = agstrSQL & " ORDER BY 企業CD,店舗CD,NO"
		'-----ﾜｰｸの取得
		asstrResultFlg = cfMkArraySearchData(agstrSQL,aglngTotalData,agstrTblData,True)

	'ｼﾞｰ・ｻﾞｰの場合は表示企業名称を取得
	If apintScreenId = 1 Or apintScreenId = 2 Then
		'総合計
		If Cstr(apstrSelTenpoCd_Meisai) = "99999" Then
			'「選択なし」以外
			If apstrselKigyoCd <> "0" Then
				If Not(afGetKigyoNm(apstrselKigyoCd)) Then
					Exit Sub
				End If
			End If
		Else
			If Not(afGetKigyoNm(apstrSelKigyoCd_Meisai)) Then
				Exit Sub
			End If
		End If
	End If
	
   apstrHeader = agstrTblData(25,0) & "　" & agstrTblData(26,0)		
%>
<!-- HTML表示開始 -->
  <form name="frmMeisai">
<!-- 前へ / 次へ ボタン -->	
	<br>
	<table style="<%=xstrBtnTable%>;">
	  <tr>
	    <td>
	      <img src="<%=G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" id="btnPrevData" alt="前のデータ"
	           onclick="asjBtnMovePage('0');" style="visibility:<%=xstrBackBtn%>" />
	    </td>
	    <td width="10px">&nbsp;</td>
	    <td>
	      <img src="<%=G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" id="btnNextData" alt="次のデータ"
	           onclick="asjBtnMovePage('1');" style="visibility:<%=xstrNextBtn%>" />
	    </td>
	  </tr>
	</table>

<!-- 検索条件表示部 -->
<%
	    '----------------------------------------------
	    '　検索条件HTML生成
	    '----------------------------------------------
	    Call asMakeKensakuInfoHTML
%> 
<!-- PDF出力ﾎﾞﾀﾝ表示 -->
		<br>
<% '本部ログイン時
	if Cint(apintTenpoKbn) = 1 Then %>
		<table>
			<tr>
<% '選択店舗が一件以上存在する場合
   if apintSelTenpoCnt > 1 then %>
			  <td>
				<img src="<%=G_CON_IMG_BTN_ALLDATA_PDF%>" class="img_button" id="btnOutPDFAll" alt="全店舗PDF出力"
		           onclick="asjOutPDFAllOnClick();" />&nbsp;&nbsp;&nbsp;
			  </td>
<% end if %>
<% If (apblnFlgOutputSumKigyo <> False And apblnFlgOutputSumKigyo <> "False") Or apblnFlgOutputSumKigyo = False Or Cstr(apstrSelKigyoCd_Meisai) & Cstr(apstrSelTenpoCd_Meisai) <> "9999999999999" Then %>
		      <td>
		        <img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button" id="btnOutPDF" alt="選択店舗PDF出力"
		           onclick="asjOutPDFOnClick();" />
		      </td>
<% End If %>
			</tr>
		</table>
<% else %>
		<table>
			<tr>
			  <td>
				<img src="<%=G_CON_IMG_BTN_DATA_PDF%>" class="img_button" id="btnOutPDFAll" alt="データ出力"
		           onclick="asjOutPDFOnClick();" />&nbsp;&nbsp;&nbsp;
			  </td>
			</tr>
		</table>
<% end if %>
		<br>
<!-- ページ遷移用hidden -->
	<input type="hidden" name="hidSelPos" value="<%=xintSelectIdx%>">
	<input type="hidden" name="hidDateTime" value="<%=apstrDateTime%>">
	<input type="hidden" name="hidKigyoCd" value="<%=aplngKigyoCd%>">
	<input type="hidden" name="hidFlgOutputSumKigyo" value="<%=apblnFlgOutputSumKigyo%>">	
	<input type="hidden" name="selMeisaiList">
<%
If (apblnFlgOutputSumKigyo = "False" Or apblnFlgOutputSumKigyo = False)  And Cstr(apstrSelKigyoCd_Meisai) & Cstr(apstrSelTenpoCd_Meisai) = "9999999999999" Then
%>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="40%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red" ><strong><%=MSG_ERR018%><strong></font>
	</td></tr>
	</table>

<%
'		Call asErrorHTML()
Else
%>
	<table class="tbl_radius tbl_shadow" align="left" style="width:750px;height:76px">
	<tr>
		<td WIDTH="30px">
	<td WIDTH="1050px">
	
		<!--右画面-->
		<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
		<tbody>
		
		<!--ﾍｯﾀﾞｰ部-->
		<tr height=17px align="center">
			<TD align="center" CLASS="cell_header" NOWRAP ROWSPAN="2">売上月</TD>
			<TD CLASS="cell_header" NOWRAP colspan="3">予算</TD>
			<TD CLASS="cell_header" NOWRAP colspan="7">実績</TD>
			<TD CLASS="cell_header" NOWRAP colspan="5">前年実績</TD>
		</tr>
		<tr height=17px>
			<TD align="center" CLASS="cell_header" NOWRAP width="50px">客数</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="50px">客単価</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="80px">金額</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="50px">客数</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="50px">予算比</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="50px">客単価</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="80px">金額</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="50px">予算比</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="80px">日平均客数</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="80px">日平均金額</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="50px">客数</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="50px">前年比</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="50px">客単価</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="80px">金額</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="50px">前年比</TD>
		</tr>				
<%		
		xintCnt = 0
		xintNextNedFlg = 0
		for asintCnt = 1 to 13
			If asintCnt < 13 Then
			'-----ﾃﾞｰﾀがある時予算実績表(日別)にﾘﾝｸか総合計でない場合
				if (ccur(agstrTblData(10,asintCnt-1)) <> 0 or ccur(agstrTblData(12,asintCnt-1)) <> 0 _
					 Or ccur(agstrTblData(13,asintCnt-1)) <> 0  or ccur(agstrTblData(16,asintCnt-1)) <> 0 _
					 Or ccur(agstrTblData(20,asintCnt-1)) <> 0  or ccur(agstrTblData(23,asintCnt-1)) <> 0) _
					 And Cstr( right(("0000000" & agstrTblData(2, asintCnt-1)),8) & right(("00000" & agstrTblData(3, asintCnt-1)),5)) <> "9999999999999" then
				
					Select Case Right(Session("PROCID"),1)
					Case "0"
						'★ 通常企業 ★
						'店舗CD
						asstrPara1 = "'" & right("0000" & agstrTblData(3,asintCnt-1),4) & "'"	
					Case "1","2","3"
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
					If Not cfCheckUseFunction_t("TAR18",true) Then
						asstrlinkHtml = agstrTblData(8,asintCnt-1)
					Else
						asstrlinkHtml = "<a HREF='#' onClick='asjMoveHibetu(" & apintScreenId & "," & agstrTblData(27,asintCnt-1) & "," & agstrTblData(8,asintCnt-1) & ");'>" & agstrTblData(8,asintCnt-1) & "</A>"
					End if					
				else
					asstrlinkHtml = agstrTblData(8,asintCnt-1)
				end if 			
			End If
			xstrBGColor = P_CON_DISP_WHITE			
			if xintCnt mod 2 = 0 then
				'偶数行は背景色を変更
				xstrBGColor = P_CON_DISP_YELLOW
			end if 
			xintCnt = xintCnt + 1
%>		
		<tr height=17px>
		<%If asintCnt < 13 Then%>
				<TD align="center" CLASS="<%=xstrBGColor%>" NOWRAP><% = asstrlinkHtml %></TD>				
		<%End If%>
		
<%			for asintCnt2 = 1 to 15 step 1
				
				if (isnull(agstrTblData(9+asintCnt2,asintCnt-1)) = true or agstrTblData(9+asintCnt2,asintCnt-1) = "") then'or '_
					'全角ｽﾍﾟｰｽ
					asstrText(asintCnt2) = cfSetSpace("")
				else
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
				end if
				If asintCnt = 13 Then
					xstrBGColor = "cell_header"
				End If
			If asintCnt = 13  And asintCnt2 = 1 Then				 
%>
				<TD align="right" bgColor="<% = SELL_TABLE_FIELD %>" CLASS="cell_header" NOWRAP width="5%">合計
				</TD>
			<%End If%>
			<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = asstrText(asintCnt2) %></TD>

<%			next %>

		</tr>
<%		next %>
		</tbody>
		</table>
	</td>
	</tr>
	</tbody>
	</table>	
 <%
End If
	'操作監視履歴(検索終了)
	If (PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, agstrSystemDate)
	End If

%>
  </form>
<!-- 明細ﾃﾞｰﾀ存在時のみ、詳細分析ﾎﾞﾀﾝを表示する -->
<script Language="JavaScript">
<!--

	//詳細分析ﾎﾞﾀﾝを表示
	//asjSetImgBunsekiDisplay(1);
	
	// 選択されている店舗CDをfrmKensakuに移送
	frmKensaku.hidSelMeisaiKigyoCd.value = '<%=apstrSelKigyoCd_Meisai%>';
	frmKensaku.hidSelMeisaiTenpoCd.value = '<%=apstrSelTenpoCd_Meisai%>';
	// 検索条件Cookie保存
	asjSetCookieForPageMove();
	frmKensaku.hidBackflg.value = 0;
-->
</script>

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
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	If apintError=SQL_DATA_NONE Then
		'操作監視履歴(検索終了)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(True,agstrSysDate)
		End If
	End If
	
	'エラー分別
	Select Case apintError
		Case 10
			apstrMsg = MSG_ERR018
		Case "11"
			'「対象期間の設定が異なりますので合計は表示できません<br>同一条件になるように条件を絞って検索してください。」
			apstrMsg = MSG_ERR018
		Case SQL_DATA_NONE
			apstrMsg = MSG_INF007
		Case SQL_NG
			apstrMsg = MSG_ERR001
		Case SQL_DATA_DEL
			apstrMsg = MSG_ERR002
		Case WORK_SET_ERR
			apstrMsg = "WKテーブルの作成に失敗しました。"
		Case else
			apstrMsg = "処理中にエラーが発生しました(管理者に問い合わせてください)"
	End Select
	
	'HTML作成
%>
	<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="40%" width="100%">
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
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
'************************************************************************
Dim apstrSql		'SQL文
Dim xTempcd 
Dim xKigyoCd

	afGetTenpo = false

	Select Case Right(Session("PROCID"), 1)
		Case "0"	'★通常機能
			xTempcd = pTempcd
			xKigyoCd = aglngKigyoCd
		Case "1","2","3"	'★ｼﾞｰ/SVR機能
			xTempcd = Right(pTempcd,4)
			xKigyoCd = LEFT(pTempcd,8)
	End Select

	apstrSql = "SELECT 店舗名称 FROM M_店舗"
	If Cstr(apintTenpoKbn) <> "0" Then
		'店舗絞込み
		apstrSql = apstrSql & " INNER JOIN ("
		apstrSql = apstrSql &   cfGetSelectedTenpoSubQuery(apintScreenId, aglngKigyoCd, apstrUserID, 0, "", apstrselKigyoCd, pTempcd)
		apstrSql = apstrSql & " ) WK_選択店舗 "
		apstrSql = apstrSql & " ON "
		apstrSql = apstrSql & "     M_店舗.企業CD = WK_選択店舗.企業CD "
		apstrSql = apstrSql & " AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	Else
		apstrSql = apstrSql & " WHERE  "
		apstrSql = apstrSql & "     M_店舗.企業CD =  " & aglngKigyoCd
		apstrSql = apstrSql & " AND M_店舗.店舗CD =  " & pTempcd
	End If

	Select Case cfGetSearchData(apstrSql,agstrGrfTitle,true)
	case SQL_NG
	'ｴﾗｰ
		apintError = SQL_NG
		call csOutputLogTxt(Err.Number,"afGetTenpo(craw.asp):" & Err.Description & "【SQL】" & apstrSql, "Error", "tar210")
		call asErrorHTML()
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		exit function
	case SQL_SUCCESS
	end select
	
	afGetTenpo = true

End function
%>
<%
Sub asMakeKensakuInfoHTML()
'************************************************************************
'*  関数名　　: Sub asMakeKensakuInfoHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細HTML作成(検索条件表示部)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
'************************************************************************	
Dim xIdx
Dim xstrSelectBoxValue		'ｾﾚｸﾄﾎﾞｯｸｽの値(店舗CD,企業CDのｶﾝﾏ区切り)
Dim xstrDiv
Dim xKigyoTitle
Dim xHyoujiJun
Dim xHyoujiJouken
Dim xstrDispTenpoNm
Dim xintGokeiFlg

	'個別JavaScript読み込み
	'Call asCreateJavascript_crw
	if Cstr(Session("Wk_ComType")) <> CON_TENPO Then
		If (apintScreenId = 1 Or apintScreenId = 2) Then
			If apstrDispKigyoNm <> "" Then
				xstrDiv = "width:770px;height:60px;"
			Else
				xstrDiv = "width:770px;height:40px;"
			End If
		else
			xstrDiv = "width:770px;height:40px;"
		end if
	else
		xstrDiv = "width:770px;height:20px;"
	end if
		xstrDiv = "width:770px;"

	Select Case request("HyoujiJun")
	Case "1"
		xHyoujiJun = "月順"
	Case "2"
		xHyoujiJun = "金額順"
	Case Else
		xHyoujiJun = "客数順"
	End	Select	
	
	select case request("HyoujiJoken")
	case "1"
		xHyoujiJouken = "純売上（税込）"
	case "2"
		xHyoujiJouken = "純売上（税抜）"
	case "3"
		xHyoujiJouken = "総売上（税込）"
	case else
		xHyoujiJouken = "総売上（税抜）"
	End	Select	
	
	xintGokeiFlg = 0
	
%>
<!-- 検索条件表示部 -->
	<div class="divMeisaiFrame">
		<table>
		  <tr>
		    <td width="60px">対象日</td>
			<td>：&nbsp;&nbsp;</td>
			<td><%=apstrHeader%></td>
		    <td style="padding-left:18px;">表示順&nbsp;&nbsp;：&nbsp;&nbsp; <%=xHyoujiJun%></td>
		    <td style="padding-left:18px;">表示条件&nbsp;&nbsp;：&nbsp;&nbsp; <%=xHyoujiJouken%></td>
		  </tr>

<% 'ジー、ザーでログインした場合、企業名を表示する
	If (apintScreenId = 1 Or apintScreenId = 2) Then
		If Cstr(apintScreenId) = "1" Then
			xKigyoTitle = "企業名(R)"
		End If
		If Cstr(apintScreenId) = "2" Then
			xKigyoTitle = "企業名(E)"
		End If
%>
		<tr>
			<td width="60px"><%=xKigyoTitle%></td>
			<td>：&nbsp;&nbsp;</td>
			<td><%=apstrDispKigyoNm%></td>
		</tr>
<%
	End If
%>
		  
<% '店舗ログイン時は表示しない
	if Cint(apintTenpoKbn) = 1 Then 
	
%>
		  <tr>
			<td width="60px">店舗名</td>
			<td>：&nbsp;&nbsp;</td>
			<td>
			  <select name="selTenpoMeisai" class="sel_MeisaiTenpo" onchange="asjSelMeisaiTenpoChange(this.value)">
<%				for xIdx = 0 to ubound(apstrSelTenpoData, 2)
					xstrSelectBoxValue = apstrSelTenpoData(2, xIdx) & "," & apstrSelTenpoData(0, xIdx)
					If Cstr( right(("0000000" & apstrSelTenpoData(2, xIdx)),8) & right(("00000" & apstrSelTenpoData(0, xIdx)),5)) = "9999999999999" Then
%>
						<option value="<%=xstrSelectBoxValue%>"
						<%
						If Cstr(apstrSelTenpoData(0, xIdx)) = Cstr(apstrSelTenpoCd_Meisai) And Cstr(apstrSelTenpoData(2, xIdx)) = Cstr(apstrSelKigyoCd_Meisai) then  
						%>							
						selected
						<%End If%>								
						>★総合計★</option>
<%				
                    Else
%> 
						<option value="<%=xstrSelectBoxValue%>"
						<%
						If Cstr(apstrSelTenpoData(0, xIdx)) = Cstr(apstrSelTenpoCd_Meisai) And Cstr(apstrSelTenpoData(2, xIdx)) = Cstr(apstrSelKigyoCd_Meisai) then  
						%>							
						selected
						<%End If%>								
						><%=apstrSelTenpoData(1, xIdx)%></option>
<%
					End If
				next
%>
			  </select>
		    </td>
		  </tr>
<%  else %>
	<input type="hidden" name="selTenpoMeisai" value="<%=apstrselTenpoCd%>">
<%  end if %>
		</table>
	</div>
<%
End Sub
%>
<%
Function afGetKigyoNm(xKigyoCd)
'************************************************************************
'*  関数名　　: Function afGetKigyoNm() 
'*  版数　　　: 001
'*  機能概要　: 企業名取得(ｼﾞｰ・ｻﾞｰのみ)
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: Rev 11.8.2 新規作成 by T.Yamamura
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
	
	'初期化
	afGetKigyoNm = false
	
	xSql = " SELECT 企業略称 FROM M_企業 WHERE CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)) = " & xKigyoCd & " "
		
	'SQL実行
	select case cfMkArraySearchData(xSql,xCnt,xData,true)
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afGetKigyoNm(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		Call asEditError(SQL_NG, 1)
		exit function
	case SQL_DATA_NONE
		Call asEditError(SQL_DATA_NONE, 1)
		exit function
	end select
	
	apstrDispKigyoNm = xData(0,0)
	
	afGetKigyoNm = true
End Function
%>
<%
Function afJudgeGoukeiOutput()
'************************************************************************
'*  関数名　　　: Function afJudgeGoukeiOutput()
'*  機能概要　　: 総合計を出力するかの判断処理
'*  引数　　　　: 無し
'*  戻り値　　　: ※ SQL_DATA_NONE(-100):ﾃﾞｰﾀ無し / SQL_NG(-99):ｴﾗｰ
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.8.2 新規作成 by T.Yamamura
'************************************************************************
Dim xSql
Dim xCnt
Dim xTemp()
Dim xResult

	'対象期間が違う場合は総合計出力しない
	xSql = ""
	xSql = xSql & " SELECT SESSIONID,作成日時,99999999 AS 企業CD "
	xSql = xSql & " , 企業CDL,99999 AS 店舗CD"
	xSql = xSql & "   FROM SVA_月別予算実績表"
	xSql = xSql & "  WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "    AND 作成日時 = '" & agstrSystemDate & "'"
	xSql = xSql & "  GROUP BY SESSIONID,作成日時,企業CDL"
	xSql = xSql & "  ,検索条件,対象期間1,対象期間2"
	xResult = cfMkArraySearchData(xSql,xCnt,xTemp,true)

	Select Case xResult 
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afJudgeGoukeiOutput(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintError = 99
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
			xResult = xCnt
	End Select	
	
	afJudgeGoukeiOutput = xResult

End Function
%>
<%
Function afGetTenpoData()
'************************************************************************
'*  関数名　　: Function afGetTenpoData() 
'*  版数　　　: 001
'*  機能概要　: 店舗セレクトボックス内容を取得する
'*  引数　　　: 
'*  戻り値　　: True:成功
'*  　　　　　: False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
'************************************************************************
	Dim xstrSql
	Dim xResult
	
	afGetTenpoData = false

	'SQL作成
	xstrSql = "SELECT 店舗CD, 店舗名称,企業CD "
	xstrSql = xstrSql & "     , case when 企業CD=" & aglngKigyoCd & " then 0 else 企業CD end as SORT企業CD "
	xstrSql = xstrSql & " FROM SVA_月別予算実績表 "
	xstrSql = xstrSql & " where SESSIONID = '" & agstrSessionID & "'"
	xstrSql = xstrSql & " and 作成日時 = '" & apstrDateTime & "'"
	'------------------------------------------------------
	'	出力内容
	'------------------------------------------------------
	select case apintMeisai
	case "0"
		'店舗明細
		xstrSql = xstrSql & " AND 店舗CD <> 99999 "  	
	case "1"
		'総合計
		xstrSql = xstrSql & " AND 店舗CD = 99999 "  	
		xstrSql = xstrSql & " AND 企業CD = 99999999 "
	case "2"
	If apblnFlgOutputSumKigyo = "False" Or apblnFlgOutputSumKigyo = False Then
		xstrSql = xstrSql & " UNION "
		xstrSql = xstrSql & "SELECT '99999' AS 店舗CD , '総合計' AS 店舗名称,'99999999' AS 企業CD "
		xstrSql = xstrSql & " , '99999999' as SORT企業CD "
		xstrSql = xstrSql & " FROM SVA_月別予算実績表 "
	End If
	end select
		xstrSql = xstrSql & " GROUP BY 店舗CD,店舗名称,企業CD"
		xstrSql = xstrSql & " ORDER BY"
		xstrSql = xstrSql & "       SORT企業CD"
		xstrSql = xstrSql & "     , 店舗CD "

	'SQL実行
	select case cfMkArraySearchData(xstrSql, apintSelTenpoCnt, apstrSelTenpoData, True)
		case SQL_SUCCESS
		case SQL_DATA_NONE
			'Call asEditError(SQL_DATA_NONE, 1)
			exit function
		case SQL_NG
			'Call asEditError(SQL_NG, 1)
			Call csOutputLogTxt(err.number, "afGetTenpoData(crw.asp):" & err.Description & "【SQL】" & xstrSql, "Error",apstrPrcID)
			exit function
	end select

	afGetTenpoData = true

end function
%>
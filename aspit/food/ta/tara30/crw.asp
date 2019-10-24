<%@ Language=VBScript %>
<%Option Explicit%>
<%Response.Buffer = True%>
<%
Response.Charset = "Shift_JIS"

Dim fName
Dim bRunSuccess
Dim bHeaderAdded

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名　　: crw.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ﾌﾟﾚﾋﾞｭｰ画面作成
'*  備考　　　　　: 
'*  更新履歴　    : Rev 13.3.6  新規作成 by 福岡
'*          　    : Rev 13.7.25 皿数の取得先テーブル変更 by 土井
'************************************************************************
%>

<%
'■変数宣言
'SESSION変数
Dim aplngLogonKigyoCd	'ﾛｸﾞｲﾝ企業CD
Dim apintTenpoKbn		'店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
Dim apintFcMode			'(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
Dim apstrLogonUserId	'ﾛｸﾞｵﾝﾕｰｻﾞID
Dim apstrTenpoCd		'ﾛｸﾞｲﾝ店舗CD
Dim apstrKigyoKbn		'利用者区分
Dim apstrCreateDate		'ﾜｰｸ作成日時
Dim apstrPhase			'Phase
'検索引継項目
Dim apintYear			'対象期間(年From)
Dim apintMonth			'対象期間(月From)
Dim apintSyuturyoku		'出力内容(0:店舗明細 1:総合計 2:店舗明細＋総合計)
Dim apintOutputType		'出力種類(1:パターン１ 2:パターン２ 3:両方)
Dim aplngSelKigyoCd		'選択企業CD
Dim apstrSelTenpoIdx	'選択店舗Index
Dim apstrSelTenpoCd		'選択店舗CD(ｶﾝﾏ編集)

'判断ﾌﾗｸﾞ
Dim apblnFlgOutputSumKigyo		'企業総合計出力ﾌﾗｸﾞ
Dim apblnFlgOutputSum			'総合計出力ﾌﾗｸﾞ
Dim apblnFlgTenpoNoSelect		'店舗選択無しﾌﾗｸﾞ(True:店舗選択無し)
Dim apblnFlgTenpoMultiSelect	'店舗複数選択ﾌﾗｸﾞ

Dim apblnFlgOutputTimeKbnDef	'出力時間区分相違フラグ
Dim apblnFlgJikantaiDef			'時間帯相違フラグ
Dim apintOutputTimeKbnWk		'出力時間区分ワーク
Dim apstrJikantaiStrWk			'時間帯ワーク

'企業ﾏｽﾀ設定値
Dim apstrKessanM				'決算月
Dim apstrKessanD				'決算日
Dim apintNendoFlg				'年度ﾌﾗｸﾞ
Dim apintGetudoFlg				'月度ﾌﾗｸﾞ
Dim apstrSyu_Syonichi			'週初日
Dim apintSyu_Yobi				'週初曜日
'出力対象期間
Dim apstrDateF					'対象日FROM
Dim apstrDateT					'対象日TO
'ﾙｰﾌﾟ処理用変数
Dim aparrKigyoLoopDataTbl		'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoCSVLoopDataTbl	'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列
Dim apstrLoopKigyoCd			'ﾙｰﾌﾟ処理内企業CD
Dim apstrLoopTenpoCdCSV			'ﾙｰﾌﾟ処理内店舗CDCSV
Dim apintKigyoCdLoopCnt			'企業CDﾙｰﾌﾟの件数

'明細ﾃﾞｰﾀ用変数
Dim apstrMeisaiTenpoList()			'明細店舗ﾘｽﾄﾃﾞｰﾀ
Dim aplngMeisaiTenpoCnt				'明細店舗ﾘｽﾄ総数
Dim apstrMeisaiTenpoCd				'明細部で指定したCD(8桁企業CD + 5桁店舗CD)
Dim apstrMeisaiDataTokei()			'明細表示ﾃﾞｰﾀ
Dim apstrMeisaiDataTokeiHeikin()	'明細表示ﾃﾞｰﾀ(平均)

Const P_CON_OUTPUTTYPE_PTN1   = 1	'出力種類(パターン１)
Const P_CON_OUTPUTTYPE_PTN2   = 2	'出力種類(パターン２)
Const P_CON_OUTPUTTYPE_BOTH   = 3	'出力種類(両方)

	'ﾒｲﾝ処理
	Call asMain()

	'DB接続解除
	Call cfCloseDatabase()
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　　: Sub asMain()
'*  機能概要　　: 明細ﾒｲﾝ処理
'*  引数　　　　: 無し
'*  戻り値　　　: 無し
'*  備考　　　　: 
'*  更新履歴　    : Rev 13.3.6 新規作成 by 福岡
'************************************************************************
Dim xIdx				'ﾙｰﾌﾟｶｳﾝﾀ
Dim xTempFromDate		'一時保存用変数(対象日From)
Dim xTempEndDate		'一時保存用変数(対象日To)
Dim xSumCount
Dim xJikantai()

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If

	'----------------------------------------------
	'　変数初期化
	'----------------------------------------------
	xTempFromDate = ""
	xTempEndDate  = ""
	apstrCreateDate = cfSetDatetime()
	
	'----------------------------------------------
	'　セッション値・前画面での入力値を取得
	'----------------------------------------------
	'ｾｯｼｮﾝ値の取得
	apstrTenpoCd      = Trim(CStr(Session("wk_BrcCD")))		'店舗CD
	apstrKigyoKbn     = Trim(CStr(Session("wk_ComType")))	'利用者区分
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
    apintTenpoKbn	  = 0

	If Request("hidProcId") <> "" Then
		Session("PROCID") = Request("hidProcId")
	End If
	apintFcMode       = CInt(Right(Session("PROCID"),1))

	apstrLogonUserId  = Session("LOGONID")

	apstrPhase      = Request("processing")		'ﾌｪｰｽﾞ
	apintYear       = Request("TaisyoYearFrom")	'対象期間(年)
	apintMonth      = Request("TaisyoMonthFrom")'対象期間(月)
	apintSyuturyoku = Request("rdoShuturyoku")	'出力内容
	aplngSelKigyoCd  = Request("selKigyo")		'選択企業CD
	apstrSelTenpoIdx = Replace(CStr(Request("selTenpo")), " ", "")	'選択店舗Index

	apintOutputType = CInt(Request("rdoOutputType"))		'出力種類

	'明細店舗ﾘｽﾄで選択した店舗CD(8桁企業CD + 5桁店舗CD)
	apstrMeisaiTenpoCd = Request("selMeisaiTenpo")

	apstrCreateDate = Request("CreateDate")'作成日時ｾｯﾄ
	If Cstr(apstrCreateDate) = "" Then
		apstrCreateDate = cfSetDatetime()
	End If

	'店舗選択無しﾌﾗｸﾞの設定
	apblnFlgTenpoNoSelect = False
	If InStr(apstrSelTenpoIdx , 0) > 0 Then
		apblnFlgTenpoNoSelect = True
	End If

	'総合計出力ﾌﾗｸﾞ
	apblnFlgOutputSum = False
	If Cstr(apintSyuturyoku) = "1" Or Cstr(apintSyuturyoku) = "2" Then
		'表示内容で「総合計」「店舗明細+総合計」を選択した場合
		apblnFlgOutputSum = True
	End If

	'----------------------------------------------
	'　DB接続
	'----------------------------------------------
	Call cfConnectDatabase

	'----------------------------------------------
	'　明細からの遷移
	'----------------------------------------------
	Select Case Cstr(apstrPhase)

	'*** ﾍﾟｰｼﾞ遷移時 ***
	Case P_CON_PHASE_CHANGEPAGE

		If apintOutputType = P_CON_OUTPUTTYPE_PTN1 Or apintOutputType = P_CON_OUTPUTTYPE_BOTH Then
			If afGetMeisaiDataTokei() = False Then
				Call asMakeErrorHtml()
				Exit Sub
			End If
		End If
		
		If apintOutputType = P_CON_OUTPUTTYPE_PTN2 Or apintOutputType = P_CON_OUTPUTTYPE_BOTH Then
			If afGetMeisaiDataTokeiHeikin() = False Then
				Call asMakeErrorHtml()
				Exit Sub
			End If
		End If

		'明細HTML生成
		Call asCreateHtml_Meisai()
		Exit Sub

	'*** 出力ﾎﾞﾀﾝ押下時 ***
	Case P_CON_PHASE_PDFALL , P_CON_PHASE_PDFSELECT
		If afOpenReportTokei() = False Then
			Call asMakeErrorHtml()
			Exit Sub
		End If
		Exit Sub
    End Select

	'操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, apstrCreateDate)
	End If

	If Cstr(Trim(apstrSelTenpoIdx)) <> "0" Then
		'対象店舗CDを取得
		If afGetTenpoCd() = False Then
			Call asMakeErrorHtml()
			Exit Sub
		End If
	End If

	'----------------------------------------------
	'　処理対象企業、店舗の設定
	'----------------------------------------------
	If Not afSetOutputKigyoTenpo() Then
		Call asMakeErrorHtml()
		Exit Sub
	End If
	
	apblnFlgOutputTimeKbnDef = False
	apintOutputTimeKbnWk = ""
	
	apblnFlgJikantaiDef = False
	apstrJikantaiStrWk = ""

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
				Call asMakeErrorHtml()
				Exit Sub
			End If
		
			'対象期間取得
			Call asGetHiduke()
			
			'ワークデータ作成
			If afInsertWkDataToKei() = False Then
				Call asMakeErrorHtml()
				Exit Sub
			End If
			
		End If
		
	Next
	'△△△△ 企業毎ループここまで △△△△

	'複数企業の場合、総合計ﾌﾗｸﾞをTrueに
	apblnFlgOutputSumKigyo = False
	If Ubound(aparrKigyoLoopDataTbl) > 0 Then
		apblnFlgOutputSumKigyo = True
	End If

	'----------------------------------------------
	'　合計データ出力処理
	'----------------------------------------------
	'『検索』『ﾌﾟﾚﾋﾞｭｰ』押下時、総合計を作成
	'総合計出力ﾌﾗｸﾞがTrueの場合
	If apblnFlgOutputSum = True Then
		'総合計が出力可能か、判断する
		xSumCount = afJudgeGoukeiOutputTokei()		
		Select Case xSumCount
		Case SQL_NG
		'ｴﾗｰ
			Call asMakeErrorHtml()
			Exit Sub
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			'何もしない
		Case Else
			If xSumCount > 1 Then
				'出力内容が「総合計」の場合
				If Cstr(apintSyuturyoku) = "1" Then
					'対象期間が異なるため総合計出力不可
					apintErrCd = 11
					Call asMakeErrorHtml()
					Exit Sub
				End If
			End If
		End Select

		'出力内容が「総合計」の場合
		If Cstr(apintSyuturyoku) = "1" Then
			'出力区分が異なるため総合計出力不可
			If apblnFlgOutputTimeKbnDef = True Then
				apintErrCd = 15
				Call asMakeErrorHtml()
				Exit Sub
			End If
			'時間帯が異なるため総合計出力不可
			If apblnFlgJikantaiDef = True Then
				apintErrCd = 13
				Call asMakeErrorHtml()
				Exit Sub
			End If
		End If

		If xSumCount = 1 And apblnFlgJikantaiDef = False And apblnFlgOutputTimeKbnDef = False Then
			'総合計出力可能
			If afInsertWkDataSummaryTokei() = False Then
				Call asMakeErrorHtml()
				Exit Sub
			End If
		End If
	End If
	'----------------------------------------------
	'　画面表示 Or PDF出力処理
	'----------------------------------------------
	Select Case Cstr(apstrPhase)
	Case P_CON_PHASE_SEARCH
	'検索条件HTML作成
		
		'明細店舗ﾘｽﾄを取得
		If afGetMeisaiTenpoListTokei() = False Then
			Call asMakeErrorHtml()
			Exit Sub
		End If
		
		'条件HTML作成
	    Call asCreateHtml_Jouken()

	Case P_CON_PHASE_PREVIEW
	'ﾌﾟﾚﾋﾞｭｰ表示処理
		If afOpenReportTokei() = False Then
			Call asMakeErrorHtml()
			Exit Sub
	    End If
    End Select
	
End Sub
%>

<%
Function afGetTenpoCd()
'************************************************************************
'*  関数名　　　: Function afGetTenpoCd()
'*  機能概要　　: 店舗CDを取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　    : Rev 13.3.6 新規作成 by 福岡
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xTenpoIdx
Dim xIdx
Dim xKigyoCd

	afGetTenpoCd = False

	xTenpoIdx = Replace(apstrSelTenpoIdx,"0,","")
	xKigyoCd  = aplngSelKigyoCd
	If Cstr(Session("PROCID")) = P_CON_SVR Then
		'SVRの時は企業CD=0で店舗CDを取得
		xKigyoCd = 0
	End If
	
	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "      ,店舗CD"
	xSql = xSql & "  FROM (" & cfGetSelectedTenpoSubQuery(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", xKigyoCd, xTenpoIdx)
	xSql = xSql & "       ) WK_選択店舗"
	'店舗CDﾃﾞｰﾀ取得
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetTenpoCd(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 99
			Exit Function
		Case SQL_SUCCESS
	End Select

	For xIdx = 0 To Ubound(xData,2)
		If Cstr(apintFcMode) = 0 Then
		'【本部・店舗】
			'店舗CDのみ
			If xIdx = 0 Then
				apstrSelTenpoCd = xData(1,xIdx)
			Else
				apstrSelTenpoCd = apstrSelTenpoCd & "," & xData(1,xIdx)
			End If
		Else
		'【ｼﾞｰ・ｻﾞｰ・SVR】
			'企業CD + 店舗CD
			If xIdx = 0 Then
				apstrSelTenpoCd = cfZeroFmt(Clng(xData(0,xIdx)),8) & cfZeroFmt(Clng(xData(1,xIdx)),4)
			Else
				apstrSelTenpoCd = apstrSelTenpoCd & "," & cfZeroFmt(Clng(xData(0,xIdx)),8) & cfZeroFmt(Clng(xData(1,xIdx)),4)
			End If
		End If
	Next

	afGetTenpoCd = True

End Function
%>

<%
Function afSetOutputKigyoTenpo()
'************************************************************************
'*  関数名　　　: Function afSetOutputKigyoTenpo()
'*  機能概要　　: 出力対象企業/店舗の設定
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　    : Rev 13.3.6 新規作成 by 福岡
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
	apblnFlgTenpoMultiSelect = False
	
	'前画面入力値を取得
	xstrReqSelKigyoCSV = Replace(CStr(aplngSelKigyoCd), " ", "")
	xstrReqSelTenpoCSV = Replace(CStr(apstrSelTenpoCd), " ", "")

	'店舗選択無しの場合、全店舗分のCSV文字列を取得する
	If apblnFlgTenpoNoSelect = True Then
		If Not cfGetTenpoCSV(aplngLogonKigyoCd, apstrLogonUserId, 0, apintFcMode, xstrReqSelTenpoCSV, True, True, "", False) Then
			Call csOutputLogTxt(err.number, "afSetOutputKigyoTenpo(crw.asp):店舗CSV取得ｴﾗｰ", "Error", SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		End If
	Else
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
	Select Case Cstr(Session("PROCID"))
		Case P_CON_HONBU
			'★通常機能
			xSql = xSql & "  AND M_企業.企業CD = " & xstrReqSelKigyoCSV
			xSql = xSql & "  AND M_店舗.店舗CD IN (" & xstrReqSelTenpoCSV & ")"
		Case P_CON_SVR
			'★SVR機能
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
			apintErrCd = 99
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
Function afGetKigyoMData()
'************************************************************************
'*  関数名　　　: Function afGetKigyoMData()
'*  機能概要　　: 企業マスタデータ取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　    : Rev 13.3.6 新規作成 by 福岡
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
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			apintErrCd = 1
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
Sub asGetHiduke()
'************************************************************************
'*  関数名　　　: Sub asGetHiduke()
'*  機能概要　　: 対象日付・累積日付ｹﾞｯﾄ
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　    : Rev 13.3.6 新規作成 by 福岡
'************************************************************************
Dim xstrHikaku		'累計対象日FROM
Dim xstrDateF
Dim xstrDateT
	
	xstrHikaku = apintYear & "/" & apintMonth
	Call csGetGetudoDate(xstrHikaku,apstrKessanD,apintGetudoFlg,xstrDateF,xstrDateT)
		
	'対象日FROM
	apstrDateF = Left(xstrDateF,4) & "/" & Mid(xstrDateF,6,2) & "/" & Right("00" & xstrDateF,2)
	'対象日TO
	apstrDateT = Left(xstrDateT,4) & "/" & Mid(xstrDateT,6,2) & "/" & Right("00" & xstrDateT,2)

End Sub
%>

<%
Function afInsertWkDataTokei()
'************************************************************************
'*  関数名　　　: Function afInsertWkDataTokei()
'*  機能概要　　: WKデータ作成
'*  引数　　　　: なし
'*  戻り値　　　: True : 成功 / False : 失敗
'*  備考　　　　: 
'*  更新履歴　  : Rev 13.3.6  新規作成 by 福岡
'*        　    : Rev 13.7.25 皿数の取得先テーブル変更 by 土井
'************************************************************************
Dim xSql
Dim xIdx
Dim xJdx
Dim xKdx
Dim xstrJoinSql
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoDisp_R
Dim xstrItemTenpoNM
Dim xlngJskTenpoCnt
Dim xarrJskTenpoTbl()
Dim xJissekiKigyoCd

Dim xOutputTimeKbn
Dim xOutputTimeKbnKigyo
Dim xOutputTimeKbnGyotai

Dim xOorS

Dim xJikantai
Dim xJikantaiKigyo()
Dim xJikantaiGyotai()

Dim xJikantaiJun(2)
Dim xJikantaiKaisi(2)
Dim xJikantaiSyuryo(2)
Dim xJikantaiAndOr(2)
Dim xJikantaiMei(2)
Dim xJikantaiMeiHan(2)
Dim xJikantaiStr
Dim objBASP
	
	afInsertWkDataTokei = False

On Error Resume Next
		
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(aplngLogonKigyoCd, apstrTenpoCd, apstrKigyoKbn, "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'ｴﾗｰ
		apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertWkDataTokei(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
		Exit Function
	End If

	'----------------------------------------------
	'　売上基本M情報(企業毎)の取得
	'----------------------------------------------
	If afGetUKihon(apstrLoopKigyoCd, "", xOutputTimeKbnKigyo) = False Then
		afInsertWkDataTokei = True
		Exit Function
	End If

	'----------------------------------------------
	'　時間帯情報(企業毎)の取得
	'----------------------------------------------
	'M_時間帯を取得
	If afGetJIkantai(apstrLoopKigyoCd, "", xJikantaiKigyo) = False Then
		Redim xJikantaiKigyo(5, 2)
	End If
	
	'----------------------------------------------
	'　対象期間に実績/予算データを持つ店舗CDを取得
	'　　※ 同時に帳票表示名称も取得
	'----------------------------------------------
	'----------------------------------------------
	'　※取得するﾃｰﾌﾞﾙ名は以下の関数を使用する(A_○○かBK_○○か)
	'----------------------------------------------
	'※cfGetJissekiDataSubQuery()
	'	引数1  : テーブル名
	'	引数2  : 取得開始日(YYYY/MM/DD or YYYY/MM or YYYY)
	'	引数3  : 取得終了日(YYYY/MM/DD or YYYY/MM or YYYY)
	'	引数4  : FCﾓｰﾄﾞ(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR本部)
	'	引数5  : ﾛｸﾞｵﾝ企業CD
	'	引数6  : ﾛｸﾞｵﾝﾕｰｻﾞID
	'	引数7  : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て
	'	引数8  : 選択企業CD
	'	引数9  : 選択店舗indexのCSV
	'	引数10 : SQLのWHERE文(企業店舗以外で絞込みを行いたい場合ここに記載)
	'	引数11 : DBアクセスフラグ
	'※引数8の選択企業CDは、選択企業CDをセットする
	xJissekiKigyoCd = Replace(CStr(aplngSelKigyoCd), " ", "")
	If Cstr(Session("PROCID")) = P_CON_SVR Then
		'SVR時は0をセットする
		xJissekiKigyoCd = 0
	End If

	xSql = ""
	xSql = xSql & "SELECT WK_TBL.企業CD"
	xSql = xSql & "     , WK_TBL.店舗CD"
	xSql = xSql & "     , " & xstrItemTenpoNM     & " AS 店舗名称"
	xSql = xSql & "     , " & xstrItemKigyoCD_L   & " AS 企業CDL"
	xSql = xSql & "     , " & xstrItemKigyoNM_L   & " AS 企業名称L"
	xSql = xSql & "     , " & xstrItemKigyoDisp_R & " AS 企業名称R"
	xSql = xSql & "  FROM (SELECT DISTINCT"
	xSql = xSql & "               A_日別時間売上F.企業CD"
	xSql = xSql & "             , A_日別時間売上F.店舗CD"
	'実績ﾃｰﾌﾞﾙ取得
	xSql = xSql & "          FROM " & cfGetJissekiDataSubQuery("A_日別時間売上F",apstrDateF,apstrDateT, _
	                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
	                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
	xSql = xSql & "         WHERE A_日別時間売上F.企業CD =   " & apstrLoopKigyoCd
	xSql = xSql & "           AND A_日別時間売上F.店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
	xSql = xSql & "           AND A_日別時間売上F.売上日 >= '" & apstrDateF & "'"
	xSql = xSql & "           AND A_日別時間売上F.売上日 <= '" & apstrDateT & "'"
	xSql = xSql & "       ) WK_TBL"
	xSql = xSql & xstrJoinSql
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xlngJskTenpoCnt, xarrJskTenpoTbl, False)
	Case SQL_NG
	'ｴﾗｰ
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		Exit Function
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'実績データ無し
		afInsertWkDataTokei = True
		Exit Function
	End Select
	
	'実績を持つ店舗分、日付データを作成
	For xJdx = 0 To UBound(xarrJskTenpoTbl, 2)
	
		'----------------------------------------------
		'　売上基本情報(業態毎)の取得
		'----------------------------------------------
		'M_売上業態基本が存在しない場合
		If afGetUKihon(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), xOutputTimeKbnGyotai) = False Then
			'M_売上基本の出力区分をセット
			xOutputTimeKbn = xOutputTimeKbnKigyo
		'M_売上業態基本が存在する場合
		Else
			'M_売上業態基本の出力区分をセット
			xOutputTimeKbn = xOutputTimeKbnGyotai
		End If
		If apintOutputTimeKbnWk <> "" Then
			'出力区分が異なっている場合
			If CInt(apintOutputTimeKbnWk) <> CInt(xOutputTimeKbn) Then
				'相違ありと判断
				apblnFlgOutputTimeKbnDef = True
			End If
		End If
		apintOutputTimeKbnWk = xOutputTimeKbn

		'----------------------------------------------
		'　出力時間区分を設定
		'----------------------------------------------
		If CInt(xOutputTimeKbn) = 0 Then
			xOorS = "S"
		Else
			xOorS = "O"
		End If
		'----------------------------------------------
		'　時間帯情報(業態毎)の取得
		'----------------------------------------------
		'M_時間帯が設定済みの場合
		If xJikantaiKigyo(0, 0) <> "" Then
			'M_時間帯業態が存在しない場合
			If afGetJIkantai(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), xJikantaiGyotai) = False Then
				'M_時間帯の時間帯情報をセット
				xJikantai = xJikantaiKigyo
			'M_時間帯業態が存在する場合
			Else
				'M_時間帯業態の時間帯情報をセット
				xJikantai = xJikantaiGyotai
			End If
		Else
			xJikantai = xJikantaiKigyo
		End If

		'----------------------------------------------
		'　時間帯情報を設定
		'----------------------------------------------
		Set objBASP = Server.CreateObject("BASP21")

		xJikantaiStr = ""
	
		For xIdx = 0 To Ubound(xJikantai, 2)
			xJikantaiJun(xIdx)		= xJikantai(0, xIdx)
			If xJikantaiJun(xIdx) <> "" Then
				xJikantaiKaisi(xIdx)	= Right("0" + CStr(xJikantai(1, xIdx)), 2) & Right("0" + CStr(xJikantai(2, xIdx)), 2)
				xJikantaiSyuryo(xIdx)	= Right("0" + CStr(xJikantai(3, xIdx)), 2) & Right("0" + CStr(xJikantai(4, xIdx)), 2)
				'開始＜終了の場合
				If CInt(xJikantai(1, xIdx)) < CInt(xJikantai(3, xIdx)) Then
					xJikantaiAndOr(xIdx) = "AND"
				'開始＞終了の場合
				Else
					xJikantaiAndOr(xIdx) = "OR"
				End If
				xJikantaiMei(xIdx)		= xJikantai(5, xIdx)
				xJikantaiMeiHan(xIdx)	= objBASP.StrConv((xJikantai(5, xIdx)), 8)

				' 時間帯1～3の名称とFrom～To情報をセット
				xJikantaiStr = xJikantaiStr & xJikantaiMei(xIdx) & xJikantaiKaisi(xIdx) & xJikantaiSyuryo(xIdx)
			End If
		Next

		If apstrJikantaiStrWk <> "" Then
			'時間帯1～3の名称とFrom～Toが異なっている場合
			If apstrJikantaiStrWk <> xJikantaiStr Then
				'相違ありと判断
				apblnFlgJikantaiDef = True
			End If
		End If
		apstrJikantaiStrWk = xJikantaiStr

		'----------------------------------------------
		'　日付データを作成する
		'----------------------------------------------
		'SQL作成
		xSql = ""
		xSql = xSql & "INSERT INTO SVA_売上統計INOUT"
		xSql = xSql & "(      SESSIONID"
		xSql = xSql & "     , 作成日時" 
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , 店舗CD"
		xSql = xSql & "     , 店舗名称"
		xSql = xSql & "     , 企業CDL"
		xSql = xSql & "     , 企業名称L"
		xSql = xSql & "     , 企業名称R"
		xSql = xSql & "     , 日"
		xSql = xSql & "     , 曜"
		xSql = xSql & "     , 時間帯1名称"
		xSql = xSql & "     , 時間帯1名称_半角"
		xSql = xSql & "     , 時間帯1IN_皿数"
		xSql = xSql & "     , 時間帯1IN_客数"
		xSql = xSql & "     , 時間帯1IN_金額"
		xSql = xSql & "     , 時間帯1OUT_皿数"
		xSql = xSql & "     , 時間帯1OUT_客数"
		xSql = xSql & "     , 時間帯1OUT_金額"
		xSql = xSql & "     , 時間帯2名称"
		xSql = xSql & "     , 時間帯2名称_半角"
		xSql = xSql & "     , 時間帯2IN_皿数"
		xSql = xSql & "     , 時間帯2IN_客数"
		xSql = xSql & "     , 時間帯2IN_金額"
		xSql = xSql & "     , 時間帯2OUT_皿数"
		xSql = xSql & "     , 時間帯2OUT_客数"
		xSql = xSql & "     , 時間帯2OUT_金額"
		xSql = xSql & "     , 時間帯3名称"
		xSql = xSql & "     , 時間帯3名称_半角"
		xSql = xSql & "     , 時間帯3IN_皿数"
		xSql = xSql & "     , 時間帯3IN_客数"
		xSql = xSql & "     , 時間帯3IN_金額"
		xSql = xSql & "     , 時間帯3OUT_皿数"
		xSql = xSql & "     , 時間帯3OUT_客数"
		xSql = xSql & "     , 時間帯3OUT_金額"
		xSql = xSql & "     , 合計_皿数"
		xSql = xSql & "     , 合計_客数"
		xSql = xSql & "     , 合計_金額"
		xSql = xSql & "     , IN合計_皿数"
		xSql = xSql & "     , IN合計_客数"
		xSql = xSql & "     , IN合計_金額"
		xSql = xSql & "     , OUT合計_皿数"
		xSql = xSql & "     , OUT合計_客数"
		xSql = xSql & "     , OUT合計_金額"
		xSql = xSql & "     , 対象日"
		xSql = xSql & ")"
		xSql = xSql & "SELECT '" & Session.SessionID & "'"			'SESSIONID
		xSql = xSql &  "    , '" & apstrCreateDate & "'"			'作成日時
		xSql = xSql & "     ,  " & xarrJskTenpoTbl(0, xJdx)			'企業CD
		xSql = xSql & "     ,  " & xarrJskTenpoTbl(1, xJdx)			'店舗CD
		xSql = xSql & "     , '" & xarrJskTenpoTbl(2, xJdx) & "'"	'店舗名称
		If (xarrJskTenpoTbl(3, xJdx) <> "") Then
			xSql = xSql & " ,  " & xarrJskTenpoTbl(3, xJdx)			'企業CDL
			xSql = xSql & " , '" & xarrJskTenpoTbl(4, xJdx) & "'"	'企業名称L
		Else
			xSql = xSql & " , NULL"
			xSql = xSql & " , NULL"
		End If
		If (xarrJskTenpoTbl(5, xJdx) <> "") Then
			xSql = xSql & " , '" & xarrJskTenpoTbl(5, xJdx) & "'"	'企業名称R
		Else
			xSql = xSql & " , NULL"
		End If
		xSql = xSql & "     , 年月日"								'日
		xSql = xSql & "     , LEFT(DATENAME(weekday, 年月日) ,1) "	'曜
		If (xJikantaiJun(0) <> "") Then
			xSql = xSql & " , '" & xJikantaiMei(0) & "'"			'時間帯1名称
			xSql = xSql & " , '" & xJikantaiMeiHan(0) & "'"			'時間帯1名称_半角
			xSql = xSql & " , ("									'時間帯1IN_皿数
			xSql = xSql & "   SELECT ISNULL(SUM(" & xOorS & "数量), 0)"
'			xSql = xSql & "     FROM A_日別INOUT時間別ﾒﾆｭｰF WITH(NOLOCK)"
			xSql = xSql & "     FROM " & afGetSqlFrom(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), "A_日別INOUT時間別ﾒﾆｭｰF")
			xSql = xSql & "    WHERE 企業CD = " & xarrJskTenpoTbl(0, xJdx)
			xSql = xSql & "      AND 店舗CD = " & xarrJskTenpoTbl(1, xJdx)
			xSql = xSql & "      AND 売上日 = 年月日"
			xSql = xSql & "      AND INOUT区分 = 1"
			xSql = xSql &  "     AND (RIGHT('0' + CAST(売上時 AS varchar),2) + RIGHT('0' + CAST(売上分 AS varchar),2) >= '" & xJikantaiKaisi(0) & "' "
			xSql = xSql & xJikantaiAndOr(0)
			xSql = xSql & "           RIGHT('0' + CAST(売上時 AS varchar),2) + RIGHT('0' + CAST(売上分 AS varchar),2) < '" & xJikantaiSyuryo(0) & "')"
			xSql = xSql & "   )"
			xSql = xSql & " , ("									'時間帯1IN_客数
			xSql = xSql & "   SELECT ISNULL(SUM(" & xOorS & "客数), 0)"
'			xSql = xSql & "     FROM A_日別INOUT時間売上F WITH(NOLOCK)"
			xSql = xSql & "     FROM " & afGetSqlFrom(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), "A_日別INOUT時間売上F")
			xSql = xSql & "    WHERE 企業CD = " & xarrJskTenpoTbl(0, xJdx)
			xSql = xSql & "      AND 店舗CD = " & xarrJskTenpoTbl(1, xJdx)
			xSql = xSql & "      AND 売上日 = 年月日"
			xSql = xSql & "      AND INOUT区分 = 1"
			xSql = xSql &  "     AND (RIGHT('0' + CAST(時間 AS varchar),2) + RIGHT('0' + CAST(分 AS varchar),2) >= '" & xJikantaiKaisi(0) & "' "
			xSql = xSql & xJikantaiAndOr(0)
			xSql = xSql & "           RIGHT('0' + CAST(時間 AS varchar),2) + RIGHT('0' + CAST(分 AS varchar),2) < '" & xJikantaiSyuryo(0) & "')"
			xSql = xSql & "   )"
			xSql = xSql & " , ("									'時間帯1IN_金額
			xSql = xSql & "   SELECT ISNULL(SUM(" & xOorS & "金額), 0)"
'			xSql = xSql & "     FROM A_日別INOUT時間売上F WITH(NOLOCK)"
			xSql = xSql & "     FROM " & afGetSqlFrom(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), "A_日別INOUT時間売上F")
			xSql = xSql & "    WHERE 企業CD = " & xarrJskTenpoTbl(0, xJdx)
			xSql = xSql & "      AND 店舗CD = " & xarrJskTenpoTbl(1, xJdx)
			xSql = xSql & "      AND 売上日 = 年月日"
			xSql = xSql & "      AND INOUT区分 = 1"
			xSql = xSql &  "     AND (RIGHT('0' + CAST(時間 AS varchar),2) + RIGHT('0' + CAST(分 AS varchar),2) >= '" & xJikantaiKaisi(0) & "' "
			xSql = xSql & xJikantaiAndOr(0)
			xSql = xSql & "           RIGHT('0' + CAST(時間 AS varchar),2) + RIGHT('0' + CAST(分 AS varchar),2) < '" & xJikantaiSyuryo(0) & "')"
			xSql = xSql & "   )"
			xSql = xSql & " , ("									'時間帯1OUT_皿数
			xSql = xSql & "   SELECT ISNULL(SUM(" & xOorS & "数量), 0)"
'			xSql = xSql & "     FROM A_日別INOUT時間別ﾒﾆｭｰF WITH(NOLOCK)"
			xSql = xSql & "     FROM " & afGetSqlFrom(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), "A_日別INOUT時間別ﾒﾆｭｰF")
			xSql = xSql & "    WHERE 企業CD = " & xarrJskTenpoTbl(0, xJdx)
			xSql = xSql & "      AND 店舗CD = " & xarrJskTenpoTbl(1, xJdx)
			xSql = xSql & "      AND 売上日 = 年月日"
			xSql = xSql & "      AND INOUT区分 = 2"
			xSql = xSql &  "     AND (RIGHT('0' + CAST(売上時 AS varchar),2) + RIGHT('0' + CAST(売上分 AS varchar),2) >= '" & xJikantaiKaisi(0) & "' "
			xSql = xSql & xJikantaiAndOr(0)
			xSql = xSql & "           RIGHT('0' + CAST(売上時 AS varchar),2) + RIGHT('0' + CAST(売上分 AS varchar),2) < '" & xJikantaiSyuryo(0) & "')"
			xSql = xSql & "   )"
			xSql = xSql & " , ("									'時間帯1OUT_客数
			xSql = xSql & "   SELECT ISNULL(SUM(" & xOorS & "客数), 0)"
'			xSql = xSql & "     FROM A_日別INOUT時間売上F WITH(NOLOCK)"
			xSql = xSql & "     FROM " & afGetSqlFrom(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), "A_日別INOUT時間売上F")
			xSql = xSql & "    WHERE 企業CD = " & xarrJskTenpoTbl(0, xJdx)
			xSql = xSql & "      AND 店舗CD = " & xarrJskTenpoTbl(1, xJdx)
			xSql = xSql & "      AND 売上日 = 年月日"
			xSql = xSql & "      AND INOUT区分 = 2"
			xSql = xSql &  "     AND (RIGHT('0' + CAST(時間 AS varchar),2) + RIGHT('0' + CAST(分 AS varchar),2) >= '" & xJikantaiKaisi(0) & "' "
			xSql = xSql & xJikantaiAndOr(0)
			xSql = xSql & "           RIGHT('0' + CAST(時間 AS varchar),2) + RIGHT('0' + CAST(分 AS varchar),2) < '" & xJikantaiSyuryo(0) & "')"
			xSql = xSql & "   )"
			xSql = xSql & " , ("									'時間帯1OUT_金額
			xSql = xSql & "   SELECT ISNULL(SUM(" & xOorS & "金額), 0)"
'			xSql = xSql & "     FROM A_日別INOUT時間売上F WITH(NOLOCK)"
			xSql = xSql & "     FROM " & afGetSqlFrom(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), "A_日別INOUT時間売上F")
			xSql = xSql & "    WHERE 企業CD = " & xarrJskTenpoTbl(0, xJdx)
			xSql = xSql & "      AND 店舗CD = " & xarrJskTenpoTbl(1, xJdx)
			xSql = xSql & "      AND 売上日 = 年月日"
			xSql = xSql & "      AND INOUT区分 = 2"
			xSql = xSql &  "     AND (RIGHT('0' + CAST(時間 AS varchar),2) + RIGHT('0' + CAST(分 AS varchar),2) >= '" & xJikantaiKaisi(0) & "' "
			xSql = xSql & xJikantaiAndOr(0)
			xSql = xSql & "           RIGHT('0' + CAST(時間 AS varchar),2) + RIGHT('0' + CAST(分 AS varchar),2) < '" & xJikantaiSyuryo(0) & "')"
			xSql = xSql & "   )"
		Else
			xSql = xSql & " , NULL, NULL"
			xSql = xSql & " , 0, 0, 0, 0, 0, 0"
		End If
		If (xJikantaiJun(1) <> "") Then
			xSql = xSql & " , '" & xJikantaiMei(1) & "'"			'時間帯2名称
			xSql = xSql & " , '" & xJikantaiMeiHan(1) & "'"			'時間帯2名称_半角
			xSql = xSql & " , ("									'時間帯2IN_皿数
			xSql = xSql & "   SELECT ISNULL(SUM(" & xOorS & "数量), 0)"
'			xSql = xSql & "     FROM A_日別INOUT時間別ﾒﾆｭｰF WITH(NOLOCK)"
			xSql = xSql & "     FROM " & afGetSqlFrom(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), "A_日別INOUT時間別ﾒﾆｭｰF")
			xSql = xSql & "    WHERE 企業CD = " & xarrJskTenpoTbl(0, xJdx)
			xSql = xSql & "      AND 店舗CD = " & xarrJskTenpoTbl(1, xJdx)
			xSql = xSql & "      AND 売上日 = 年月日"
			xSql = xSql & "      AND INOUT区分 = 1"
			xSql = xSql &  "     AND (RIGHT('0' + CAST(売上時 AS varchar),2) + RIGHT('0' + CAST(売上分 AS varchar),2) >= '" & xJikantaiKaisi(1) & "' "
			xSql = xSql & xJikantaiAndOr(1)
			xSql = xSql & "           RIGHT('0' + CAST(売上時 AS varchar),2) + RIGHT('0' + CAST(売上分 AS varchar),2) < '" & xJikantaiSyuryo(1) & "')"
			xSql = xSql & "   )"
			xSql = xSql & " , ("									'時間帯2IN_客数
			xSql = xSql & "   SELECT ISNULL(SUM(" & xOorS & "客数), 0)"
'			xSql = xSql & "     FROM A_日別INOUT時間売上F WITH(NOLOCK)"
			xSql = xSql & "     FROM " & afGetSqlFrom(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), "A_日別INOUT時間売上F")
			xSql = xSql & "    WHERE 企業CD = " & xarrJskTenpoTbl(0, xJdx)
			xSql = xSql & "      AND 店舗CD = " & xarrJskTenpoTbl(1, xJdx)
			xSql = xSql & "      AND 売上日 = 年月日"
			xSql = xSql & "      AND INOUT区分 = 1"
			xSql = xSql &  "     AND (RIGHT('0' + CAST(時間 AS varchar),2) + RIGHT('0' + CAST(分 AS varchar),2) >= '" & xJikantaiKaisi(1) & "' "
			xSql = xSql & xJikantaiAndOr(1)
			xSql = xSql & "           RIGHT('0' + CAST(時間 AS varchar),2) + RIGHT('0' + CAST(分 AS varchar),2) < '" & xJikantaiSyuryo(1) & "')"
			xSql = xSql & "   )"
			xSql = xSql & " , ("									'時間帯2IN_金額
			xSql = xSql & "   SELECT ISNULL(SUM(" & xOorS & "金額), 0)"
'			xSql = xSql & "     FROM A_日別INOUT時間売上F WITH(NOLOCK)"
			xSql = xSql & "     FROM " & afGetSqlFrom(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), "A_日別INOUT時間売上F")
			xSql = xSql & "    WHERE 企業CD = " & xarrJskTenpoTbl(0, xJdx)
			xSql = xSql & "      AND 店舗CD = " & xarrJskTenpoTbl(1, xJdx)
			xSql = xSql & "      AND 売上日 = 年月日"
			xSql = xSql & "      AND INOUT区分 = 1"
			xSql = xSql &  "     AND (RIGHT('0' + CAST(時間 AS varchar),2) + RIGHT('0' + CAST(分 AS varchar),2) >= '" & xJikantaiKaisi(1) & "' "
			xSql = xSql & xJikantaiAndOr(1)
			xSql = xSql & "           RIGHT('0' + CAST(時間 AS varchar),2) + RIGHT('0' + CAST(分 AS varchar),2) < '" & xJikantaiSyuryo(1) & "')"
			xSql = xSql & "   )"
			xSql = xSql & " , ("									'時間帯2OUT_皿数
			xSql = xSql & "   SELECT ISNULL(SUM(" & xOorS & "数量), 0)"
'			xSql = xSql & "     FROM A_日別INOUT時間別ﾒﾆｭｰF WITH(NOLOCK)"
			xSql = xSql & "     FROM " & afGetSqlFrom(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), "A_日別INOUT時間別ﾒﾆｭｰF")
			xSql = xSql & "    WHERE 企業CD = " & xarrJskTenpoTbl(0, xJdx)
			xSql = xSql & "      AND 店舗CD = " & xarrJskTenpoTbl(1, xJdx)
			xSql = xSql & "      AND 売上日 = 年月日"
			xSql = xSql & "      AND INOUT区分 = 2"
			xSql = xSql &  "     AND (RIGHT('0' + CAST(売上時 AS varchar),2) + RIGHT('0' + CAST(売上分 AS varchar),2) >= '" & xJikantaiKaisi(1) & "' "
			xSql = xSql & xJikantaiAndOr(1)
			xSql = xSql & "           RIGHT('0' + CAST(売上時 AS varchar),2) + RIGHT('0' + CAST(売上分 AS varchar),2) < '" & xJikantaiSyuryo(1) & "')"
			xSql = xSql & "   )"
			xSql = xSql & " , ("									'時間帯2OUT_客数
			xSql = xSql & "   SELECT ISNULL(SUM(" & xOorS & "客数), 0)"
'			xSql = xSql & "     FROM A_日別INOUT時間売上F WITH(NOLOCK)"
			xSql = xSql & "     FROM " & afGetSqlFrom(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), "A_日別INOUT時間売上F")
			xSql = xSql & "    WHERE 企業CD = " & xarrJskTenpoTbl(0, xJdx)
			xSql = xSql & "      AND 店舗CD = " & xarrJskTenpoTbl(1, xJdx)
			xSql = xSql & "      AND 売上日 = 年月日"
			xSql = xSql & "      AND INOUT区分 = 2"
			xSql = xSql &  "     AND (RIGHT('0' + CAST(時間 AS varchar),2) + RIGHT('0' + CAST(分 AS varchar),2) >= '" & xJikantaiKaisi(1) & "' "
			xSql = xSql & xJikantaiAndOr(1)
			xSql = xSql & "           RIGHT('0' + CAST(時間 AS varchar),2) + RIGHT('0' + CAST(分 AS varchar),2) < '" & xJikantaiSyuryo(1) & "')"
			xSql = xSql & "   )"
			xSql = xSql & " , ("									'時間帯2OUT_金額
			xSql = xSql & "   SELECT ISNULL(SUM(" & xOorS & "金額), 0)"
'			xSql = xSql & "     FROM A_日別INOUT時間売上F WITH(NOLOCK)"
			xSql = xSql & "     FROM " & afGetSqlFrom(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), "A_日別INOUT時間売上F")
			xSql = xSql & "    WHERE 企業CD = " & xarrJskTenpoTbl(0, xJdx)
			xSql = xSql & "      AND 店舗CD = " & xarrJskTenpoTbl(1, xJdx)
			xSql = xSql & "      AND 売上日 = 年月日"
			xSql = xSql & "      AND INOUT区分 = 2"
			xSql = xSql &  "     AND (RIGHT('0' + CAST(時間 AS varchar),2) + RIGHT('0' + CAST(分 AS varchar),2) >= '" & xJikantaiKaisi(1) & "' "
			xSql = xSql & xJikantaiAndOr(1)
			xSql = xSql & "           RIGHT('0' + CAST(時間 AS varchar),2) + RIGHT('0' + CAST(分 AS varchar),2) < '" & xJikantaiSyuryo(1) & "')"
			xSql = xSql & "   )"
		Else
			xSql = xSql & " , NULL, NULL"
			xSql = xSql & " , 0, 0, 0, 0, 0, 0"
		End If
		If (xJikantaiJun(2) <> "") Then
			xSql = xSql & " , '" & xJikantaiMei(2) & "'"			'時間帯3名称
			xSql = xSql & " , '" & xJikantaiMeiHan(2) & "'"			'時間帯3名称_半角
			xSql = xSql & " , ("									'時間帯3IN_皿数
			xSql = xSql & "   SELECT ISNULL(SUM(" & xOorS & "数量), 0)"
'			xSql = xSql & "     FROM A_日別INOUT時間別ﾒﾆｭｰF WITH(NOLOCK)"
			xSql = xSql & "     FROM " & afGetSqlFrom(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), "A_日別INOUT時間別ﾒﾆｭｰF")
			xSql = xSql & "    WHERE 企業CD = " & xarrJskTenpoTbl(0, xJdx)
			xSql = xSql & "      AND 店舗CD = " & xarrJskTenpoTbl(1, xJdx)
			xSql = xSql & "      AND 売上日 = 年月日"
			xSql = xSql & "      AND INOUT区分 = 1"
			xSql = xSql &  "     AND (RIGHT('0' + CAST(売上時 AS varchar),2) + RIGHT('0' + CAST(売上分 AS varchar),2) >= '" & xJikantaiKaisi(2) & "' "
			xSql = xSql & xJikantaiAndOr(2)
			xSql = xSql & "           RIGHT('0' + CAST(売上時 AS varchar),2) + RIGHT('0' + CAST(売上分 AS varchar),2) < '" & xJikantaiSyuryo(2) & "')"
			xSql = xSql & "   )"
			xSql = xSql & " , ("									'時間帯3IN_客数
			xSql = xSql & "   SELECT ISNULL(SUM(" & xOorS & "客数), 0)"
'			xSql = xSql & "     FROM A_日別INOUT時間売上F WITH(NOLOCK)"
			xSql = xSql & "     FROM " & afGetSqlFrom(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), "A_日別INOUT時間売上F")
			xSql = xSql & "    WHERE 企業CD = " & xarrJskTenpoTbl(0, xJdx)
			xSql = xSql & "      AND 店舗CD = " & xarrJskTenpoTbl(1, xJdx)
			xSql = xSql & "      AND 売上日 = 年月日"
			xSql = xSql & "      AND INOUT区分 = 1"
			xSql = xSql &  "     AND (RIGHT('0' + CAST(時間 AS varchar),2) + RIGHT('0' + CAST(分 AS varchar),2) >= '" & xJikantaiKaisi(2) & "' "
			xSql = xSql & xJikantaiAndOr(2)
			xSql = xSql & "           RIGHT('0' + CAST(時間 AS varchar),2) + RIGHT('0' + CAST(分 AS varchar),2) < '" & xJikantaiSyuryo(2) & "')"
			xSql = xSql & "   )"
			xSql = xSql & " , ("									'時間帯3IN_金額
			xSql = xSql & "   SELECT ISNULL(SUM(" & xOorS & "金額), 0)"
'			xSql = xSql & "     FROM A_日別INOUT時間売上F WITH(NOLOCK)"
			xSql = xSql & "     FROM " & afGetSqlFrom(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), "A_日別INOUT時間売上F")
			xSql = xSql & "    WHERE 企業CD = " & xarrJskTenpoTbl(0, xJdx)
			xSql = xSql & "      AND 店舗CD = " & xarrJskTenpoTbl(1, xJdx)
			xSql = xSql & "      AND 売上日 = 年月日"
			xSql = xSql & "      AND INOUT区分 = 1"
			xSql = xSql &  "     AND (RIGHT('0' + CAST(時間 AS varchar),2) + RIGHT('0' + CAST(分 AS varchar),2) >= '" & xJikantaiKaisi(2) & "' "
			xSql = xSql & xJikantaiAndOr(2)
			xSql = xSql & "           RIGHT('0' + CAST(時間 AS varchar),2) + RIGHT('0' + CAST(分 AS varchar),2) < '" & xJikantaiSyuryo(2) & "')"
			xSql = xSql & "   )"
			xSql = xSql & " , ("									'時間帯3OUT_皿数
			xSql = xSql & "   SELECT ISNULL(SUM(" & xOorS & "数量), 0)"
'			xSql = xSql & "     FROM A_日別INOUT時間別ﾒﾆｭｰF WITH(NOLOCK)"
			xSql = xSql & "     FROM " & afGetSqlFrom(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), "A_日別INOUT時間別ﾒﾆｭｰF")
			xSql = xSql & "    WHERE 企業CD = " & xarrJskTenpoTbl(0, xJdx)
			xSql = xSql & "      AND 店舗CD = " & xarrJskTenpoTbl(1, xJdx)
			xSql = xSql & "      AND 売上日 = 年月日"
			xSql = xSql & "      AND INOUT区分 = 2"
			xSql = xSql &  "     AND (RIGHT('0' + CAST(売上時 AS varchar),2) + RIGHT('0' + CAST(売上分 AS varchar),2) >= '" & xJikantaiKaisi(2) & "' "
			xSql = xSql & xJikantaiAndOr(2)
			xSql = xSql & "           RIGHT('0' + CAST(売上時 AS varchar),2) + RIGHT('0' + CAST(売上分 AS varchar),2) < '" & xJikantaiSyuryo(2) & "')"
			xSql = xSql & "   )"
			xSql = xSql & " , ("									'時間帯3OUT_客数
			xSql = xSql & "   SELECT ISNULL(SUM(" & xOorS & "客数), 0)"
'			xSql = xSql & "     FROM A_日別INOUT時間売上F WITH(NOLOCK)"
			xSql = xSql & "     FROM " & afGetSqlFrom(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), "A_日別INOUT時間売上F")
			xSql = xSql & "    WHERE 企業CD = " & xarrJskTenpoTbl(0, xJdx)
			xSql = xSql & "      AND 店舗CD = " & xarrJskTenpoTbl(1, xJdx)
			xSql = xSql & "      AND 売上日 = 年月日"
			xSql = xSql & "      AND INOUT区分 = 2"
			xSql = xSql &  "     AND (RIGHT('0' + CAST(時間 AS varchar),2) + RIGHT('0' + CAST(分 AS varchar),2) >= '" & xJikantaiKaisi(2) & "' "
			xSql = xSql & xJikantaiAndOr(2)
			xSql = xSql & "           RIGHT('0' + CAST(時間 AS varchar),2) + RIGHT('0' + CAST(分 AS varchar),2) < '" & xJikantaiSyuryo(2) & "')"
			xSql = xSql & "   )"
			xSql = xSql & " , ("									'時間帯3OUT_金額
			xSql = xSql & "   SELECT ISNULL(SUM(" & xOorS & "金額), 0)"
'			xSql = xSql & "     FROM A_日別INOUT時間売上F WITH(NOLOCK)"
			xSql = xSql & "     FROM " & afGetSqlFrom(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), "A_日別INOUT時間売上F")
			xSql = xSql & "    WHERE 企業CD = " & xarrJskTenpoTbl(0, xJdx)
			xSql = xSql & "      AND 店舗CD = " & xarrJskTenpoTbl(1, xJdx)
			xSql = xSql & "      AND 売上日 = 年月日"
			xSql = xSql & "      AND INOUT区分 = 2"
			xSql = xSql &  "     AND (RIGHT('0' + CAST(時間 AS varchar),2) + RIGHT('0' + CAST(分 AS varchar),2) >= '" & xJikantaiKaisi(2) & "' "
			xSql = xSql & xJikantaiAndOr(2)
			xSql = xSql & "           RIGHT('0' + CAST(時間 AS varchar),2) + RIGHT('0' + CAST(分 AS varchar),2) < '" & xJikantaiSyuryo(2) & "')"
			xSql = xSql & "   )"
		Else
			xSql = xSql & " , NULL, NULL"
			xSql = xSql & " , 0, 0, 0, 0, 0, 0"
		End If
		xSql = xSql & " , ("										'合計_皿数
		xSql = xSql & "   SELECT ISNULL(SUM(" & xOorS & "数量), 0)"
'		xSql = xSql & "     FROM A_日別時間別ﾒﾆｭｰF WITH(NOLOCK)"
		'Rev 13.7.25  皿数の取得先テーブル変更
		'xSql = xSql & "     FROM " & afGetSqlFrom(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), "A_日別時間別ﾒﾆｭｰF")
		xSql = xSql & "     FROM " & afGetSqlFrom(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), "A_日別INOUT時間別ﾒﾆｭｰF")
		xSql = xSql & "    WHERE 企業CD = " & xarrJskTenpoTbl(0, xJdx)
		xSql = xSql & "      AND 店舗CD = " & xarrJskTenpoTbl(1, xJdx)
		xSql = xSql & "      AND 売上日 = 年月日"
		xSql = xSql & "   )"
		xSql = xSql & " , ("										'合計_客数
		xSql = xSql & "   SELECT ISNULL(SUM(" & xOorS & "客数), 0)"
'		xSql = xSql & "     FROM A_日別時間売上F WITH(NOLOCK)"
		xSql = xSql & "     FROM " & afGetSqlFrom(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), "A_日別時間売上F")
		xSql = xSql & "    WHERE 企業CD = " & xarrJskTenpoTbl(0, xJdx)
		xSql = xSql & "      AND 店舗CD = " & xarrJskTenpoTbl(1, xJdx)
		xSql = xSql & "      AND 売上日 = 年月日"
		xSql = xSql & "   )"
		xSql = xSql & " , ("										'合計_金額
		xSql = xSql & "   SELECT ISNULL(SUM(" & xOorS & "金額), 0)"
'		xSql = xSql & "     FROM A_日別時間売上F WITH(NOLOCK)"
		xSql = xSql & "     FROM " & afGetSqlFrom(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), "A_日別時間売上F")
		xSql = xSql & "    WHERE 企業CD = " & xarrJskTenpoTbl(0, xJdx)
		xSql = xSql & "      AND 店舗CD = " & xarrJskTenpoTbl(1, xJdx)
		xSql = xSql & "      AND 売上日 = 年月日"
		xSql = xSql & "   )"
		xSql = xSql & " , ("										'IN合計_皿数
		xSql = xSql & "   SELECT ISNULL(SUM(" & xOorS & "数量), 0)"
'		xSql = xSql & "     FROM A_日別INOUT時間別ﾒﾆｭｰF WITH(NOLOCK)"
		xSql = xSql & "     FROM " & afGetSqlFrom(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), "A_日別INOUT時間別ﾒﾆｭｰF")
		xSql = xSql & "    WHERE 企業CD = " & xarrJskTenpoTbl(0, xJdx)
		xSql = xSql & "      AND 店舗CD = " & xarrJskTenpoTbl(1, xJdx)
		xSql = xSql & "      AND 売上日 = 年月日"
		xSql = xSql & "      AND INOUT区分 = 1"
		xSql = xSql & "   )"
		xSql = xSql & " , ("										'IN合計_客数
		xSql = xSql & "   SELECT ISNULL(SUM(" & xOorS & "客数), 0)"
'		xSql = xSql & "     FROM A_日別INOUT時間売上F WITH(NOLOCK)"
		xSql = xSql & "     FROM " & afGetSqlFrom(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), "A_日別INOUT時間売上F")
		xSql = xSql & "    WHERE 企業CD = " & xarrJskTenpoTbl(0, xJdx)
		xSql = xSql & "      AND 店舗CD = " & xarrJskTenpoTbl(1, xJdx)
		xSql = xSql & "      AND 売上日 = 年月日"
		xSql = xSql & "      AND INOUT区分 = 1"
		xSql = xSql & "   )"
		xSql = xSql & " , ("									'	IN合計_金額
		xSql = xSql & "   SELECT ISNULL(SUM(" & xOorS & "金額), 0)"
'		xSql = xSql & "     FROM A_日別INOUT時間売上F WITH(NOLOCK)"
		xSql = xSql & "     FROM " & afGetSqlFrom(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), "A_日別INOUT時間売上F")
		xSql = xSql & "    WHERE 企業CD = " & xarrJskTenpoTbl(0, xJdx)
		xSql = xSql & "      AND 店舗CD = " & xarrJskTenpoTbl(1, xJdx)
		xSql = xSql & "      AND 売上日 = 年月日"
		xSql = xSql & "      AND INOUT区分 = 1"
		xSql = xSql & "   )"
		xSql = xSql & " , ("										'OUT合計_皿数
		xSql = xSql & "   SELECT ISNULL(SUM(" & xOorS & "数量), 0)"
'		xSql = xSql & "     FROM A_日別INOUT時間別ﾒﾆｭｰF WITH(NOLOCK)"
		xSql = xSql & "     FROM " & afGetSqlFrom(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), "A_日別INOUT時間別ﾒﾆｭｰF")
		xSql = xSql & "    WHERE 企業CD = " & xarrJskTenpoTbl(0, xJdx)
		xSql = xSql & "      AND 店舗CD = " & xarrJskTenpoTbl(1, xJdx)
		xSql = xSql & "      AND 売上日 = 年月日"
		xSql = xSql & "      AND INOUT区分 = 2"
		xSql = xSql & "   )"
		xSql = xSql & " , ("										'OUT合計_客数
		xSql = xSql & "   SELECT ISNULL(SUM(" & xOorS & "客数), 0)"
'		xSql = xSql & "     FROM A_日別INOUT時間売上F WITH(NOLOCK)"
		xSql = xSql & "     FROM " & afGetSqlFrom(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), "A_日別INOUT時間売上F")
		xSql = xSql & "    WHERE 企業CD = " & xarrJskTenpoTbl(0, xJdx)
		xSql = xSql & "      AND 店舗CD = " & xarrJskTenpoTbl(1, xJdx)
		xSql = xSql & "      AND 売上日 = 年月日"
		xSql = xSql & "      AND INOUT区分 = 2"
		xSql = xSql & "   )"
		xSql = xSql & " , ("									'	OUT合計_金額
		xSql = xSql & "   SELECT ISNULL(SUM(" & xOorS & "金額), 0)"
'		xSql = xSql & "     FROM A_日別INOUT時間売上F WITH(NOLOCK)"
		xSql = xSql & "     FROM " & afGetSqlFrom(xarrJskTenpoTbl(0, xJdx), xarrJskTenpoTbl(1, xJdx), "A_日別INOUT時間売上F")
		xSql = xSql & "    WHERE 企業CD = " & xarrJskTenpoTbl(0, xJdx)
		xSql = xSql & "      AND 店舗CD = " & xarrJskTenpoTbl(1, xJdx)
		xSql = xSql & "      AND 売上日 = 年月日"
		xSql = xSql & "      AND INOUT区分 = 2"
		xSql = xSql & "   )"
		xSql = xSql & " , '" & Left (apstrDateF, 4)    & "年'"
		xSql = xSql & " + '" & Mid  (apstrDateF, 6, 2) & "月'"
		xSql = xSql & " + '" & Right(apstrDateF, 2)    & "日 ～ '"
		xSql = xSql & " + '" & Left (apstrDateT, 4)    & "年'"
		xSql = xSql & " + '" & Mid  (apstrDateT, 6, 2) & "月'"
		xSql = xSql & " + '" & Right(apstrDateT, 2)    & "日'"
		xSql = xSql &  "  FROM Z_年月日 "
		xSql = xSql &  " WHERE 年月日 >= '" & apstrDateF & "'"
		xSql = xSql &  "   AND 年月日 <= '" & apstrDateT & "'"
		'SQL実行
		objConn.EXECUTE xSql
		If err <> 0 Then
			'エラー
	 	   apintErrCd = 99
			Call csOutputLogTxt(err.number, "afInsertWkDataTokei(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		End If
		
		'構成比の算出
		xSql = ""
		xSql = xSql & "UPDATE SVA_売上統計INOUT"
		xSql = xSql & "   SET IN合計_金額構成比  = CASE WHEN 合計_金額 = 0 THEN 0 ELSE Round((IN合計_金額 / 合計_金額), 4) * 100 END"
		xSql = xSql & "     , OUT合計_金額構成比 = CASE WHEN 合計_金額 = 0 THEN 0 ELSE Round((OUT合計_金額 / 合計_金額), 4) * 100 END"
		xSql = xSql & " WHERE SESSIONID = '" & SESSION.SessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & apstrCreateDate & "'"
		xSql = xSql & "   AND 企業CD    = " & xarrJskTenpoTbl(0, xJdx)
		xSql = xSql & "   AND 店舗CD    = " & xarrJskTenpoTbl(1, xJdx)
		'SQL実行
		objConn.execute xSql
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "afInsertWkDataTokei(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		End If

	Next
	
	'正常終了
	afInsertWkDataTokei = True
	
End Function
%>

<%
function afGetSqlFrom(ByVal vKigyoCd, ByVal vTenpoCd, ByVal vTableNm)
'************************************************************************
'*  関数名      : function afGetSqlFrom() 
'*  版数        : 001
'*  機能概要    : FROM句取得
'*  引数        : vKigyoCd:企業CD vTenpoCd:店舗CD vTableNm:対象テーブル名
'*  戻り値      : FROM句
'*  備考        :
'*  更新履歴　  : Rev 13.3.6 新規作成 by 福岡
'************************************************************************
	Dim xTenpoIdx

	xTenpoIdx = cfGetSelTenpoIndex(apintFcMode,aplngLogonKigyoCd,vTenpoCd, _
		                           apstrLogonUserId, vKigyoCd, False)

	afGetSqlFrom = cfGetJissekiDataSubQuery(vTableNm,apstrDateF,apstrDateT, _
	                                        apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
	                                        apintTenpoKbn,vKigyoCd,xTenpoIdx,"",False)

End function
%>

<%
function afGetUKihon(ByVal vKigyoCd, ByVal vTenpoCd, ByRef rOutptTimeKbn)
'************************************************************************
'*  関数名      : function afGetUKihon() 
'*  版数        : 001
'*  機能概要    : 売上基本マスタ取得
'*  引数        : vKigyoCd:企業CD vTenpoCd:店舗CD rOutptTimeKbn:出力時間区分
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴　  : Rev 13.3.6 新規作成 by 福岡
'************************************************************************
	Dim xCnt				'件数
	Dim xSql				'SQL文字列
	Dim xData()				'ﾃﾞｰﾀ

	afGetUKihon = False
	
	'出力時間区分(オーダー時間/精算時間)取得
	xSql = ""
	xSql = xSql & " SELECT 出力時間区分"
	'店舗CDが未設定の場合
	If vTenpoCd = "" Then
		xSql = xSql & "  FROM  M_売上基本"
		xSql = xSql & " WHERE  企業CD = " & vKigyoCd
	'店舗CDが設定済の場合
	Else
		xSql = xSql & "  FROM  M_売上業態基本"
		xSql = xSql & " WHERE  企業CD = " & vKigyoCd
		xSql = xSql & "  AND   業態CD = (SELECT 業態CD FROM M_店舗 WHERE 企業CD = " & vKigyoCd & " AND 店舗CD = " & vTenpoCd & ")"
	End If
	
	Select Case cfMkArraySearchData(xSql,xCnt,xData,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetUKihon(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		exit function
	case SQL_DATA_NONE
		exit function
	case SQL_SUCCESS
	end select

	rOutptTimeKbn = xData(0, 0)
	
	afGetUKihon = True

End function
%>

<%
function afGetJikantai(ByVal vKigyoCd, ByVal vTenpoCd, ByRef rJikantai())
'************************************************************************
'*  関数名      : function afGetJikantai() 
'*  版数        : 001
'*  機能概要    : 時間帯マスタ取得
'*  引数        : vKigyoCd:企業CD vTenpoCd:店舗CD rJikantai:時間帯情報
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴　  : Rev 13.3.6 新規作成 by 福岡
'************************************************************************
	Dim xCnt				'件数
	Dim xSql					'SQL文字列

	afGetJikantai = False
	
	'時間帯情報の取得
	xSql = ""
	xSql = xSql & "SELECT TOP 3"
	xSql = xSql & "       出力順"
	xSql = xSql & "     , 開始時間"
	xSql = xSql & "     , 開始分"
	xSql = xSql & "     , 終了時間"
	xSql = xSql & "     , 終了分"
	xSql = xSql & "     , 時間帯名称"
	'店舗CDが未設定の場合
	If vTenpoCd = "" Then
		xSql = xSql & " FROM  M_時間帯"
		xSql = xSql & " WHERE  企業CD = " & vKigyoCd
	'店舗CDが設定済の場合
	Else
		xSql = xSql & " FROM  M_時間帯業態"
		xSql = xSql & " WHERE  企業CD = " & vKigyoCd
		xSql = xSql & "  AND   業態CD = (SELECT 業態CD FROM M_店舗 WHERE 企業CD = " & vKigyoCd & " AND 店舗CD = " & vTenpoCd & ")"
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       出力順"

	Select Case cfMkArraySearchData(xSql,xCnt,rJikantai,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetJikantai(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		exit function
	case SQL_DATA_NONE
		exit function
	case SQL_SUCCESS
	end select
	
	afGetJikantai = True

End function
%>

<%
Function afJudgeGoukeiOutputTokei()
'************************************************************************
'*  関数名　　　: Function afJudgeGoukeiOutputTokei()
'*  機能概要　　: 総合計を出力するかの判断処理
'*  引数　　　　: 無し
'*  戻り値　　　: 週CDに対する週初日のﾊﾟﾀｰﾝ数(0以上の数値) 　※ SQL_DATA_NONE(-100):ﾃﾞｰﾀ無し / SQL_NG(-99):ｴﾗｰ
'*  備考　　　　: 
'*  更新履歴　    : Rev 13.3.6 新規作成 by 福岡
'************************************************************************
Dim xSql
Dim xCnt
Dim xTemp()
Dim xResult

	'企業に対して売上日(開始日)が一通りでない場合、総合計出力しない
	xSql = ""
	xSql = xSql & " SELECT 売上日"
	xSql = xSql & "   FROM ("
	xSql = xSql & "         SELECT 企業CD,MIN(日) AS 売上日"
	xSql = xSql & "           FROM SVA_売上統計INOUT"
	xSql = xSql & "          WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "            AND 作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "          GROUP BY 企業CD"
	xSql = xSql & "        ) SVA_売上統計INOUT"
	xSql = xSql & "  GROUP BY 売上日"
	xResult = cfMkArraySearchData(xSql,xCnt,xTemp,False)
	Select Case xResult
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afJudgeGoukeiOutput(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = 99
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
			xResult = xCnt
	End Select
	
	afJudgeGoukeiOutputTokei = xResult

End Function
%>

<%
Function afGetMeisaiTenpoListTokei()
'************************************************************************
'*  関数名　　　: Function afGetMeisaiTenpoListTokei()
'*  機能概要　　: 明細店舗ﾘｽﾄ用ﾃﾞｰﾀ取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　    : Rev 13.3.6 新規作成 by 福岡
'************************************************************************
Dim xSql
Dim xIdx
Dim xExistFlg

	afGetMeisaiTenpoListTokei = False

	xSql = ""
	xSql = xSql & " SELECT RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 5) AS 店舗CD"
	xSql = xSql & "        ,CASE WHEN 店舗CD = 99999 THEN '★総合計★' ELSE 店舗名称 END AS 店舗名称"
	xSql = xSql & "        ,CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE 企業CD END AS SORT企業CD"
	xSql = xSql & "   FROM SVA_売上統計INOUT"
	xSql = xSql & "  WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "    AND 作成日時 = '" & apstrCreateDate & "'"
	If Cstr(apintSyuturyoku) = "1" Then
		'出力内容で「総合計」を選択した場合
		xSql = xSql & "    AND 店舗CD = 99999"
	ElseIf apblnFlgOutputSum = True Then
		'出力内容で「店舗明細+総合計」を選択した場合
		'　総合計ﾃﾞｰﾀをはずす
		xSql = xSql & "    AND 店舗CD <> 99999"
	End If
	xSql = xSql & "  GROUP BY 企業CD,店舗CD,店舗名称"
	'帳票と同じ順番で表示
	xSql = xSql & "  ORDER BY SORT企業CD"
	Select Case cfMkArraySearchData(xSql,aplngMeisaiTenpoCnt,apstrMeisaiTenpoList,False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetMeisaiTenpoListTokei(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apintErrCd = 10
			Exit Function
		Case SQL_SUCCESS
	End Select

	If Cstr(apintSyuturyoku) = "1" Then
		'表示内容で「総合計」を選択した場合
	ElseIf apblnFlgOutputSum = True Then
		'表示内容で「店舗明細+総合計」を選択した場合
		'　総合計ﾃﾞｰﾀを追加する(ﾘｽﾄ表示用)　※総合計ﾃﾞｰﾀが存在しなくても明細ﾘｽﾄには表示
		Redim Preserve apstrMeisaiTenpoList(2,Ubound(apstrMeisaiTenpoList,2)+1)
		apstrMeisaiTenpoList(0,Ubound(apstrMeisaiTenpoList,2)) = "99999999" & "99999"	'企業CD + 店舗CD
		apstrMeisaiTenpoList(1,Ubound(apstrMeisaiTenpoList,2)) = "★総合計★"
		apstrMeisaiTenpoList(2,Ubound(apstrMeisaiTenpoList,2)) = "99999999"
	End If

	If Cstr(apstrMeisaiTenpoCd) <> "" Then
	'画面遷移時、渡って来た企業CD・店舗CDがﾘｽﾄに存在するかﾁｪｯｸ
		xExistFlg = False
		For xIdx = 0 To Ubound(apstrMeisaiTenpoList,2)
			If Cstr(apstrMeisaiTenpoList(0,xIdx)) = Cstr(apstrMeisaiTenpoCd) Then
				xExistFlg = True
				Exit For
			End If
		Next
		If xExistFlg = False Then
			'渡って来た企業CD・店舗CDがﾘｽﾄに存在しない場合、
			'先頭の企業CDをｾｯﾄする
			apstrMeisaiTenpoCd = Cstr(apstrMeisaiTenpoList(0,0))
		End If
	End If

	afGetMeisaiTenpoListTokei = True

End Function
%>

<%
Function afGetMeisaiDataTokei()
'************************************************************************
'*  関数名　　　: Function afGetMeisaiDataTokei()
'*  機能概要　　: 明細表示用ﾃﾞｰﾀ取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　    : Rev 13.3.6 新規作成 by 福岡
'************************************************************************
Dim xSql
Dim xCnt

	afGetMeisaiDataTokei = False

	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "  CASE WHEN (店舗CD = 99999 AND " & aplngSelKigyoCd & " = 0) THEN '' ELSE ISNULL(M_企業.企業略称,'') END AS 企業名称"
	xSql = xSql & " ,日"
	xSql = xSql & " ,曜"
	xSql = xSql & " ,時間帯1名称"
	xSql = xSql & " ,時間帯1IN_皿数"
	xSql = xSql & " ,時間帯1IN_客数"
	xSql = xSql & " ,時間帯1IN_金額"
	xSql = xSql & " ,時間帯1OUT_皿数"
	xSql = xSql & " ,時間帯1OUT_客数"
	xSql = xSql & " ,時間帯1OUT_金額"
	xSql = xSql & " ,時間帯2名称"
	xSql = xSql & " ,時間帯2IN_皿数"
	xSql = xSql & " ,時間帯2IN_客数"
	xSql = xSql & " ,時間帯2IN_金額"
	xSql = xSql & " ,時間帯2OUT_皿数"
	xSql = xSql & " ,時間帯2OUT_客数"
	xSql = xSql & " ,時間帯2OUT_金額"
	xSql = xSql & " ,時間帯3名称"
	xSql = xSql & " ,時間帯3IN_皿数"
	xSql = xSql & " ,時間帯3IN_客数"
	xSql = xSql & " ,時間帯3IN_金額"
	xSql = xSql & " ,時間帯3OUT_皿数"
	xSql = xSql & " ,時間帯3OUT_客数"
	xSql = xSql & " ,時間帯3OUT_金額"
	xSql = xSql & " ,合計_皿数"
	xSql = xSql & " ,合計_客数"
	xSql = xSql & " ,合計_金額"
	xSql = xSql & " ,CASE WHEN (時間帯1IN_客数 + 時間帯1OUT_客数) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND(((時間帯1IN_金額 + 時間帯1OUT_金額) / (時間帯1IN_客数 + 時間帯1OUT_客数)) , 0) END AS 時間帯1客単価"
	xSql = xSql & " ,CASE WHEN (時間帯2IN_客数 + 時間帯2OUT_客数) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND(((時間帯2IN_金額 + 時間帯2OUT_金額) / (時間帯2IN_客数 + 時間帯2OUT_客数)) , 0) END AS 時間帯2客単価"
	xSql = xSql & " ,CASE WHEN (時間帯3IN_客数 + 時間帯3OUT_客数) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND(((時間帯3IN_金額 + 時間帯3OUT_金額) / (時間帯3IN_客数 + 時間帯3OUT_客数)) , 0) END AS 時間帯3客単価"
	xSql = xSql & " ,CASE WHEN 合計_客数 = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((合計_金額 / 合計_客数) , 0) END AS トータル客単価"
	xSql = xSql & " ,IN合計_金額構成比"
	xSql = xSql & " ,IN合計_金額"
	xSql = xSql & " ,OUT合計_金額構成比"
	xSql = xSql & " ,OUT合計_金額"
	xSql = xSql & " ,'' AS 対象日F"
	xSql = xSql & " ,'' AS 対象日T"
	xSql = xSql & " ,0 AS 合計ﾌﾗｸﾞ"
	xSql = xSql & "   FROM SVA_売上統計INOUT WITH(NOLOCK)"
	xSql = xSql & "   LEFT JOIN M_企業"
	If aplngSelKigyoCd <> 0 Then
		xSql = xSql & "     ON M_企業.企業CD = " & aplngSelKigyoCd
	Else
		xSql = xSql & "     ON SVA_売上統計INOUT.企業CD = M_企業.企業CD"
	End If
	xSql = xSql & "  WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "    AND 作成日時 = '" & apstrCreateDate & "'"
	If Cstr(apintSyuturyoku) <> "1" Then
		'表示内容で「明細」「明細+総合計」を選択した場合
		xSql = xSql & "    AND SVA_売上統計INOUT.企業CD = " & Clng(Left(apstrMeisaiTenpoCd,8))
		xSql = xSql & "    AND 店舗CD = " & Clng(Right(apstrMeisaiTenpoCd,5))
	Else
		'表示内容で「総合計」を選択した場合
		xSql = xSql & "    AND 店舗CD = 99999"
	End If
	xSql = xSql & "UNION"
	xSql = xSql & " SELECT "
	xSql = xSql & "  CASE WHEN (店舗CD = 99999 AND " & aplngSelKigyoCd & " = 0) THEN '' ELSE ISNULL(M_企業.企業略称,'') END AS 企業名称"
	xSql = xSql & " ,'合計' AS 日"
	xSql = xSql & " ,'' AS 曜"
	xSql = xSql & " ,時間帯1名称"
	xSql = xSql & " ,SUM(時間帯1IN_皿数)"
	xSql = xSql & " ,SUM(時間帯1IN_客数)"
	xSql = xSql & " ,SUM(時間帯1IN_金額)"
	xSql = xSql & " ,SUM(時間帯1OUT_皿数)"
	xSql = xSql & " ,SUM(時間帯1OUT_客数)"
	xSql = xSql & " ,SUM(時間帯1OUT_金額)"
	xSql = xSql & " ,時間帯2名称"
	xSql = xSql & " ,SUM(時間帯2IN_皿数)"
	xSql = xSql & " ,SUM(時間帯2IN_客数)"
	xSql = xSql & " ,SUM(時間帯2IN_金額)"
	xSql = xSql & " ,SUM(時間帯2OUT_皿数)"
	xSql = xSql & " ,SUM(時間帯2OUT_客数)"
	xSql = xSql & " ,SUM(時間帯2OUT_金額)"
	xSql = xSql & " ,時間帯3名称"
	xSql = xSql & " ,SUM(時間帯3IN_皿数)"
	xSql = xSql & " ,SUM(時間帯3IN_客数)"
	xSql = xSql & " ,SUM(時間帯3IN_金額)"
	xSql = xSql & " ,SUM(時間帯3OUT_皿数)"
	xSql = xSql & " ,SUM(時間帯3OUT_客数)"
	xSql = xSql & " ,SUM(時間帯3OUT_金額)"
	xSql = xSql & " ,SUM(合計_皿数)"
	xSql = xSql & " ,SUM(合計_客数)"
	xSql = xSql & " ,SUM(合計_金額)"
	xSql = xSql & " ,CASE WHEN (SUM(時間帯1IN_客数) + SUM(時間帯1OUT_客数)) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND(((SUM(時間帯1IN_金額) + SUM(時間帯1OUT_金額)) / (SUM(時間帯1IN_客数) + SUM(時間帯1OUT_客数))) , 0) END AS 時間帯1客単価"
	xSql = xSql & " ,CASE WHEN (SUM(時間帯2IN_客数) + SUM(時間帯2OUT_客数)) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND(((SUM(時間帯2IN_金額) + SUM(時間帯2OUT_金額)) / (SUM(時間帯2IN_客数) + SUM(時間帯2OUT_客数))) , 0) END AS 時間帯2客単価"
	xSql = xSql & " ,CASE WHEN (SUM(時間帯3IN_客数) + SUM(時間帯3OUT_客数)) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND(((SUM(時間帯3IN_金額) + SUM(時間帯3OUT_金額)) / (SUM(時間帯3IN_客数) + SUM(時間帯3OUT_客数))) , 0) END AS 時間帯3客単価"
	xSql = xSql & " ,CASE WHEN SUM(合計_客数) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((SUM(合計_金額) / SUM(合計_客数)) , 0) END AS トータル客単価"
	xSql = xSql & " ,CASE WHEN SUM(合計_金額) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((SUM(IN合計_金額) / SUM(合計_金額)) , 4) * 100 END AS IN合計_金額構成比"
	xSql = xSql & " ,SUM(IN合計_金額)"
	xSql = xSql & " ,CASE WHEN SUM(合計_金額) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((SUM(OUT合計_金額) / SUM(合計_金額)) , 4) * 100 END AS OUT合計_金額構成比"
	xSql = xSql & " ,SUM(OUT合計_金額)"
	xSql = xSql & " ,MIN(日) AS 対象日F"
	xSql = xSql & " ,MAX(日) AS 対象日T"
	xSql = xSql & " ,1 AS 合計ﾌﾗｸﾞ"
	xSql = xSql & "   FROM SVA_売上統計INOUT WITH(NOLOCK)"
	xSql = xSql & "   LEFT JOIN M_企業"
	If aplngSelKigyoCd <> 0 Then
		xSql = xSql & "     ON M_企業.企業CD = " & aplngSelKigyoCd
	Else
		xSql = xSql & "     ON SVA_売上統計INOUT.企業CD = M_企業.企業CD"
	End If
	xSql = xSql & "  WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "    AND 作成日時 = '" & apstrCreateDate & "'"
	If Cstr(apintSyuturyoku) <> "1" Then
		'表示内容で「明細」「明細+総合計」を選択した場合
		xSql = xSql & "    AND SVA_売上統計INOUT.企業CD = " & Clng(Left(apstrMeisaiTenpoCd,8))
		xSql = xSql & "    AND 店舗CD = " & Clng(Right(apstrMeisaiTenpoCd,5))
	Else
		'表示内容で「総合計」を選択した場合
		xSql = xSql & "    AND 店舗CD = 99999"
	End If
	xSql = xSql & "  GROUP BY M_企業.企業略称"
	xSql = xSql & "          ,店舗CD"
	xSql = xSql & "          ,時間帯1名称"
	xSql = xSql & "          ,時間帯2名称"
	xSql = xSql & "          ,時間帯3名称"
	xSql = xSql & "  ORDER BY 合計ﾌﾗｸﾞ ASC, 日"
	Select Case cfMkArraySearchData(xSql,xCnt,apstrMeisaiDataTokei,False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetMeisaiDataTokei(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apintErrCd = 10
			If Clng(Right(apstrMeisaiTenpoCd,5)) = 99999 Then
			'「総合計」でﾃﾞｰﾀ無しの場合、ﾒｯｾｰｼﾞ表示
				apintErrCd = 14
			End If
			Exit Function
		Case SQL_SUCCESS
	End Select

	afGetMeisaiDataTokei = True

End Function
%>

<%
Function afGetMeisaiDataTokeiHeikin()
'************************************************************************
'*  関数名　　　: Function afGetMeisaiDataTokeiHeikin()
'*  機能概要　　: 明細表示用ﾃﾞｰﾀ取得(平均)
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　  : Rev 13.3.6 新規作成 by 福岡
'************************************************************************
Dim xSql
Dim xCnt

	afGetMeisaiDataTokeiHeikin = False

	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "  CASE WHEN (店舗CD = 99999 AND " & aplngSelKigyoCd & " = 0) THEN '' ELSE ISNULL(M_企業.企業略称,'') END AS 企業名称"
	xSql = xSql & " ,日"
	xSql = xSql & " ,曜"
	xSql = xSql & " ,時間帯1名称"
	xSql = xSql & " ,時間帯2名称"
	xSql = xSql & " ,時間帯3名称"
	xSql = xSql & " ,CASE WHEN 時間帯1IN_客数 = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((時間帯1IN_金額 / 時間帯1IN_客数) , 0) END AS 時間帯1平均客単価IN"
	xSql = xSql & " ,CASE WHEN 時間帯2IN_客数 = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((時間帯2IN_金額 / 時間帯2IN_客数) , 0) END AS 時間帯2平均客単価IN"
	xSql = xSql & " ,CASE WHEN 時間帯3IN_客数 = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((時間帯3IN_金額 / 時間帯3IN_客数) , 0) END AS 時間帯3平均客単価IN"
	xSql = xSql & " ,CASE WHEN IN合計_客数 = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((IN合計_金額 / IN合計_客数) , 0) END AS 合計平均客単価IN"
	xSql = xSql & " ,CASE WHEN 時間帯1OUT_客数 = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((時間帯1OUT_金額 / 時間帯1OUT_客数) , 0) END AS 時間帯1平均客単価OUT"
	xSql = xSql & " ,CASE WHEN 時間帯2OUT_客数 = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((時間帯2OUT_金額 / 時間帯2OUT_客数) , 0) END AS 時間帯2平均客単価OUT"
	xSql = xSql & " ,CASE WHEN 時間帯3OUT_客数 = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((時間帯3OUT_金額 / 時間帯3OUT_客数) , 0) END AS 時間帯3平均客単価OUT"
	xSql = xSql & " ,CASE WHEN OUT合計_客数 = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((OUT合計_金額 / OUT合計_客数) , 0) END AS 合計平均客単価OUT"
	xSql = xSql & " ,CASE WHEN 時間帯1IN_客数 = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((時間帯1IN_皿数 / 時間帯1IN_客数) , 1) END AS 時間帯1平均皿数IN"
	xSql = xSql & " ,CASE WHEN 時間帯2IN_客数 = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((時間帯2IN_皿数 / 時間帯2IN_客数) , 1) END AS 時間帯2平均皿数IN"
	xSql = xSql & " ,CASE WHEN 時間帯3IN_客数 = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((時間帯3IN_皿数 / 時間帯3IN_客数) , 1) END AS 時間帯3平均皿数IN"
	xSql = xSql & " ,CASE WHEN IN合計_客数 = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((IN合計_皿数 / IN合計_客数) , 1) END AS 合計平均皿数IN"
	xSql = xSql & " ,CASE WHEN 時間帯1OUT_客数 = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((時間帯1OUT_皿数 / 時間帯1OUT_客数) , 1) END AS 時間帯1平均皿数OUT"
	xSql = xSql & " ,CASE WHEN 時間帯2OUT_客数 = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((時間帯2OUT_皿数 / 時間帯2OUT_客数) , 1) END AS 時間帯2平均皿数OUT"
	xSql = xSql & " ,CASE WHEN 時間帯3OUT_客数 = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((時間帯3OUT_皿数 / 時間帯3OUT_客数) , 1) END AS 時間帯3平均皿数OUT"
	xSql = xSql & " ,CASE WHEN OUT合計_客数 = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((OUT合計_皿数 / OUT合計_客数) , 1) END AS 合計平均皿数OUT"
	xSql = xSql & " ,CASE WHEN 時間帯1IN_皿数 = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((時間帯1IN_金額 / 時間帯1IN_皿数) , 0) END AS 時間帯1平均皿単価IN"
	xSql = xSql & " ,CASE WHEN 時間帯2IN_皿数 = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((時間帯2IN_金額 / 時間帯2IN_皿数) , 0) END AS 時間帯2平均皿単価IN"
	xSql = xSql & " ,CASE WHEN 時間帯3IN_皿数 = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((時間帯3IN_金額 / 時間帯3IN_皿数) , 0) END AS 時間帯3平均皿単価IN"
	xSql = xSql & " ,CASE WHEN IN合計_皿数 = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((IN合計_金額 / IN合計_皿数) , 0) END AS 合計平均皿単価IN"
	xSql = xSql & " ,CASE WHEN 時間帯1OUT_皿数 = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((時間帯1OUT_金額 / 時間帯1OUT_皿数) , 0) END AS 時間帯1平均皿単価OUT"
	xSql = xSql & " ,CASE WHEN 時間帯2OUT_皿数 = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((時間帯2OUT_金額 / 時間帯2OUT_皿数) , 0) END AS 時間帯2平均皿単価OUT"
	xSql = xSql & " ,CASE WHEN 時間帯3OUT_皿数 = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((時間帯3OUT_金額 / 時間帯3OUT_皿数) , 0) END AS 時間帯3平均皿単価OUT"
	xSql = xSql & " ,CASE WHEN OUT合計_皿数 = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((OUT合計_金額 / OUT合計_皿数) , 0) END AS 合計平均皿単価OUT"
	xSql = xSql & " ,'' AS 対象日F"
	xSql = xSql & " ,'' AS 対象日T"
	xSql = xSql & " ,0 AS 合計ﾌﾗｸﾞ"
	xSql = xSql & "   FROM SVA_売上統計INOUT WITH(NOLOCK)"
	xSql = xSql & "   LEFT JOIN M_企業"
	If aplngSelKigyoCd <> 0 Then
		xSql = xSql & "     ON M_企業.企業CD = " & aplngSelKigyoCd
	Else
		xSql = xSql & "     ON SVA_売上統計INOUT.企業CD = M_企業.企業CD"
	End If
	xSql = xSql & "  WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "    AND 作成日時 = '" & apstrCreateDate & "'"
	If Cstr(apintSyuturyoku) <> "1" Then
		'表示内容で「明細」「明細+総合計」を選択した場合
		xSql = xSql & "    AND SVA_売上統計INOUT.企業CD = " & Clng(Left(apstrMeisaiTenpoCd,8))
		xSql = xSql & "    AND 店舗CD = " & Clng(Right(apstrMeisaiTenpoCd,5))
	Else
		'表示内容で「総合計」を選択した場合
		xSql = xSql & "    AND 店舗CD = 99999"
	End If
	xSql = xSql & "UNION"
	xSql = xSql & " SELECT "
	xSql = xSql & "  CASE WHEN (店舗CD = 99999 AND " & aplngSelKigyoCd & " = 0) THEN '' ELSE ISNULL(M_企業.企業略称,'') END AS 企業名称"
	xSql = xSql & " ,'合計' AS 日"
	xSql = xSql & " ,'' AS 曜"
	xSql = xSql & " ,時間帯1名称"
	xSql = xSql & " ,時間帯2名称"
	xSql = xSql & " ,時間帯3名称"
	xSql = xSql & " ,CASE WHEN AVG(時間帯1IN_客数) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((AVG(時間帯1IN_金額) / AVG(時間帯1IN_客数)) , 0) END AS 時間帯1平均客単価IN"
	xSql = xSql & " ,CASE WHEN AVG(時間帯2IN_客数) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((AVG(時間帯2IN_金額) / AVG(時間帯2IN_客数)) , 0) END AS 時間帯2平均客単価IN"
	xSql = xSql & " ,CASE WHEN AVG(時間帯3IN_客数) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((AVG(時間帯3IN_金額) / AVG(時間帯3IN_客数)) , 0) END AS 時間帯3平均客単価IN"
	xSql = xSql & " ,CASE WHEN AVG(IN合計_客数) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((AVG(IN合計_金額) / AVG(IN合計_客数)) , 0) END AS 合計平均客単価IN"
	xSql = xSql & " ,CASE WHEN AVG(時間帯1OUT_客数) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((AVG(時間帯1OUT_金額) / AVG(時間帯1OUT_客数)) , 0) END AS 時間帯1平均客単価OUT"
	xSql = xSql & " ,CASE WHEN AVG(時間帯2OUT_客数) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((AVG(時間帯2OUT_金額) / AVG(時間帯2OUT_客数)) , 0) END AS 時間帯2平均客単価OUT"
	xSql = xSql & " ,CASE WHEN AVG(時間帯3OUT_客数) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((AVG(時間帯3OUT_金額) / AVG(時間帯3OUT_客数)) , 0) END AS 時間帯3平均客単価OUT"
	xSql = xSql & " ,CASE WHEN AVG(OUT合計_客数) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((AVG(OUT合計_金額) / AVG(OUT合計_客数)) , 0) END AS 合計平均客単価OUT"
	xSql = xSql & " ,CASE WHEN AVG(時間帯1IN_客数) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((AVG(時間帯1IN_皿数) / AVG(時間帯1IN_客数)) , 1) END AS 時間帯1平均皿数IN"
	xSql = xSql & " ,CASE WHEN AVG(時間帯2IN_客数) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((AVG(時間帯2IN_皿数) / AVG(時間帯2IN_客数)) , 1) END AS 時間帯2平均皿数IN"
	xSql = xSql & " ,CASE WHEN AVG(時間帯3IN_客数) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((AVG(時間帯3IN_皿数) / AVG(時間帯3IN_客数)) , 1) END AS 時間帯3平均皿数IN"
	xSql = xSql & " ,CASE WHEN AVG(IN合計_客数) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((AVG(IN合計_皿数) / AVG(IN合計_客数)) , 1) END AS 合計平均皿数IN"
	xSql = xSql & " ,CASE WHEN AVG(時間帯1OUT_客数) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((AVG(時間帯1OUT_皿数) / AVG(時間帯1OUT_客数)) , 1) END AS 時間帯1平均皿数OUT"
	xSql = xSql & " ,CASE WHEN AVG(時間帯2OUT_客数) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((AVG(時間帯2OUT_皿数) / AVG(時間帯2OUT_客数)) , 1) END AS 時間帯2平均皿数OUT"
	xSql = xSql & " ,CASE WHEN AVG(時間帯3OUT_客数) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((AVG(時間帯3OUT_皿数) / AVG(時間帯3OUT_客数)) , 1) END AS 時間帯3平均皿数OUT"
	xSql = xSql & " ,CASE WHEN AVG(OUT合計_客数) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((AVG(OUT合計_皿数) / AVG(OUT合計_客数)) , 1) END AS 合計平均皿数OUT"
	xSql = xSql & " ,CASE WHEN AVG(時間帯1IN_皿数) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((AVG(時間帯1IN_金額) / AVG(時間帯1IN_皿数)) , 0) END AS 時間帯1平均皿単価IN"
	xSql = xSql & " ,CASE WHEN AVG(時間帯2IN_皿数) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((AVG(時間帯2IN_金額) / AVG(時間帯2IN_皿数)) , 0) END AS 時間帯2平均皿単価IN"
	xSql = xSql & " ,CASE WHEN AVG(時間帯3IN_皿数) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((AVG(時間帯3IN_金額) / AVG(時間帯3IN_皿数)) , 0) END AS 時間帯3平均皿単価IN"
	xSql = xSql & " ,CASE WHEN AVG(IN合計_皿数) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((AVG(IN合計_金額) / AVG(IN合計_皿数)) , 0) END AS 合計平均皿単価IN"
	xSql = xSql & " ,CASE WHEN AVG(時間帯1OUT_皿数) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((AVG(時間帯1OUT_金額) / AVG(時間帯1OUT_皿数)) , 0) END AS 時間帯1平均皿単価OUT"
	xSql = xSql & " ,CASE WHEN AVG(時間帯2OUT_皿数) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((AVG(時間帯2OUT_金額) / AVG(時間帯2OUT_皿数)) , 0) END AS 時間帯2平均皿単価OUT"
	xSql = xSql & " ,CASE WHEN AVG(時間帯3OUT_皿数) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((AVG(時間帯3OUT_金額) / AVG(時間帯3OUT_皿数)) , 0) END AS 時間帯3平均皿単価OUT"
	xSql = xSql & " ,CASE WHEN AVG(OUT合計_皿数) = 0 THEN 0 "
	xSql = xSql & "       ElSE ROUND((AVG(OUT合計_金額) / AVG(OUT合計_皿数)) , 0) END AS 合計平均皿単価OUT"
	xSql = xSql & " ,MIN(日) AS 対象日F"
	xSql = xSql & " ,MAX(日) AS 対象日T"
	xSql = xSql & " ,1 AS 合計ﾌﾗｸﾞ"
	xSql = xSql & "   FROM SVA_売上統計INOUT WITH(NOLOCK)"
	xSql = xSql & "   LEFT JOIN M_企業"
	If aplngSelKigyoCd <> 0 Then
		xSql = xSql & "     ON M_企業.企業CD = " & aplngSelKigyoCd
	Else
		xSql = xSql & "     ON SVA_売上統計INOUT.企業CD = M_企業.企業CD"
	End If
	xSql = xSql & "  WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "    AND 作成日時 = '" & apstrCreateDate & "'"
	If Cstr(apintSyuturyoku) <> "1" Then
		'表示内容で「明細」「明細+総合計」を選択した場合
		xSql = xSql & "    AND SVA_売上統計INOUT.企業CD = " & Clng(Left(apstrMeisaiTenpoCd,8))
		xSql = xSql & "    AND 店舗CD = " & Clng(Right(apstrMeisaiTenpoCd,5))
	Else
		'表示内容で「総合計」を選択した場合
		xSql = xSql & "    AND 店舗CD = 99999"
	End If
	xSql = xSql & "  GROUP BY M_企業.企業略称"
	xSql = xSql & "          ,店舗CD"
	xSql = xSql & "          ,時間帯1名称"
	xSql = xSql & "          ,時間帯2名称"
	xSql = xSql & "          ,時間帯3名称"
	xSql = xSql & "  ORDER BY 合計ﾌﾗｸﾞ ASC, 日"
	Select Case cfMkArraySearchData(xSql,xCnt,apstrMeisaiDataTokeiHeikin,False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetMeisaiData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apintErrCd = 10
			If Clng(Right(apstrMeisaiTenpoCd,5)) = 99999 Then
			'「総合計」でﾃﾞｰﾀ無しの場合、ﾒｯｾｰｼﾞ表示
				apintErrCd = 14
			End If
			Exit Function
		Case SQL_SUCCESS
	End Select

	afGetMeisaiDataTokeiHeikin = True

End Function
%>

<%
Sub asCreateHtml_Jouken()
'************************************************************************
'*  関数名　　　: Function asCreateHtml_Jouken()
'*  機能概要　　: 検索条件HTML作成
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　    : Rev 13.3.6 新規作成 by 福岡
'************************************************************************
Dim xOutputTypeNm

	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, apstrCreateDate)
	End If

%>
<h1 id="top"></h1>
<!-- 前へ / 次へ ボタン -->
<br>
<table>
	<tr>
		<td width="100px">
			<img src="<%=G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" id="btnPrevData" alt="前のデータ" />
		</td>
		<td width="100px">
			<img src="<%=G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" id="btnNextData" alt="次のデータ" />
		</td>
	</tr>
</table>

<!-- 検索条件 -->
<div class="divMeisaiFrame">
<table>
	<tr>
		<td width="60px">対象月度</td>
		<td>：&nbsp;&nbsp;</td>
		<td id="taishoubi"></td>
	</tr>

<%	If Cstr(Session("wk_ComType")) <> CON_TENPO Then%>
	<tr>
		<td>店舗名</td>
		<td>：&nbsp;&nbsp;</td>
		<td>
			<select id="selTenpo_meisai" class="sel_MeisaiTenpo">
				<%Call csMakeList(apstrMeisaiTenpoList, 0, 1, Null, False, aplngMeisaiTenpoCnt)%>
			</select>
		</td>
	</tr>
<%	Else%>
		<input type="hidden" id="selTenpo_meisai" value="<%= cfZeroFmt(Clng(aplngLogonKigyoCd),8) & cfZeroFmt(Clng(apstrTenpoCd),5) %>">
<%	End If%>
</table>
</div>

<!-- PDF出力ﾎﾞﾀﾝ表示 -->
<br>
<table style="margin-bottom:5px;">
	<tr>
<%	If Cstr(Session("wk_ComType")) <> CON_TENPO Then%>
<%		If Cstr(apintSyuturyoku) <> "1" Then
		'表示内容で「店舗明細」「店舗明細+総合計」を選択した場合%>
		<td>
			<img src="<%=G_CON_IMG_BTN_ALLDATA_PDF%>" class="img_button" id="btnPDFAll" alt="全店舗PDF出力" />
		</td>
<%		End If%>
		<td>
			<img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button" id="btnPDFSELECT" alt="選択店舗PDF出力" />
		</td>
<%	Else%>
		<td>
			<img src="<%=G_CON_IMG_BTN_DATA_PDF%>" class="img_button" id="btnPDFSELECT" alt="PDF出力" />
		</td>
<%	End If%>
	</tr>
</table>
<%
	If apintOutputType = P_CON_OUTPUTTYPE_BOTH Then
%>
	<h3 id="ptn1"></h3>
	<a href="#ptn1" id="lnkPtn1">パターン１</a>&nbsp;&nbsp;&nbsp;&nbsp;<a href="#ptn2" id="lnkPtn2">パターン２</a>
	<br>
	<br>
<%
	End If
%>
	<input type="hidden" name="hidProcId" value="<%=Request("hidProcId")%>">

<script type="text/javascript">
    //=================================================
    // 画面ロード時
    //=================================================
    $(function () {

	//読込処理↓↓↓↓↓↓↓↓↓↓↓↓

		if ('<%= apstrMeisaiTenpoCd %>'!=''){
			//画面遷移時
			$("#selTenpo_meisai").val('<%= apstrMeisaiTenpoCd %>');
		}

		//次へ前へボタン表示制御
		asjControlButtondisplay();
		
		if ($("#selTenpo_meisai").is(':visible')){
			//本部ﾛｸﾞｲﾝ時
			var sel = document.getElementById("selTenpo_meisai");
			if (sel.length==1){
				//店舗SelectBoxに一つのみの場合
				$("#btnPrevData").hide();
				$("#btnNextData").hide();
			}
		}else{
			//店舗ﾛｸﾞｲﾝ時
			$("#btnPrevData").hide();
			$("#btnNextData").hide();
		}

		//明細ロード		
		asjGetMeisai();

	//読込処理↑↑↑↑↑↑↑↑↑↑↑↑
	
	
	//各ﾎﾞﾀﾝ押下時処理↓↓↓↓↓↓↓↓
	
        //店舗名変更時
        $("#selTenpo_meisai").change(function () {
			asjControlButtondisplay();
			//選択した店舗データを取得
			asjGetMeisai();
        }).bind('keyup keydown', function() {
			$("#selTenpo_meisai").change();
		});

        //前のデータボタン押下時
        $("#btnPrevData").click(function () {
			$("#selTenpo_meisai").get(0).selectedIndex = $("#selTenpo_meisai").get(0).selectedIndex - 1
			asjControlButtondisplay();
			asjGetMeisai();
        });

        //次のデータボタン押下時
        $("#btnNextData").click(function () {
			$("#selTenpo_meisai").get(0).selectedIndex = $("#selTenpo_meisai").get(0).selectedIndex + 1
			asjControlButtondisplay();
			asjGetMeisai();
        });

        //全店舗PDF出力ボタン押下時
        $("#btnPDFAll").click(function () {
			//ボタン非表示
			asDisplayProcessing(false,false,false);
			//Ajax処理
            $("#divMeisaiForPDF").load("../tara30/crw.asp"
				, {
				processing		: <%= P_CON_PHASE_PDFALL %>
				,selKigyo       : <%= aplngSelKigyoCd %>
				,CreateDate		: "<%= apstrCreateDate %>"
				,rdoShuturyoku  : <%= apintSyuturyoku %>
				,TaisyoYearFrom : "<%= apintYear %>"
				,TaisyoMonthFrom: "<%= apintMonth %>"
				,hidPage		: csGetCookie('hidPage')
				,hidDate		: csGetCookie('hidDate')
				,hidTime		: csGetCookie('hidTime')
				,rdoOutputType  : <%= apintOutputType %>
				}
			, function(text, status) {asExecute_CallBack(text, status);
			})
        });

        //選択店舗PDF出力ボタン押下時
        $("#btnPDFSELECT").click(function () {
			//ボタン非表示
			asDisplayProcessing(false,false,false);

			var jTenpoCD
			if ($("#selTenpo_meisai").is(':visible')){
				//本部ﾛｸﾞｲﾝ時
				jTenpoCD = $("#selTenpo_meisai option:selected").val()
			}else{
				//店舗ﾛｸﾞｲﾝ時
				jTenpoCD = $("#selTenpo_meisai").val()
			}

			//Ajax処理
            $("#divMeisaiForPDF").load("../tara30/crw.asp"
				, {
				processing		: <%= P_CON_PHASE_PDFSELECT %>
				,selKigyo       : <%= aplngSelKigyoCd %>
				,selMeisaiTenpo : jTenpoCD
				,CreateDate		: "<%= apstrCreateDate %>"
				,rdoShuturyoku  : <%= apintSyuturyoku %>
				,TaisyoYearFrom : "<%= apintYear %>"
				,TaisyoMonthFrom: "<%= apintMonth %>"
				,hidPage		: csGetCookie('hidPage')
				,hidDate		: csGetCookie('hidDate')
				,hidTime		: csGetCookie('hidTime')
				,rdoOutputType  : <%= apintOutputType %>
				}
			, function(text, status) {asExecute_CallBack(text, status);
			})
        });
        
        //各ﾎﾞﾀﾝ押下時処理↑↑↑↑↑↑↑↑
    })


//次へ前へボタン表示制御
function asjControlButtondisplay(){
	var sel = document.getElementById("selTenpo_meisai");
	switch ($("#selTenpo_meisai").get(0).selectedIndex){
	case 0:
		$("#btnPrevData").hide();
		$("#btnNextData").show();
		break;
	case sel.length-1:
		$("#btnPrevData").show();
		$("#btnNextData").hide();
		break;
	default:
		$("#btnPrevData").show();
		$("#btnNextData").show();
		break;
	}
}

//明細ﾛｰﾄﾞ処理
function asjGetMeisai(){
	var jTenpoCD

	if ($("#selTenpo_meisai").is(':visible')){
		//本部ﾛｸﾞｲﾝ時
		jTenpoCD = $("#selTenpo_meisai option:selected").val();
	}else{
		//店舗ﾛｸﾞｲﾝ時
		jTenpoCD = $("#selTenpo_meisai").val();
	}

    //ボタン非表示
    asDisplayProcessing(false,true,false);

	//Ajax処理
	$("#divMeisai_meisai").load("../tara30/crw.asp"
		, {
		processing      : <%= P_CON_PHASE_CHANGEPAGE %>
		,selKigyo       : <%= aplngSelKigyoCd %>
		,selMeisaiTenpo : jTenpoCD
		,CreateDate     : "<%= apstrCreateDate %>"
		,rdoShuturyoku  : <%= apintSyuturyoku %>
		,TaisyoYearFrom : "<%= apintYear %>"
		,TaisyoMonthFrom: "<%= apintMonth %>"
		,rdoOutputType  : <%= apintOutputType %>
		}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)){
	 		if (text.indexOf("<%= P_CON_MSG_ERR001 %>") == -1){
	 		//明細表示
	 			$("#btnPDFAll").show();
	 			$("#btnPDFSELECT").show();
	 			$("#taishoubi").css('width','');
				$("#lnkPtn1").show();
				$("#lnkPtn2").show();
	 		}else{
	 		//総合計無し
	 			$("#btnPDFAll").show();
	 			$("#btnPDFSELECT").hide();
				$("#taishoubi").text('');
				$("#taishoubi").css('width','250px');
				$("#lnkPtn1").hide();
				$("#lnkPtn2").hide();
	 		}
		}
	})
}

</script>
<%
End Sub
%>

<%
Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名　　　: Sub asCreateHtml_Meisai()
'*  機能概要　　: 明細画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　    : Rev 13.3.6 新規作成 by 福岡
'************************************************************************
Dim xIdx
Dim xIdy
Dim xTaishoubi
Dim xTaishoubiPast

Const P_CON_WIDTH_HIDUKE		=  40	'日付
Const P_CON_WIDTH_YOUBI			=  25	'曜日
Const P_CON_WIDTH_JIKAN_SARA	=  70	'時間帯皿数
Const P_CON_WIDTH_JIKAN_KYAKU	=  60	'時間帯客数
Const P_CON_WIDTH_JIKAN_KINGAKU	=  90	'時間帯金額
Const P_CON_WIDTH_TOTAL_SARA	=  70	'合計皿数
Const P_CON_WIDTH_TOTAL_KYAKU	=  60	'合計客数
Const P_CON_WIDTH_TOTAL_KINGAKU	=  90	'合計金額
Const P_CON_WIDTH_KYAKU_TANKA	=  90	'客単価
Const P_CON_WIDTH_IO_KOSEIHI	=  40	'I/O構成比
Const P_CON_WIDTH_IO_KINGAKU	=  80	'I/O金額

Const P_CON_WIDTH_AVG			=  90	'平均(時間帯1/時間帯2/時間帯3/TOTAL)

Const P_CON_POS_HIDUKE			=  1	'日付
Const P_CON_POS_YOUBI			=  2	'曜日
Const P_CON_POS_JIKAN1_NM		=  3	'時間1名称
Const P_CON_POS_JIKAN2_NM		= 10	'時間2名称
Const P_CON_POS_JIKAN3_NM		= 17	'時間3名称
Const P_CON_POS_TOTAL			= 24	'合計
Const P_CON_POS_KYAKU_TANKA		= 27	'客単価
Const P_CON_POS_IN				= 31	'IN
Const P_CON_POS_OUT				= 33	'OUT
Const P_CON_POS_TAISYOUBI_F		= 35	'対象日FROM
Const P_CON_POS_TAISYOUBI_T		= 36	'対象日TO

Const P_CON_POS_AVG_STA			=  6	'平均(時間帯1/時間帯2/時間帯3/TOTAL)開始位置
Const P_CON_POS_AVG_SARA_STA	= 14	'平均(時間帯1/時間帯2/時間帯3/TOTAL)皿数開始位置
Const P_CON_POS_AVG_SARA_END	= 21	'平均(時間帯1/時間帯2/時間帯3/TOTAL)皿数終了位置
Const P_CON_POS_AVG_END			= 29	'平均(時間帯1/時間帯2/時間帯3/TOTAL)終了位置
Const P_CON_POS_AVG_TAISYOUBI_F	= 30	'平均対象日FROM
Const P_CON_POS_AVG_TAISYOUBI_T	= 31	'平均対象日TO

	Dim xTableWidth

	'出力種類がパターン１、もしくは両方の場合
	If apintOutputType = P_CON_OUTPUTTYPE_PTN1 Or apintOutputType = P_CON_OUTPUTTYPE_BOTH Then
		
		xTableWidth = P_CON_WIDTH_HIDUKE + P_CON_WIDTH_YOUBI + _
			         (P_CON_WIDTH_JIKAN_SARA + P_CON_WIDTH_JIKAN_KYAKU + P_CON_WIDTH_JIKAN_KINGAKU) * 2 * 3 + _
				      P_CON_WIDTH_TOTAL_SARA + P_CON_WIDTH_TOTAL_KYAKU + P_CON_WIDTH_TOTAL_KINGAKU + _
					  P_CON_WIDTH_KYAKU_TANKA * 4 + _
					(P_CON_WIDTH_IO_KOSEIHI + P_CON_WIDTH_IO_KINGAKU) * 2
%>
<table width="620px">
	<tr>
		<td class="cell_left">■出力種類：パターン１</td>
<%
	If apintOutputType = P_CON_OUTPUTTYPE_BOTH Then
%>
		<td class="cell_right"><a href="#top">▲ページ先頭へ戻る</a></td>
<%
	End If
%>
	</tr>
</table>
<!-- 明細 -->
<table class="tbl_radius tbl_shadow tbl_center tableMeisai" width="<%=xTableWidth%>px" style="margin:5px;">
<colgroup>
	<col width="<%=P_CON_WIDTH_HIDUKE%>px" nowrap>			<%'日%>
	<col width="<%=P_CON_WIDTH_YOUBI%>px" nowrap>			<%'曜%>
	<!-- 時間帯1～3(IN/OUT) -->
<%
	For xIdy = 1 To 3
		For xIdx = 1 To 2
%>
	<col width="<%=P_CON_WIDTH_JIKAN_SARA%>px" nowrap>		<%'皿数%>
	<col width="<%=P_CON_WIDTH_JIKAN_KYAKU%>px" nowrap>		<%'客数%>
	<col width="<%=P_CON_WIDTH_JIKAN_KINGAKU%>px" nowrap>	<%'金額%>
<%
		Next
	Next
%>
	<!-- 合計 -->
	<col width="<%=P_CON_WIDTH_TOTAL_SARA%>px" nowrap>		<%'皿数%>
	<col width="<%=P_CON_WIDTH_TOTAL_KYAKU%>px" nowrap>		<%'客数%>
	<col width="<%=P_CON_WIDTH_TOTAL_KINGAKU%>px" nowrap>	<%'金額%>
	<!-- 客単価 -->
	<col width="<%=P_CON_WIDTH_KYAKU_TANKA%>px" nowrap>		<%'時間帯1%>
	<col width="<%=P_CON_WIDTH_KYAKU_TANKA%>px" nowrap>		<%'時間帯2%>
	<col width="<%=P_CON_WIDTH_KYAKU_TANKA%>px" nowrap>		<%'時間帯3%>
	<col width="<%=P_CON_WIDTH_KYAKU_TANKA%>px" nowrap>		<%'TOTAL%>
	<!-- IN/OUT -->
<%
	For xIdx = 1 To 2
%>
	<col width="<%=P_CON_WIDTH_IO_KOSEIHI%>px" nowrap>		<%'構成比%>
	<col width="<%=P_CON_WIDTH_IO_KINGAKU%>px" nowrap>		<%'金額%>
<%
	Next
%>
</colgroup>
	<thead>
		<tr>
			<td class="cell_header">&nbsp;</td>
			<td class="cell_header">&nbsp;</td>
			<td class="cell_header cell_center" colspan="3"><%=apstrMeisaiDataTokei(P_CON_POS_JIKAN1_NM,0)%>（ＩＮ）</td>
			<td class="cell_header cell_center" colspan="3"><%=apstrMeisaiDataTokei(P_CON_POS_JIKAN1_NM,0)%>（ＯＵＴ）</td>
			<td class="cell_header cell_center" colspan="3"><%=apstrMeisaiDataTokei(P_CON_POS_JIKAN2_NM,0)%>（ＩＮ）</td>
			<td class="cell_header cell_center" colspan="3"><%=apstrMeisaiDataTokei(P_CON_POS_JIKAN2_NM,0)%>（ＯＵＴ）</td>
			<td class="cell_header cell_center" colspan="3"><%=apstrMeisaiDataTokei(P_CON_POS_JIKAN3_NM,0)%>（ＩＮ）</td>
			<td class="cell_header cell_center" colspan="3"><%=apstrMeisaiDataTokei(P_CON_POS_JIKAN3_NM,0)%>（ＯＵＴ）</td>
			<td class="cell_header cell_center" colspan="3">合計</td>
			<td class="cell_header cell_center" colspan="4">客単価</td>
			<td class="cell_header cell_center" colspan="2">ＩＮ</td>
			<td class="cell_header cell_center" colspan="2">ＯＵＴ</td>
		<tr>
			<td class="cell_header cell_center">日</td>
			<td class="cell_header cell_center">曜</td>
			<!-- 時間帯1～3(IN/OUT) -->
<%
	For xIdy = 1 To 3
		For xIdx = 1 To 2
%>
			<td class="cell_header cell_center">皿数</td>
			<td class="cell_header cell_center">客数</td>
			<td class="cell_header cell_center">金額</td>
<%
		Next
	Next
%>
			<!-- 合計 -->
			<td class="cell_header cell_center">皿数</td>
			<td class="cell_header cell_center">客数</td>
			<td class="cell_header cell_center">金額</td>
			<!-- 客単価 -->
			<td class="cell_header cell_center"><%=apstrMeisaiDataTokei(P_CON_POS_JIKAN1_NM,0)%></td>
			<td class="cell_header cell_center"><%=apstrMeisaiDataTokei(P_CON_POS_JIKAN2_NM,0)%></td>
			<td class="cell_header cell_center"><%=apstrMeisaiDataTokei(P_CON_POS_JIKAN3_NM,0)%></td>
			<td class="cell_header cell_center">トータル</td>
			<!-- IN/OUT -->
<%
	For xIdx = 1 To 2
%>
			<td class="cell_header cell_center">％</td>
			<td class="cell_header cell_center">金額</td>
<%
	Next
%>
		</tr>
	</thead>
	<tbody>
<%For xIdx = 0 To Ubound(apstrMeisaiDataTokei,2)
	If apstrMeisaiDataTokei(P_CON_POS_HIDUKE,xIdx) <> "合計" Then%>
		<tr>
			<td class="cell_center" nowrap><%= Right(apstrMeisaiDataTokei(P_CON_POS_HIDUKE,xIdx), 2)%></td>
			<td class="cell_center" nowrap><%= apstrMeisaiDataTokei(P_CON_POS_YOUBI,xIdx) %></td>
			<!-- 時間帯1(IN) -->
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN1_NM+1,xIdx),0,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN1_NM+2,xIdx),0,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN1_NM+3,xIdx),0,-1,0,-1) %></td>
			<!-- 時間帯1(OUT) -->
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN1_NM+4,xIdx),0,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN1_NM+5,xIdx),0,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN1_NM+6,xIdx),0,-1,0,-1) %></td>
			<!-- 時間帯2(IN) -->
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN2_NM+1,xIdx),0,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN2_NM+2,xIdx),0,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN2_NM+3,xIdx),0,-1,0,-1) %></td>
			<!-- 時間帯2(OUT) -->
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN2_NM+4,xIdx),0,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN2_NM+5,xIdx),0,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN2_NM+6,xIdx),0,-1,0,-1) %></td>
			<!-- 時間帯3(IN) -->
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN3_NM+1,xIdx),0,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN3_NM+2,xIdx),0,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN3_NM+3,xIdx),0,-1,0,-1) %></td>
			<!-- 時間帯3(OUT) -->
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN3_NM+4,xIdx),0,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN3_NM+5,xIdx),0,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN3_NM+6,xIdx),0,-1,0,-1) %></td>
			<!-- 合計 -->
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_TOTAL+0,xIdx),0,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_TOTAL+1,xIdx),0,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_TOTAL+2,xIdx),0,-1,0,-1) %></td>
			<!-- 客単価 -->
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_KYAKU_TANKA+0,xIdx),0,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_KYAKU_TANKA+1,xIdx),0,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_KYAKU_TANKA+2,xIdx),0,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_KYAKU_TANKA+3,xIdx),0,-1,0,-1) %></td>
			<!-- IN -->
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_IN+0,xIdx),1,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_IN+1,xIdx),0,-1,0,-1) %></td>
			<!-- OUT -->
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_OUT+0,xIdx),1,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_OUT+1,xIdx),0,-1,0,-1) %></td>
		</tr>
<%	Else%>
	</tbody>
	<tfoot>
		<tr>
			<td class="cell_header cell_center" colspan="2">合計</td>
			<!-- 時間帯1(IN) -->
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN1_NM+1,xIdx),0,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN1_NM+2,xIdx),0,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN1_NM+3,xIdx),0,-1,0,-1) %></td>
			<!-- 時間帯1(OUT) -->
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN1_NM+4,xIdx),0,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN1_NM+5,xIdx),0,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN1_NM+6,xIdx),0,-1,0,-1) %></td>
			<!-- 時間帯2(IN) -->
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN2_NM+1,xIdx),0,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN2_NM+2,xIdx),0,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN2_NM+3,xIdx),0,-1,0,-1) %></td>
			<!-- 時間帯2(OUT) -->
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN2_NM+4,xIdx),0,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN2_NM+5,xIdx),0,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN2_NM+6,xIdx),0,-1,0,-1) %></td>
			<!-- 時間帯3(IN) -->
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN3_NM+1,xIdx),0,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN3_NM+2,xIdx),0,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN3_NM+3,xIdx),0,-1,0,-1) %></td>
			<!-- 時間帯3(OUT) -->
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN3_NM+4,xIdx),0,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN3_NM+5,xIdx),0,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_JIKAN3_NM+6,xIdx),0,-1,0,-1) %></td>
			<!-- 合計 -->
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_TOTAL+0,xIdx),0,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_TOTAL+1,xIdx),0,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_TOTAL+2,xIdx),0,-1,0,-1) %></td>
			<!-- 客単価 -->
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_KYAKU_TANKA+0,xIdx),0,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_KYAKU_TANKA+1,xIdx),0,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_KYAKU_TANKA+2,xIdx),0,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_KYAKU_TANKA+3,xIdx),0,-1,0,-1) %></td>
			<!-- IN -->
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_IN+0,xIdx),1,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_IN+1,xIdx),0,-1,0,-1) %></td>
			<!-- OUT -->
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_OUT+0,xIdx),1,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokei(P_CON_POS_OUT+1,xIdx),0,-1,0,-1) %></td>
		</tr>
	</tfoot>
<%	'対象日のｾｯﾄ
	xTaishoubi = ""
	xTaishoubi = xTaishoubi & CStr(apintYear) & "年" & CStr(apintMonth) & "月度　"
	xTaishoubi = xTaishoubi & Left(apstrMeisaiDataTokei(P_CON_POS_TAISYOUBI_F,xIdx),4) & "年"
	xTaishoubi = xTaishoubi & Mid(apstrMeisaiDataTokei(P_CON_POS_TAISYOUBI_F,xIdx),6,2) & "月"
	xTaishoubi = xTaishoubi & Right(apstrMeisaiDataTokei(P_CON_POS_TAISYOUBI_F,xIdx),2) & "日"
	xTaishoubi = xTaishoubi & " ～ "
	xTaishoubi = xTaishoubi & Left(apstrMeisaiDataTokei(P_CON_POS_TAISYOUBI_T,xIdx),4) & "年"
	xTaishoubi = xTaishoubi & Mid(apstrMeisaiDataTokei(P_CON_POS_TAISYOUBI_T,xIdx),6,2) & "月"
	xTaishoubi = xTaishoubi & Right(apstrMeisaiDataTokei(P_CON_POS_TAISYOUBI_T,xIdx),2) & "日"
	End If
  Next%>
</table>
<%
	End If

	'出力種類がパターン２、もしくは両方の場合
	If apintOutputType = P_CON_OUTPUTTYPE_PTN2 Or apintOutputType = P_CON_OUTPUTTYPE_BOTH Then
		xTableWidth = P_CON_WIDTH_HIDUKE + P_CON_WIDTH_YOUBI + _
			          P_CON_WIDTH_AVG * 4 * 6
%>
<h2 id="ptn2"></h2>
<table width="620px">
	<tr>
		<td class="cell_left">■出力種類：パターン２</td>
<%
	If apintOutputType = P_CON_OUTPUTTYPE_BOTH Then
%>
		<td class="cell_right"><a href="#top">▲ページ先頭へ戻る</a></td>
<%
	End If
%>
	</tr>
</table>
<!-- 明細 -->
<table class="tbl_radius tbl_shadow tbl_center tableMeisai" width="<%=xTableWidth%>px" style="margin:5px;">
<colgroup>
	<col width="<%=P_CON_WIDTH_HIDUKE%>px" nowrap>			<%'日%>
	<col width="<%=P_CON_WIDTH_YOUBI%>px" nowrap>			<%'曜%>
	<!-- 時間帯1～3(IN/OUT) -->
<%
	For xIdy = 1 To 6
		For xIdx = 1 To 4
%>
	<col width="<%=P_CON_WIDTH_AVG%>px" nowrap>				<%'時間帯1/時間帯2/時間帯3/TOTAL 平均%>
<%
		Next
	Next
%>
</colgroup>
	<thead>
		<tr>
			<td class="cell_header">&nbsp;</td>
			<td class="cell_header">&nbsp;</td>
			<td class="cell_header cell_center" colspan="4">一人当たり平均客単価（ＩＮ）</td>
			<td class="cell_header cell_center" colspan="4">一人当たり平均客単価（ＯＵＴ）</td>
			<td class="cell_header cell_center" colspan="4">一人当たり平均皿数（ＩＮ）</td>
			<td class="cell_header cell_center" colspan="4">一人当たり平均皿数（ＯＵＴ）</td>
			<td class="cell_header cell_center" colspan="4">一人当たり平均皿単価（ＩＮ）</td>
			<td class="cell_header cell_center" colspan="4">一人当たり平均皿単価（ＯＵＴ）</td>
		<tr>
			<td class="cell_header cell_center">日</td>
			<td class="cell_header cell_center">曜</td>
			<!-- 時間帯1～3(IN/OUT) -->
<%
	For xIdy = 1 To 6
%>
			<td class="cell_header cell_center"><%=apstrMeisaiDataTokeiHeikin(P_CON_POS_JIKAN1_NM,0)%></td>
			<td class="cell_header cell_center"><%=apstrMeisaiDataTokeiHeikin(P_CON_POS_JIKAN1_NM+1,0)%></td>
			<td class="cell_header cell_center"><%=apstrMeisaiDataTokeiHeikin(P_CON_POS_JIKAN1_NM+2,0)%></td>
			<td class="cell_header cell_center">トータル</td>
<%
	Next
%>
		</tr>
	</thead>
	<tbody>
<%For xIdx = 0 To Ubound(apstrMeisaiDataTokeiHeikin,2)
	If apstrMeisaiDataTokeiHeikin(P_CON_POS_HIDUKE,xIdx) <> "合計" Then%>
		<tr>
			<td class="cell_center" nowrap><%= Right(apstrMeisaiDataTokeiHeikin(P_CON_POS_HIDUKE,xIdx), 2)%></td>
			<td class="cell_center" nowrap><%= apstrMeisaiDataTokeiHeikin(P_CON_POS_YOUBI,xIdx) %></td>
			<!-- 平均 時間帯1/時間帯2/時間帯3/TOTAL(IN/OUT) -->
<%
			For xIdy = P_CON_POS_AVG_STA To P_CON_POS_AVG_SARA_STA - 1
%>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokeiHeikin(xIdy,xIdx),0,-1,0,-1) %></td>
<%
			Next
%>
<%
			For xIdy = P_CON_POS_AVG_SARA_STA To P_CON_POS_AVG_SARA_END
%>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokeiHeikin(xIdy,xIdx),1,-1,0,-1) %></td>
<%
			Next
%>
<%
			For xIdy = P_CON_POS_AVG_SARA_END + 1 To P_CON_POS_AVG_END
%>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiDataTokeiHeikin(xIdy,xIdx),0,-1,0,-1) %></td>
<%
			Next
%>
		</tr>
<%	Else%>
	</tbody>
	<tfoot>
		<tr>
			<td class="cell_header cell_center" colspan="2">合計</td>
<%
			For xIdy = P_CON_POS_AVG_STA To P_CON_POS_AVG_SARA_STA - 1
%>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokeiHeikin(xIdy,xIdx),0,-1,0,-1) %></td>
<%
			Next
%>
<%
			For xIdy = P_CON_POS_AVG_SARA_STA To P_CON_POS_AVG_SARA_END
%>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokeiHeikin(xIdy,xIdx),1,-1,0,-1) %></td>
<%
			Next
%>
<%
			For xIdy = P_CON_POS_AVG_SARA_END + 1 To P_CON_POS_AVG_END
%>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiDataTokeiHeikin(xIdy,xIdx),0,-1,0,-1) %></td>
<%
			Next
%>
		</tr>
	</tfoot>
<%	'対象日のｾｯﾄ
	xTaishoubi = ""
	xTaishoubi = xTaishoubi & CStr(apintYear) & "年" & CStr(apintMonth) & "月度　"
	xTaishoubi = xTaishoubi & Left(apstrMeisaiDataTokeiHeikin(P_CON_POS_AVG_TAISYOUBI_F,xIdx),4) & "年"
	xTaishoubi = xTaishoubi & Mid(apstrMeisaiDataTokeiHeikin(P_CON_POS_AVG_TAISYOUBI_F,xIdx),6,2) & "月"
	xTaishoubi = xTaishoubi & Right(apstrMeisaiDataTokeiHeikin(P_CON_POS_AVG_TAISYOUBI_F,xIdx),2) & "日"
	xTaishoubi = xTaishoubi & " ～ "
	xTaishoubi = xTaishoubi & Left(apstrMeisaiDataTokeiHeikin(P_CON_POS_AVG_TAISYOUBI_T,xIdx),4) & "年"
	xTaishoubi = xTaishoubi & Mid(apstrMeisaiDataTokeiHeikin(P_CON_POS_AVG_TAISYOUBI_T,xIdx),6,2) & "月"
	xTaishoubi = xTaishoubi & Right(apstrMeisaiDataTokeiHeikin(P_CON_POS_AVG_TAISYOUBI_T,xIdx),2) & "日"
	End If
  Next%>
</table>

<%
	End If
%>

<script Language="JavaScript">
<!--
    $(function () {
        //明細に交互に色を付ける
        $('.tableMeisai tbody tr:even td').addClass("cell_field_odd");
        $('.tableMeisai tbody tr:odd td').addClass("cell_field_even");
		
		$("#taishoubi").text('<%=xTaishoubi%>');
		$("#taishoubi_past").text('<%=xTaishoubiPast%>');

		//ｽｸﾛｰﾙされないﾊﾞｸﾞ対応
		$("#divMeisai_meisai").hide();
		$("#divMeisai_meisai").show();
	})

//-->
</script>
<%
End Sub
%>

<%
Function afInsertWkDataSummaryTokei()
'************************************************************************
'*  関数名　　　: Function afInsertWkDataSummaryTokei()
'*  機能概要　　: WKデータ作成(総合計)
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　    : Rev 13.3.6 新規作成 by 福岡
'************************************************************************
Dim xSql
	
	afInsertWkDataSummaryTokei = False

On Error Resume Next
	
	xSql = ""
	xSql = xSql & "INSERT INTO SVA_売上統計INOUT"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 企業名称R"
	xSql = xSql & "     ,日"
	xSql = xSql & "     ,曜"
	xSql = xSql & "     ,時間帯1名称"
	xSql = xSql & "     ,時間帯1IN_皿数"
	xSql = xSql & "     ,時間帯1IN_客数"
	xSql = xSql & "     ,時間帯1IN_金額"
	xSql = xSql & "     ,時間帯1OUT_皿数"
	xSql = xSql & "     ,時間帯1OUT_客数"
	xSql = xSql & "     ,時間帯1OUT_金額"
	xSql = xSql & "     ,時間帯2名称"
	xSql = xSql & "     ,時間帯2IN_皿数"
	xSql = xSql & "     ,時間帯2IN_客数"
	xSql = xSql & "     ,時間帯2IN_金額"
	xSql = xSql & "     ,時間帯2OUT_皿数"
	xSql = xSql & "     ,時間帯2OUT_客数"
	xSql = xSql & "     ,時間帯2OUT_金額"
	xSql = xSql & "     ,時間帯3名称"
	xSql = xSql & "     ,時間帯3IN_皿数"
	xSql = xSql & "     ,時間帯3IN_客数"
	xSql = xSql & "     ,時間帯3IN_金額"
	xSql = xSql & "     ,時間帯3OUT_皿数"
	xSql = xSql & "     ,時間帯3OUT_客数"
	xSql = xSql & "     ,時間帯3OUT_金額"
	xSql = xSql & "     ,合計_皿数"
	xSql = xSql & "     ,合計_客数"
	xSql = xSql & "     ,合計_金額"
	xSql = xSql & "     ,IN合計_皿数"
	xSql = xSql & "     ,IN合計_客数"
	xSql = xSql & "     ,IN合計_金額"
	xSql = xSql & "     ,OUT合計_皿数"
	xSql = xSql & "     ,OUT合計_客数"
	xSql = xSql & "     ,OUT合計_金額"
	xSql = xSql & "     ,時間帯1名称_半角"
	xSql = xSql & "     ,時間帯2名称_半角"
	xSql = xSql & "     ,時間帯3名称_半角"
	xSql = xSql & "     ,対象日) "
	xSql = xSql & "SELECT SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 99999999"
	'店舗名に『総合計』表示
	xSql = xSql & "     , 99999"
	xSql = xSql & "     , ''"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	'企業Rを非表示
	xSql = xSql & "     , ''"
	xSql = xSql & "     ,日"
	xSql = xSql & "     ,曜"
	xSql = xSql & "     ,時間帯1名称"
	xSql = xSql & "     ,SUM(時間帯1IN_皿数)"
	xSql = xSql & "     ,SUM(時間帯1IN_客数)"
	xSql = xSql & "     ,SUM(時間帯1IN_金額)"
	xSql = xSql & "     ,SUM(時間帯1OUT_皿数)"
	xSql = xSql & "     ,SUM(時間帯1OUT_客数)"
	xSql = xSql & "     ,SUM(時間帯1OUT_金額)"
	xSql = xSql & "     ,時間帯2名称"
	xSql = xSql & "     ,SUM(時間帯2IN_皿数)"
	xSql = xSql & "     ,SUM(時間帯2IN_客数)"
	xSql = xSql & "     ,SUM(時間帯2IN_金額)"
	xSql = xSql & "     ,SUM(時間帯2OUT_皿数)"
	xSql = xSql & "     ,SUM(時間帯2OUT_客数)"
	xSql = xSql & "     ,SUM(時間帯2OUT_金額)"
	xSql = xSql & "     ,時間帯3名称"
	xSql = xSql & "     ,SUM(時間帯3IN_皿数)"
	xSql = xSql & "     ,SUM(時間帯3IN_客数)"
	xSql = xSql & "     ,SUM(時間帯3IN_金額)"
	xSql = xSql & "     ,SUM(時間帯3OUT_皿数)"
	xSql = xSql & "     ,SUM(時間帯3OUT_客数)"
	xSql = xSql & "     ,SUM(時間帯3OUT_金額)"
	xSql = xSql & "     ,SUM(合計_皿数)"
	xSql = xSql & "     ,SUM(合計_客数)"
	xSql = xSql & "     ,SUM(合計_金額)"
	xSql = xSql & "     ,SUM(IN合計_皿数)"
	xSql = xSql & "     ,SUM(IN合計_客数)"
	xSql = xSql & "     ,SUM(IN合計_金額)"
	xSql = xSql & "     ,SUM(OUT合計_皿数)"
	xSql = xSql & "     ,SUM(OUT合計_客数)"
	xSql = xSql & "     ,SUM(OUT合計_金額)"
	xSql = xSql & "     ,時間帯1名称_半角"
	xSql = xSql & "     ,時間帯2名称_半角"
	xSql = xSql & "     ,時間帯3名称_半角"
	xSql = xSql & "     ,対象日 "
	xSql = xSql & "  FROM SVA_売上統計INOUT"
	xSql = xSql & " WHERE SESSIONID = '" & SESSION.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrCreateDate & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 日"
	xSql = xSql & "     , 曜"
	xSql = xSql & "     , 時間帯1名称"
	xSql = xSql & "     , 時間帯2名称"
	xSql = xSql & "     , 時間帯3名称"
	xSql = xSql & "     , 時間帯1名称_半角"
	xSql = xSql & "     , 時間帯2名称_半角"
	xSql = xSql & "     , 時間帯3名称_半角"
	xSql = xSql & "     , 対象日"
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertWkDataSummaryTokei(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		Exit Function
	End If

	'構成比の算出
	xSql = ""
	xSql = xSql & "UPDATE SVA_売上統計INOUT"
	xSql = xSql & "   SET IN合計_金額構成比  = CASE WHEN 合計_金額 = 0 THEN 0 ELSE Round((IN合計_金額 / 合計_金額), 4) * 100 END"
	xSql = xSql & "     , OUT合計_金額構成比 = CASE WHEN 合計_金額 = 0 THEN 0 ELSE Round((OUT合計_金額 / 合計_金額), 4) * 100 END"
	xSql = xSql & " WHERE SESSIONID = '" & SESSION.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrCreateDate & "'"
	xSql = xSql & "   AND 企業CD    = 99999999"
	xSql = xSql & "   AND 店舗CD    = 99999"
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afInsertWkDataSummaryTokei(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = 99
		Exit Function
	End If

	afInsertWkDataSummaryTokei = True

End Function
%>

<%
Function afOpenReportTokei()
'************************************************************************
'*  関数名　　　: Function afOpenReportTokei()
'*  機能概要　　: 帳票表示
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　    : Rev 13.3.6 新規作成 by 福岡
'************************************************************************
Dim xSql
Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afOpenReportTokei = False
	
	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー"
	xSql = xSql & "     ,CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE 企業CD END AS SORT企業CD"
	xSql = xSql & "  FROM SVA_売上統計INOUT"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrCreateDate & "'"
	If Cstr(apstrPhase) = P_CON_PHASE_PDFSELECT Then
		'選択ﾃﾞｰﾀ出力ﾎﾞﾀﾝ押下時
		xSql = xSql & "    AND 企業CD = " & Clng(Left(apstrMeisaiTenpoCd,8))
		xSql = xSql & "    AND 店舗CD = " & Clng(Right(apstrMeisaiTenpoCd,5))
	ElseIf Cstr(apintSyuturyoku) = "1" Then
		'表示内容で「総合計」を選択した場合
		xSql = xSql & "    AND 店舗CD = 99999"
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       SORT企業CD"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
		'ｴﾗｰ
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afOpenReportTokei(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			apintErrCd = 10
			Exit Function
	End Select
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	Select Case apintOutputType
	Case P_CON_OUTPUTTYPE_PTN1
		xobjSvf.pLayoutFileName = "tara30_1.xml"
	Case P_CON_OUTPUTTYPE_PTN2
		xobjSvf.pLayoutFileName = "tara30_2.xml"
	Case P_CON_OUTPUTTYPE_BOTH
		xobjSvf.pLayoutFileName = "tara30_1&2.xml"
	End Select
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	xobjSvf.AddItemAssign "対象年月"     , apintYear & "年" & apintMonth & "月度"
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, apstrCreateDate)
	End If
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示%>
		<script type="text/javascript">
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
			SubPdfWin = window.open('../tara30/pop_pdf.asp?hidPdfName=<%=fName%>&hidType=1','',jOption)
			
		//-->
		</script>
<%
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afOpenReportTokei = True

End Function
%>

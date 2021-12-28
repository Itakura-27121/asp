<%@ Language=VBScript %>
<%Option Explicit%>
<%
Response.Buffer = True
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : ﾌﾟﾚﾋﾞｭｰ画面作成
'*  備考        : 
'*  更新履歴    : Rev 11.8.4 新規作成 by 神田
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************

Dim fName
Dim bRunSuccess
Dim bHeaderAdded

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="common.asp"-->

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
Dim apintSort			'表示順(1:日順 2:金額順 3:客数順)
Dim apintRuikei			'表示条件(0:日計 1:累計)
Dim apintUriage			'表示条件(1:純売上(税込) , 2:純売上(税抜) , 3:総売上(税込) , 4:総売上(税抜) )
Dim apintDay			'対象期間(1:同日 2:同曜日)
Dim apintYear			'対象期間(年From)
Dim apintMonth			'対象期間(月From)
Dim apintDayPerPage		'グラフ表示
Dim apintSyuturyoku		'出力内容
Dim aplngSelKigyoCd		'選択企業CD
Dim apstrSelTenpoIdx	'選択店舗Index
Dim apstrSelTenpoCd		'選択店舗CD(ｶﾝﾏ編集)
'判断ﾌﾗｸﾞ
Dim apblnFlgOutputSumKigyo		'企業総合計出力ﾌﾗｸﾞ
Dim apblnFlgOutputSum			'総合計出力ﾌﾗｸﾞ
Dim apblnFlgTenpoNoSelect		'店舗選択無しﾌﾗｸﾞ(True:店舗選択無し)
Dim apblnFlgTenpoMultiSelect	'店舗複数選択ﾌﾗｸﾞ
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
Dim apstrDateF_Zen				'対象日FROM(前年)
Dim apstrDateT_Zen				'対象日TO(前年)
Dim apstrSyuCd					'対象日Fromの週CD
Dim apstrSyuSyonichi_Cal		'週初日（暦上）
'ﾙｰﾌﾟ処理用変数
Dim aparrKigyoLoopDataTbl		'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoCSVLoopDataTbl	'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列
Dim apstrLoopKigyoCd			'ﾙｰﾌﾟ処理内企業CD
Dim apstrLoopTenpoCdCSV			'ﾙｰﾌﾟ処理内店舗CDCSV
Dim apintKigyoCdLoopCnt			'企業CDﾙｰﾌﾟの件数

'明細ﾃﾞｰﾀ用変数
Dim apstrMeisaiTenpoList()	'明細店舗ﾘｽﾄﾃﾞｰﾀ
Dim aplngMeisaiTenpoCnt		'明細店舗ﾘｽﾄ総数
Dim apstrMeisaiTenpoCd		'明細部で指定したCD(8桁企業CD + 5桁店舗CD)
Dim apstrMeisaiData()		'明細表示ﾃﾞｰﾀ
Const P_CON_WA_KIGYO_NAME     = 0	'企業名称
Const P_CON_WA_URIAGE         = 1	'売上日
Const P_CON_WA_YOSAN_KYAKU    = 2	'予算客数
Const P_CON_WA_YOSAN_TANKA    = 3	'予算客単価
Const P_CON_WA_YOSAN_KIN      = 4	'予算金額
Const P_CON_WA_JISSEKI_KYAKU  = 5	'実績客数
Const P_CON_WA_YOSAN_HI_KYAKU = 6	'客数予算比
Const P_CON_WA_JISSEKI_TANKA  = 7	'実績客単価
Const P_CON_WA_JISSEKI_KIN    = 8	'実績金額
Const P_CON_WA_YOSAN_HI_KIN   = 9	'金額予算比
Const P_CON_WA_PAST_URIAGE    = 10	'前年売上日
Const P_CON_WA_PAST_KYAKU     = 11	'前年実績客数
Const P_CON_WA_PAST_HI_KYAKU  = 12	'客数前年比
Const P_CON_WA_PAST_TANKA     = 13	'前年客単価
Const P_CON_WA_PAST_KIN       = 14	'前年実績金額
Const P_CON_WA_PAST_HI_KIN    = 15	'金額前年比
Const P_CON_WA_TAISHOU_F      = 16	'対象日F
Const P_CON_WA_TAISHOU_T      = 17	'対象日T
Const P_CON_WA_TAISHOU_PAST_F = 18	'前年対象日F
Const P_CON_WA_TAISHOU_PAST_T = 19	'前年対象日T
Const P_CON_WA_ORDER          = 20	'出力順
Const P_CON_WA_SUMFLG         = 21	'合計ﾌﾗｸﾞ

%>

<%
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
'*  更新履歴　　: Rev 11.8.4 新規作成 by 神田
'************************************************************************
Dim xIdx				'ﾙｰﾌﾟｶｳﾝﾀ
Dim xTempFromDate		'一時保存用変数(対象日From)
Dim xTempEndDate		'一時保存用変数(対象日To)
Dim xSumCount
	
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
	apintFcMode       = CInt(Right(Session("PROCID"),1))
	apstrLogonUserId  = Session("LOGONID")

	apstrPhase      = Request("processing")		'ﾌｪｰｽﾞ
	apintSort       = Request("rdoSort")		'表示順
	apintRuikei     = Request("rdoGokei")		'表示条件(日計・累計)
	apintUriage     = Request("rdoUriage")		'表示条件(純売・総売)
	apintDay        = Request("rdoDay")			'対象期間(同日・同曜日)
	apintYear       = Request("TaisyoYearFrom")	'対象期間(年)
	apintMonth      = Request("TaisyoMonthFrom")'対象期間(月)
	apintDayPerPage = Request("selDayPerPage")	'グラフ表示
	apintSyuturyoku = Request("rdoShuturyoku")	'出力内容
	aplngSelKigyoCd  = Request("selKigyo")		'選択企業CD
	apstrSelTenpoIdx = Replace(CStr(Request("selTenpo")), " ", "")	'選択店舗Index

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

			'ﾜｰｸﾃﾞｰﾀを取得
			If afGetMeisaiData() = False Then
				Call asMakeErrorHtml()
				Exit Sub
			End If
	
			'明細HTML生成
			Call asCreateHtml_Meisai()
			Exit Sub

		'*** 出力ﾎﾞﾀﾝ押下時 ***
		Case P_CON_PHASE_PDFALL , P_CON_PHASE_PDFSELECT
			If afOpenReport() = False Then
				Call asMakeErrorHtml()
				Exit Sub
			End If
			Exit Sub
    End Select


	'DrillDown用関数の読込
	Call asMakeDrillDownJavaScript()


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
		
			'前年対象期間
			Call asGetHiduke_LastYear()
			
			'ワークデータ作成
			If afInsertWkData() = False Then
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
	'　グラフデータ・合計データ出力処理
	'----------------------------------------------
	If Cstr(apstrPhase) = P_CON_PHASE_GRAPH Then
	'『ｸﾞﾗﾌ』押下時、グラフ用データの出力
		'ｸﾞﾗﾌ(総合計)が出力可能か、判断する
		xSumCount = afJudgeGoukeiOutput()
		Select Case xSumCount
			Case SQL_NG
			'ｴﾗｰ
				Call asMakeErrorHtml()
				Exit Sub
			Case SQL_DATA_NONE
			'ｸﾞﾗﾌ(総合計)ﾃﾞｰﾀ無し
				apintErrCd = 10
				Call asMakeErrorHtml()
				Exit Sub
			Case Else
			'出力対象企業が一つだけ、または複数でも企業計出力が可能な場合のみデータを作成
				If xSumCount > 1 Then
				'ｸﾞﾗﾌ(総合計)出力不可
					apintErrCd = 11
					Call asMakeErrorHtml()
					Exit Sub
				Else
				'ｸﾞﾗﾌ(総合計)出力可能
					If afInsertWkData_Graph() = False Then
						Call asMakeErrorHtml()
						Exit Sub
					End If
				End If
		End Select
	Else
	'『検索』『ﾌﾟﾚﾋﾞｭｰ』押下時、総合計を作成
		'総合計出力ﾌﾗｸﾞがTrueの場合
		If apblnFlgOutputSum = True Then
			'総合計が出力可能か、判断する
			xSumCount = afJudgeGoukeiOutput()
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
					'総合計出力不可
						'出力内容が「総合計」の場合、ｴﾗｰﾒｯｾｰｼﾞ表示
						If Cstr(apintSyuturyoku) = "1" Then
							apintErrCd = 11
							Call asMakeErrorHtml()
							Exit Sub
						End If
					Else
					'総合計出力可能
						'総合計を作成
						If afInsertWkDataSummary() = False Then
							Call asMakeErrorHtml()
							Exit Sub
						End If
					End If
			End Select
		End If
	End If
	
	
	'----------------------------------------------
	'　画面表示 Or PDF出力処理
	'----------------------------------------------
	Select Case Cstr(apstrPhase)
		Case P_CON_PHASE_SEARCH
		'検索条件HTML作成
			
			'明細店舗ﾘｽﾄを取得
			If afGetMeisaiTenpoList() = False Then
				Call asMakeErrorHtml()
				Exit Sub
			End If
			
			'条件HTML作成
		    Call asCreateHtml_Jouken()

		Case P_CON_PHASE_PREVIEW
		'ﾌﾟﾚﾋﾞｭｰ表示処理
			If afOpenReport() = False Then
				Call asMakeErrorHtml()
				Exit Sub
		    End If

		Case P_CON_PHASE_GRAPH
		'ｸﾞﾗﾌ表示処理
			If afOpenGraph() = False Then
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
'*  更新履歴　　: Rev 11.8.4 新規作成 by 神田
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
'*  更新履歴　　: Rev 11.8.4 新規作成 by 神田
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
		Case P_CON_SEE,P_CON_SOR
			'★ｼﾞｰ/ｻﾞｰ機能
			If xstrReqSelKigyoCSV <> "0" Then
				'企業選択が有る場合
				xSql = xSql & "  AND M_企業.企業CD = " & xstrReqSelKigyoCSV
			End If
			xSql = xSql & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
			xSql = xSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & xstrReqSelTenpoCSV & ")"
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
'*  更新履歴　　: Rev 11.8.4 新規作成 by 神田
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
'*  更新履歴　　: Rev 11.8.4 新規作成 by 神田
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
Sub asGetHiduke_LastYear()
'************************************************************************
'*  関数名　　　: Sub asGetHiduke_LastYear()
'*  機能概要　　: 前年対象期間取得
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.8.4 新規作成 by 神田
'************************************************************************
Dim xintSyoYobi		'初曜日
Dim xintSyuSyonichi	'初日
Dim xIdx 			'ﾙｰﾌﾟｶｳﾝﾀ
Dim xintLastYear	'前年（年4桁）
Dim xlngSyuFromNum	'比較週の初日
Dim xlngSyuToNum	'比較週の最終日
Dim xlngTaisyoNum	'対象日Fromを数値化したもの
Dim xstrY
Dim xstrM
Dim xstrD
Dim xintYear

	'対象年
	If (CLng(DatePart("yyyy",apstrDateF) & Right("00" & DatePart("m",apstrDateF),2) & Right("00" & DatePart("d",apstrDateF),2)) _
			< CLng(DatePart("yyyy",apstrDateF) & Left(apstrSyu_Syonichi,2) & Right(apstrSyu_Syonichi,2))) Then
		xintYear = Left(apstrDateF,4) - 1
	Else
		xintYear = Left(apstrDateF,4)
	End If

	'----------------------------------------------------------------------------
	' 翌年の第1週目の初日を取得
	'----------------------------------------------------------------------------
	xintSyoYobi = Weekday(xintYear+1 & "/" & apstrSyu_Syonichi)

	'第1週の開始日を求める
	If CInt(apintSyu_Yobi) = xintSyoYobi Then
		'週初曜日=週初日の曜日区分の場合、週初日が開始日に
		xstrY = xintYear+1
		xstrM = Left(apstrSyu_Syonichi,2)
		xstrD = Right(apstrSyu_Syonichi,2)
	Else
		'<>の場合、週初曜日の日付を開始日に
		If CInt(apintSyu_Yobi) < xintSyoYobi Then
			'週初曜日<週初日の曜日区分の場合
			xstrY = DatePart("yyyy",DateAdd("d",(xintSyoYobi-CInt(apintSyu_Yobi))*-1,xintYear+1 & "/" & apstrSyu_Syonichi))
			xstrM = Right("00" & DatePart("m",DateAdd("d",(xintSyoYobi-CInt(apintSyu_Yobi))*-1,xintYear+1 & "/" & apstrSyu_Syonichi)),2)
			xstrD = Right("00" & DatePart("d",DateAdd("d",(xintSyoYobi-CInt(apintSyu_Yobi))*-1,xintYear+1 & "/" & apstrSyu_Syonichi)),2)
		Else
			'週初曜日>週初日の曜日区分の場合
			xstrY = DatePart("yyyy",DateAdd("d",(xintSyoYobi+(7-CInt(apintSyu_Yobi)))*-1,xintYear+1 & "/" & apstrSyu_Syonichi))
			xstrM = Right("00" & DatePart("m",DateAdd("d",(xintSyoYobi+(7-CInt(apintSyu_Yobi)))*-1,xintYear+1 & "/" & apstrSyu_Syonichi)),2)
			xstrD = Right("00" & DatePart("d",DateAdd("d",(xintSyoYobi+(7-CInt(apintSyu_Yobi)))*-1,xintYear+1 & "/" & apstrSyu_Syonichi)),2)
		End If
	End If
	apstrSyuSyonichi_Cal = xstrY & "/" & xstrM & "/" & xstrD

	'----------------------------------------------------------------------------
	' 第1週目の初日を取得
	'----------------------------------------------------------------------------
	xintSyoYobi = Weekday(xintYear & "/" & apstrSyu_Syonichi)

	'第1週の開始日を求める
	If CInt(apintSyu_Yobi) = xintSyoYobi Then
		'週初曜日=週初日の曜日区分の場合、週初日が開始日に
		xstrY = xintYear
		xstrM = Left(apstrSyu_Syonichi,2)
		xstrD = Right(apstrSyu_Syonichi,2)
	Else
		'<>の場合、週初曜日の日付を開始日に
		If CInt(apintSyu_Yobi) < xintSyoYobi Then
			'週初曜日<週初日の曜日区分の場合
			xstrY = DatePart("yyyy",DateAdd("d",(xintSyoYobi-CInt(apintSyu_Yobi))*-1,xintYear & "/" & apstrSyu_Syonichi))
			xstrM = Right("00" & DatePart("m",DateAdd("d",(xintSyoYobi-CInt(apintSyu_Yobi))*-1,xintYear & "/" & apstrSyu_Syonichi)),2)
			xstrD = Right("00" & DatePart("d",DateAdd("d",(xintSyoYobi-CInt(apintSyu_Yobi))*-1,xintYear & "/" & apstrSyu_Syonichi)),2)
		Else
			'週初曜日>週初日の曜日区分の場合
			xstrY = DatePart("yyyy",DateAdd("d",(xintSyoYobi+(7-CInt(apintSyu_Yobi)))*-1,xintYear & "/" & apstrSyu_Syonichi))
			xstrM = Right("00" & DatePart("m",DateAdd("d",(xintSyoYobi+(7-CInt(apintSyu_Yobi)))*-1,xintYear & "/" & apstrSyu_Syonichi)),2)
			xstrD = Right("00" & DatePart("d",DateAdd("d",(xintSyoYobi+(7-CInt(apintSyu_Yobi)))*-1,xintYear & "/" & apstrSyu_Syonichi)),2)
		End If
	End If
	xintSyuSyonichi = xstrY & "/" & xstrM & "/" & xstrD

	'----------------------------------------------------------------------------
	' 対象日FROMの週CDを求める
	'----------------------------------------------------------------------------
	For xIdx = 1 To 54
		xlngTaisyoNum = CLng(DatePart("yyyy",apstrDateF) & Right("00" & DatePart("m",apstrDateF),2) & Right("00" & DatePart("d",apstrDateF),2))
		xlngSyuFromNum = CLng(DatePart("yyyy",DateAdd("d",(xIdx-1)*7,xintSyuSyonichi)) & Right("00" & DatePart("m",DateAdd("d",(xIdx-1)*7,xintSyuSyonichi)),2) & Right("00" & DatePart("d",DateAdd("d",(xIdx-1)*7,xintSyuSyonichi)),2))
		xlngSyuToNum = CLng(DatePart("yyyy",DateAdd("d",(xIdx)*7,xintSyuSyonichi)) & Right("00" & DatePart("m",DateAdd("d",(xIdx)*7,xintSyuSyonichi)),2) & Right("00" & DatePart("d",DateAdd("d",(xIdx)*7,xintSyuSyonichi)),2))
		If (xlngTaisyoNum >= xlngSyuFromNum And _
		    xlngTaisyoNum < xlngSyuToNum) Then
			apstrSyuCd = Right("00" & xIdx,2)
		    Exit For
		End If
	Next
	
	'----------------------------------------------------------------------------
	' 前年の第1週目の初日を取得
	'----------------------------------------------------------------------------
	xintLastYear = xintYear -1
	xintSyoYobi = Weekday(xintLastYear & "/" & apstrSyu_Syonichi)

	'対象期間の開始日を求める
	If CInt(apintSyu_Yobi) = xintSyoYobi Then
		'週初曜日=週初日の曜日区分の場合、週初日が開始日に
		xstrY = xintLastYear
		xstrM = Left(apstrSyu_Syonichi,2)
		xstrD = Right(apstrSyu_Syonichi,2)
	Else
		'<>の場合、週初曜日の日付を開始日に
		If CInt(apintSyu_Yobi) < xintSyoYobi Then
			'週初曜日<週初日の曜日区分の場合
			xstrY = DatePart("yyyy",DateAdd("d",(xintSyoYobi-CInt(apintSyu_Yobi))*-1,xintLastYear & "/" & apstrSyu_Syonichi))
			xstrM = Right("00" & DatePart("m",DateAdd("d",(xintSyoYobi-CInt(apintSyu_Yobi))*-1,xintLastYear & "/" & apstrSyu_Syonichi)),2)
			xstrD = Right("00" & DatePart("d",DateAdd("d",(xintSyoYobi-CInt(apintSyu_Yobi))*-1,xintLastYear & "/" & apstrSyu_Syonichi)),2)
		Else
			'週初曜日>週初日の曜日区分の場合
			xstrY = DatePart("yyyy",DateAdd("d",(xintSyoYobi+(7-CInt(apintSyu_Yobi)))*-1,xintLastYear & "/" & apstrSyu_Syonichi))
			xstrM = Right("00" & DatePart("m",DateAdd("d",(xintSyoYobi+(7-CInt(apintSyu_Yobi)))*-1,xintLastYear & "/" & apstrSyu_Syonichi)),2)
			xstrD = Right("00" & DatePart("d",DateAdd("d",(xintSyoYobi+(7-CInt(apintSyu_Yobi)))*-1,xintLastYear & "/" & apstrSyu_Syonichi)),2)
		End If
	End If
	xintSyuSyonichi = xstrY & "/" & xstrM & "/" & xstrD
	
	'----------------------------------------------------------------------------
	' 対象日FROMの週CDと曜日区分より前年の対象期間を求める
	'----------------------------------------------------------------------------
	xintSyuSyonichi = DateAdd("ww",CInt(apstrSyuCd)-1,xintSyuSyonichi)
	For xIdx = 0 To 6
		If Weekday(DateAdd("d",xIdx,xintSyuSyonichi)) = Weekday(apstrDateF) Then
			'前年対象期間From
			apstrDateF_Zen = DatePart("yyyy",DateAdd("d",xIdx,xintSyuSyonichi)) & "/" & _
							 Right("00" & DatePart("m",DateAdd("d",xIdx,xintSyuSyonichi)),2) & "/" & _
							 Right("00" & DatePart("d",DateAdd("d",xIdx,xintSyuSyonichi)),2) 
			Exit For
		End If
	Next

	'前年対象期間To
	apstrDateT_Zen = DatePart("yyyy",DateAdd("d",DateDiff("d",apstrDateF,apstrDateT),apstrDateF_Zen)) & "/" & _
					 Right("00" & DatePart("m",DateAdd("d",DateDiff("d",apstrDateF,apstrDateT),apstrDateF_Zen)),2) & "/" & _
					 Right("00" & DatePart("d",DateAdd("d",DateDiff("d",apstrDateF,apstrDateT),apstrDateF_Zen)),2)
	
	If (DateDiff("d",apstrDateF,DateAdd("yyyy",1,apstrDateF_Zen)) >= 4 Or _
			DateDiff("d",apstrDateF,DateAdd("yyyy",1,apstrDateF_Zen)) <= -4) Then
		If apstrDateF > apstrDateF_Zen Then
			apstrDateF_Zen = DateAdd("d",7,apstrDateF_Zen)
			apstrDateT_Zen = DateAdd("d",7,apstrDateT_Zen)
		Else
			apstrDateF_Zen = DateAdd("d",-7,apstrDateF_Zen)
			apstrDateT_Zen = DateAdd("d",-7,apstrDateT_Zen)
		End If
	End If
	
	Dim lngYear
	Dim lngMonth
	If Cstr(apintDay) = "1" Then
	'同日
		'対象日FROM
		apstrDateF_Zen = Right("0000" & DatePart("yyyy",apstrDateF_Zen),4) & "/" & Right("00" & DatePart("m",apstrDateF_Zen),2) & "/" & Right("00" & DatePart("d",apstrDateF),2)
		'対象日To
		lngYear  = CLng(DatePart("yyyy",DateAdd("m",1,apstrDateF_Zen)))
		lngMonth = DatePart("m",DateAdd("m",1,apstrDateF_Zen))
		apstrDateT_Zen = lngYear & "/" & lngMonth & "/" & Right("00" & DatePart("d",apstrDateF),2)
	Else
	'同曜日
		'対象日FROM
		apstrDateF_Zen = Right("0000" & DatePart("yyyy",apstrDateF_Zen),4) & "/" & Right("00" & DatePart("m",apstrDateF_Zen),2) & "/" & Right("00" & DatePart("d",apstrDateF_Zen),2)
		'対象日To
		lngYear  = CLng(DatePart("yyyy",DateAdd("m",1,apstrDateF_Zen)))
		lngMonth = DatePart("m",DateAdd("m",1,apstrDateF_Zen))
		apstrDateT_Zen = lngYear & "/" & lngMonth & "/" & Right("00" & DatePart("d",apstrDateF_Zen),2)
	End If
	
	apstrDateT_Zen = Format(apstrDateT_Zen,"yyyy/mm/dd")

End Sub
%>

<%
Function afInsertWkData()
'************************************************************************
'*  関数名　　　: Function afInsertWkData()
'*  機能概要　　: WKデータ作成
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.8.4 新規作成 by 神田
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
Dim xJissekiKigyoCd
	
	afInsertWkData = False

On Error Resume Next
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(aplngLogonKigyoCd, apstrTenpoCd, apstrKigyoKbn, "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'ｴﾗｰ
		apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
		Exit Function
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
	xSql = xSql & "               A_日別売上F.企業CD"
	xSql = xSql & "             , A_日別売上F.店舗CD"
	'実績ﾃｰﾌﾞﾙ取得
	xSql = xSql & "          FROM " & cfGetJissekiDataSubQuery("A_日別売上F",apstrDateF,apstrDateT, _
	                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
	                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
	xSql = xSql & "         WHERE A_日別売上F.企業CD =   " & apstrLoopKigyoCd
	xSql = xSql & "           AND A_日別売上F.店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
	xSql = xSql & "           AND A_日別売上F.売上日 >= '" & apstrDateF & "'"
	xSql = xSql & "           AND A_日別売上F.売上日 <= '" & apstrDateT & "'"
	xSql = xSql & "         UNION "
	xSql = xSql & "        SELECT DISTINCT"
	xSql = xSql & "               A_日別売上予算F.企業CD"
	xSql = xSql & "             , A_日別売上予算F.店舗CD"
	xSql = xSql & "          FROM " & cfGetJissekiDataSubQuery("A_日別売上予算F",apstrDateF,apstrDateT, _
	                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
	                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
	xSql = xSql & "         WHERE A_日別売上予算F.企業CD =   " & apstrLoopKigyoCd
	xSql = xSql & "           AND A_日別売上予算F.店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
	xSql = xSql & "           AND A_日別売上予算F.売上日 >= '" & apstrDateF & "'"
	xSql = xSql & "           AND A_日別売上予算F.売上日 <= '" & apstrDateT & "'"
	xSql = xSql & "         UNION "
	xSql = xSql & "        SELECT DISTINCT"
	xSql = xSql & "               A_日別売上F.企業CD"
	xSql = xSql & "             , A_日別売上F.店舗CD"
	xSql = xSql & "          FROM " & cfGetJissekiDataSubQuery("A_日別売上F",apstrDateF_Zen,apstrDateT_Zen, _
	                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
	                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
	xSql = xSql & "         WHERE A_日別売上F.企業CD =   " & apstrLoopKigyoCd
	xSql = xSql & "           AND A_日別売上F.店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
	xSql = xSql & "           AND A_日別売上F.売上日 >= '" & apstrDateF_Zen & "'"
	xSql = xSql & "           AND A_日別売上F.売上日 <= '" & apstrDateT_Zen & "'"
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
			afInsertWkData = True
			Exit Function
	End Select
	
	
	'----------------------------------------------
	'　日付データを作成する
	'----------------------------------------------
	Dim xintTempDateCnt		'対象日数
	Dim xintTempSyuCd		'登録用週CD
	Dim xstrTempDate		'登録用売上日
	Dim xstrTempDate_Zen	'登録用前年売上日
	Dim xintTempWeekCd		'登録用曜日区分
	xintTempDateCnt = DateDiff("d", apstrDateF, apstrDateT)
	xintTempSyuCd = CInt(apstrSyuCd)
	For xIdx = 0 To xintTempDateCnt
		'一時値の設定
		xstrTempDate     = CStr(DateAdd("d", xIdx, apstrDateF))
		xstrTempDate_Zen = CStr(DateAdd("d", xIdx, apstrDateF_Zen))
		xintTempWeekCd   = WeekDay(xstrTempDate)
		If (xIdx <> 0) And (xintTempWeekCd = CInt(apintSyu_Yobi)) Then
			xintTempSyuCd = xintTempSyuCd + 1
		End If
		'実績を持つ店舗分、日付データを作成
		For xJdx = 0 To UBound(xarrJskTenpoTbl, 2)
			'SQL作成
			xSql = ""
			xSql = xSql & "INSERT INTO SVA_日別予算実績表"
			xSql = xSql & "     ( SESSIONID"
			xSql = xSql & "     , 作成日時" 
			xSql = xSql & "     , 企業CD"
			xSql = xSql & "     , 店舗CD"
			xSql = xSql & "     , 店舗名称"
			xSql = xSql & "     , 企業CDL"
			xSql = xSql & "     , 企業名称L"
			xSql = xSql & "     , 企業名称R"
			xSql = xSql & "     , 売上日"
			xSql = xSql & "     , 週CD"
			xSql = xSql & "     , 曜日区分"
			xSql = xSql & "     , 前年売上日"
			xSql = xSql & ") VALUES ("
			xSql = xSql & "       '" & Session.SessionID & "'"
			xSql = xSql & "     , '" & apstrCreateDate & "'"
			xSql = xSql & "     ,  " & xarrJskTenpoTbl(0, xJdx)
			xSql = xSql & "     ,  " & xarrJskTenpoTbl(1, xJdx)
			xSql = xSql & "     , '" & xarrJskTenpoTbl(2, xJdx) & "'"
			If (xarrJskTenpoTbl(3, xJdx) <> "") Then
				xSql = xSql & "     ,  " & xarrJskTenpoTbl(3, xJdx)
				xSql = xSql & "     , '" & xarrJskTenpoTbl(4, xJdx) & "'"
			Else
				xSql = xSql & "     , NULL"
				xSql = xSql & "     , NULL"
			End If
			If (xarrJskTenpoTbl(5, xJdx) <> "") Then
				xSql = xSql & "     , '" & xarrJskTenpoTbl(5, xJdx) & "'"
			Else
				xSql = xSql & "     , NULL"
			End If
			xSql = xSql & "     , '" & xstrTempDate & "'"
			xSql = xSql & "     , '" & Right("00" & CStr(xintTempSyuCd), 2) & "'"
			xSql = xSql & "     ,  " & xintTempWeekCd
			xSql = xSql & "     , '" & xstrTempDate_Zen & "'"
			xSql = xSql & ")"
			'SQL実行
			objConn.EXECUTE xSql
			If err <> 0 Then
				'エラー
			    apintErrCd = 99
				Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				Exit Function
			End If
		Next
	Next
	
	'----------------------------------------------
	'　実績/予算データを登録
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "UPDATE SVA_日別予算実績表"
	xSql = xSql & "   SET 予算客数 = IsNull(WK_実績.予算客数, 0)"
	xSql = xSql & "     , 予算金額 = IsNull(WK_実績.予算金額, 0)"
	xSql = xSql & "     , 実績客数 = IsNull(WK_実績.実績客数, 0)"
	xSql = xSql & "     , 実績金額 = IsNull(WK_実績.実績金額, 0)"
	xSql = xSql & "  FROM SVA_日別予算実績表"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT WK_TBL.企業CD"
	xSql = xSql & "             , WK_TBL.店舗CD"
	xSql = xSql & "             , WK_TBL.売上日"
	xSql = xSql & "             , SUM(WK_TBL.予算客数) AS 予算客数"
	xSql = xSql & "             , SUM(WK_TBL.予算金額) AS 予算金額"
	xSql = xSql & "             , SUM(WK_TBL.実績客数) AS 実績客数"
	xSql = xSql & "             , SUM(WK_TBL.実績金額) AS 実績金額"
	xSql = xSql & "          FROM (SELECT A_日別売上F.企業CD"
	xSql = xSql & "                     , A_日別売上F.店舗CD"
	xSql = xSql & "                     , A_日別売上F.売上日"
	xSql = xSql & "                     , 0 AS 予算客数"
	xSql = xSql & "                     , 0 AS 予算金額"
	xSql = xSql & "                     , A_日別売上F.客数 AS 実績客数"
	Select Case Cstr(apintUriage)
		Case "1"
		'純売上(税込)
			xSql = xSql & "                     , A_日別売上F.純売上 + A_日別売上F.消費税 AS 実績金額"
		Case "2"
		'純売上(税抜)
			xSql = xSql & "                     , A_日別売上F.純売上 AS 実績金額"
		Case "3"
		'総売上(税込)
			xSql = xSql & "                     , A_日別売上F.総売上 + A_日別売上F.消費税 + A_日別売上F.値割引税 AS 実績金額"
		Case "4"
		'総売上(税抜)
			xSql = xSql & "                     , A_日別売上F.総売上 AS 実績金額"
	End Select
	xSql = xSql & "                  FROM " & cfGetJissekiDataSubQuery("A_日別売上F",apstrDateF,apstrDateT, _
	                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
	                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
	xSql = xSql & "                 UNION"
	xSql = xSql & "                SELECT A_日別売上予算F.企業CD"
	xSql = xSql & "                     , A_日別売上予算F.店舗CD"
	xSql = xSql & "                     , A_日別売上予算F.売上日"
	xSql = xSql & "                     , A_日別売上予算F.客数 AS 予算客数"
	xSql = xSql & "                     , A_日別売上予算F.金額 AS 予算金額"
	xSql = xSql & "                     , 0 AS 実績客数"
	xSql = xSql & "                     , 0 AS 実績金額"
	xSql = xSql & "                  FROM " & cfGetJissekiDataSubQuery("A_日別売上予算F",apstrDateF,apstrDateT, _
	                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
	                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
	xSql = xSql & "               ) AS WK_TBL"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               WK_TBL.企業CD"
	xSql = xSql & "             , WK_TBL.店舗CD"
	xSql = xSql & "             , WK_TBL.売上日"
	xSql = xSql & "       ) WK_実績"
	xSql = xSql & "    ON SVA_日別予算実績表.企業CD = WK_実績.企業CD"
	xSql = xSql & "   AND SVA_日別予算実績表.店舗CD = WK_実績.店舗CD"
	xSql = xSql & "   AND SVA_日別予算実績表.売上日 = WK_実績.売上日"
	xSql = xSql & " WHERE SVA_日別予算実績表.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND SVA_日別予算実績表.作成日時  = '" & apstrCreateDate & "'"
	xSql = xSql & "   AND SVA_日別予算実績表.企業CD = " & apstrLoopKigyoCd
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		Exit Function
	End If
	
	
	'----------------------------------------------
	'　出力順データを登録
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "UPDATE SVA_日別予算実績表"
	xSql = xSql & "   SET 出力順 = WK_出力順.出力順"
	xSql = xSql & "  FROM SVA_日別予算実績表"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , 売上日"
	Select Case Cstr(apintSort)
		Case "1"	'売上日順
			xSql = xSql & "     , ROW_NUMBER() OVER (PARTITION BY SESSIONID, 作成日時, 企業CD, 店舗CD ORDER BY 売上日) AS 出力順"
		Case "2"	'金額順
			xSql = xSql & "     , ROW_NUMBER() OVER (PARTITION BY SESSIONID, 作成日時, 企業CD, 店舗CD ORDER BY 実績金額 DESC , 売上日 ASC) AS 出力順"
		Case "3"	'客数順
			xSql = xSql & "     , ROW_NUMBER() OVER (PARTITION BY SESSIONID, 作成日時, 企業CD, 店舗CD ORDER BY 実績客数 DESC , 売上日 ASC) AS 出力順"
	End Select
	xSql = xSql & "          FROM SVA_日別予算実績表"
	xSql = xSql & "         WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "           AND 作成日時  = '" & apstrCreateDate & "'"
	xSql = xSql & "       ) WK_出力順"
	xSql = xSql & "    ON SVA_日別予算実績表.企業CD = WK_出力順.企業CD"
	xSql = xSql & "   AND SVA_日別予算実績表.店舗CD = WK_出力順.店舗CD"
	xSql = xSql & "   AND SVA_日別予算実績表.売上日 = WK_出力順.売上日"
	xSql = xSql & " WHERE SVA_日別予算実績表.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND SVA_日別予算実績表.作成日時  = '" & apstrCreateDate & "'"
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
	'ｴﾗｰ
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		Exit Function
	End If
	
	
	'----------------------------------------------
	'　前年度データを登録
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "UPDATE SVA_日別予算実績表"
	xSql = xSql & "   SET 前年実績客数  = IsNull(A_日別売上F.客数, 0)"
	Select Case Cstr(apintUriage)
		Case "1"
		'純売上(税込)
			xSql = xSql & "     , 前年実績金額  = IsNull( A_日別売上F.純売上 + A_日別売上F.消費税 , 0 )"
		Case "2"
		'純売上(税抜)
			xSql = xSql & "     , 前年実績金額  = IsNull( A_日別売上F.純売上 , 0 )"
		Case "3"
		'総売上(税込)
			xSql = xSql & "     , 前年実績金額  = IsNull( A_日別売上F.総売上 + A_日別売上F.消費税 + A_日別売上F.値割引税 , 0 )"
		Case "4"
		'総売上(税抜)
			xSql = xSql & "     , 前年実績金額  = IsNull( A_日別売上F.総売上 , 0 )"
	End Select
	xSql = xSql & "  FROM SVA_日別予算実績表"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       " & cfGetJissekiDataSubQuery("A_日別売上F",apstrDateF_Zen,apstrDateT_Zen, _
	                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
	                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
	xSql = xSql & "    ON SVA_日別予算実績表.企業CD     = A_日別売上F.企業CD"
	xSql = xSql & "   AND SVA_日別予算実績表.店舗CD     = A_日別売上F.店舗CD"
	xSql = xSql & "   AND SVA_日別予算実績表.前年売上日 = A_日別売上F.売上日"
	xSql = xSql & " WHERE SVA_日別予算実績表.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND SVA_日別予算実績表.作成日時  = '" & apstrCreateDate & "'"
	xSql = xSql & "   AND SVA_日別予算実績表.企業CD = " & apstrLoopKigyoCd
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
	'ｴﾗｰ
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		Exit Function
	End If
	
	
	'----------------------------------------------
	'　累計出力の場合、累計計算を実行
	'----------------------------------------------
	If apintRuikei = 1 Then
		Dim xstrItemNm
		For xIdx = 0 To 5
			Select Case xIdx
				Case 0
					xstrItemNm = "予算客数"
				Case 1
					xstrItemNm = "予算金額"
				Case 2
					xstrItemNm = "実績客数"
				Case 3
					xstrItemNm = "実績金額"
				Case 4
					xstrItemNm = "前年実績客数"
				Case 5
					xstrItemNm = "前年実績金額"
			End Select
			xSql = ""
			xSql = xSql & "UPDATE SVA_日別予算実績表"
			xSql = xSql & "   SET " & xstrItemNm & " = TBL_累計." & xstrItemNm
			xSql = xSql & "  FROM SVA_日別予算実績表"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT SVA_日別予算実績表.SESSIONID"
			xSql = xSql & "             , SVA_日別予算実績表.作成日時"
			xSql = xSql & "             , SVA_日別予算実績表.企業CD"
			xSql = xSql & "             , SVA_日別予算実績表.店舗CD"
			xSql = xSql & "             , SVA_日別予算実績表.売上日"
			xSql = xSql & "             , (SELECT SUM(SVA_日別予算実績表_累計." & xstrItemNm & ")"
			xSql = xSql & "                  FROM SVA_日別予算実績表 SVA_日別予算実績表_累計"
			xSql = xSql & "                 WHERE SVA_日別予算実績表.SESSIONID = SVA_日別予算実績表_累計.SESSIONID"
			xSql = xSql & "                   AND SVA_日別予算実績表.作成日時  = SVA_日別予算実績表_累計.作成日時"
			xSql = xSql & "                   AND SVA_日別予算実績表.企業CD    = SVA_日別予算実績表_累計.企業CD"
			xSql = xSql & "                   AND SVA_日別予算実績表.店舗CD    = SVA_日別予算実績表_累計.店舗CD"
			xSql = xSql & "                   AND SVA_日別予算実績表.出力順   >= SVA_日別予算実績表_累計.出力順"
			xSql = xSql & "                ) AS " & xstrItemNm
			xSql = xSql & "          FROM SVA_日別予算実績表"
			xSql = xSql & "         WHERE SVA_日別予算実績表.SESSIONID = '" & Session.SessionID & "'"
			xSql = xSql & "           AND SVA_日別予算実績表.作成日時  = '" & apstrCreateDate & "'"
			xSql = xSql & "       ) TBL_累計"
			xSql = xSql & "    ON SVA_日別予算実績表.SESSIONID = TBL_累計.SESSIONID"
			xSql = xSql & "   AND SVA_日別予算実績表.作成日時  = TBL_累計.作成日時"
			xSql = xSql & "   AND SVA_日別予算実績表.企業CD    = TBL_累計.企業CD"
			xSql = xSql & "   AND SVA_日別予算実績表.店舗CD    = TBL_累計.店舗CD"
			xSql = xSql & "   AND SVA_日別予算実績表.売上日    = TBL_累計.売上日"
			xSql = xSql & " WHERE SVA_日別予算実績表.SESSIONID = '" & Session.SessionID & "'"
			xSql = xSql & "   AND SVA_日別予算実績表.作成日時  = '" & apstrCreateDate & "'"
			xSql = xSql & "   AND SVA_日別予算実績表.企業CD = " & apstrLoopKigyoCd
			'SQL実行
			objConn.EXECUTE xSql
			If err <> 0 Then
			'ｴﾗｰ
			    apintErrCd = 99
				Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				Exit Function
			End If
		Next
	End If
	
	
	'正常終了
	afInsertWkData = True
	
End Function
%>

<%
Function afJudgeGoukeiOutput()
'************************************************************************
'*  関数名　　　: Function afJudgeGoukeiOutput()
'*  機能概要　　: 総合計を出力するかの判断処理
'*  引数　　　　: 無し
'*  戻り値　　　: 週CDに対する週初日のﾊﾟﾀｰﾝ数(0以上の数値) 　※ SQL_DATA_NONE(-100):ﾃﾞｰﾀ無し / SQL_NG(-99):ｴﾗｰ
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.8.4 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xTemp()
Dim xResult

	'企業に対して売上日(開始日)が一通りでない場合、総合計出力しない
	xSql = ""
	xSql = xSql & " SELECT 売上日,前年売上日"
	xSql = xSql & "   FROM ("
	xSql = xSql & "         SELECT 企業CD,MIN(売上日) AS 売上日,MIN(前年売上日) AS 前年売上日"
	xSql = xSql & "           FROM SVA_日別予算実績表"
	xSql = xSql & "          WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "            AND 作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "          GROUP BY 企業CD"
	xSql = xSql & "        ) SVA_日別予算実績表"
	xSql = xSql & "  GROUP BY 売上日,前年売上日"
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
	
	afJudgeGoukeiOutput = xResult

End Function
%>

<%
Function afGetMeisaiTenpoList()
'************************************************************************
'*  関数名　　　: Function afGetMeisaiTenpoList()
'*  機能概要　　: 明細店舗ﾘｽﾄ用ﾃﾞｰﾀ取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.8.4 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xIdx
Dim xExistFlg

	afGetMeisaiTenpoList = False

	xSql = ""
	xSql = xSql & " SELECT RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 5) AS 店舗CD"
	xSql = xSql & "        ,CASE WHEN 店舗CD = 99999 THEN '★総合計★' ELSE 店舗名称 END AS 店舗名称"
	xSql = xSql & "        ,CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE 企業CD END AS SORT企業CD"
	xSql = xSql & "   FROM SVA_日別予算実績表"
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
			Call csOutputLogTxt(err.number, "afGetMeisaiTenpoList(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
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

	afGetMeisaiTenpoList = True

End Function
%>

<%
Function afGetMeisaiData()
'************************************************************************
'*  関数名　　　: Function afGetMeisaiData()
'*  機能概要　　: 明細表示用ﾃﾞｰﾀ取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.8.4 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt

	afGetMeisaiData = False

	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "  CASE WHEN (店舗CD = 99999 AND " & aplngSelKigyoCd & " = 0) THEN '' ELSE ISNULL(M_企業.企業略称,'') END AS 企業名称"
	xSql = xSql & " ,売上日"
	xSql = xSql & " ,予算客数"
	xSql = xSql & " ,CASE WHEN 予算客数 = 0 THEN 0 "
	xSql = xSql & "                         ElSE ROUND((予算金額 / 予算客数) , 0) END AS 予算客単価"
	xSql = xSql & " ,予算金額"
	xSql = xSql & " ,実績客数"
	xSql = xSql & " ,CASE WHEN 予算客数 = 0 THEN 0 "
	xSql = xSql & "                         ELSE ROUND((実績客数 / 予算客数 * 100) , 1) END AS 客数予算比"
	xSql = xSql & " ,CASE WHEN 実績客数 = 0 THEN 0 "
	xSql = xSql & "                         ElSE ROUND((実績金額 / 実績客数) , 0) END AS 実績客単価"
	xSql = xSql & " ,実績金額"
	xSql = xSql & " ,CASE WHEN 予算金額 = 0 THEN 0 "
	xSql = xSql & "                         ELSE ROUND((実績金額 / 予算金額 * 100) , 1) END AS 金額予算比"
	xSql = xSql & " ,前年売上日"
	xSql = xSql & " ,前年実績客数"
	xSql = xSql & " ,CASE WHEN 前年実績客数 = 0 THEN 0 "
	xSql = xSql & "                             ELSE ROUND((実績客数 / 前年実績客数 * 100) , 1) END AS 客数前年比"
	xSql = xSql & " ,CASE WHEN 前年実績客数 = 0 THEN 0 "
	xSql = xSql & "                             ElSE ROUND((前年実績金額 / 前年実績客数) , 0) END AS 前年客単価"
	xSql = xSql & " ,前年実績金額"
	xSql = xSql & " ,CASE WHEN 前年実績金額 = 0 THEN 0 "
	xSql = xSql & "                             ELSE ROUND((実績金額 / 前年実績金額 * 100) , 1) END AS 金額前年比"
	xSql = xSql & " ,'' AS 対象日F"
	xSql = xSql & " ,'' AS 対象日T"
	xSql = xSql & " ,'' AS 前年対象日F"
	xSql = xSql & " ,'' AS 前年対象日T"
	xSql = xSql & " ,出力順"
	xSql = xSql & " ,0 AS 合計ﾌﾗｸﾞ"
	xSql = xSql & "   FROM SVA_日別予算実績表"
	xSql = xSql & "   LEFT JOIN M_企業"
	If aplngSelKigyoCd <> 0 Then
		xSql = xSql & "     ON M_企業.企業CD = " & aplngSelKigyoCd
	Else
		xSql = xSql & "     ON SVA_日別予算実績表.企業CD = M_企業.企業CD"
	End If
	xSql = xSql & "  WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "    AND 作成日時 = '" & apstrCreateDate & "'"
	If Cstr(apintSyuturyoku) <> "1" Then
		'表示内容で「明細」「明細+総合計」を選択した場合
		xSql = xSql & "    AND SVA_日別予算実績表.企業CD = " & Clng(Left(apstrMeisaiTenpoCd,8))
		xSql = xSql & "    AND 店舗CD = " & Clng(Right(apstrMeisaiTenpoCd,5))
	Else
		'表示内容で「総合計」を選択した場合
		xSql = xSql & "    AND 店舗CD = 99999"
	End If
	xSql = xSql & "UNION"
	xSql = xSql & " SELECT "
	xSql = xSql & "  CASE WHEN (店舗CD = 99999 AND " & aplngSelKigyoCd & " = 0) THEN '' ELSE ISNULL(M_企業.企業略称,'') END AS 企業名称"
	xSql = xSql & " ,'合計' AS 売上日"
	xSql = xSql & " ,SUM(予算客数) AS 予算客数"
	xSql = xSql & " ,CASE WHEN SUM(予算客数) = 0 THEN 0 "
	xSql = xSql & "                              ElSE ROUND((SUM(予算金額) / SUM(予算客数)) , 0) END AS 予算客単価"
	xSql = xSql & " ,SUM(予算金額) AS 予算金額"
	xSql = xSql & " ,SUM(実績客数) AS 実績客数"
	xSql = xSql & " ,CASE WHEN SUM(予算客数) = 0 THEN 0 "
	xSql = xSql & "                              ELSE ROUND((SUM(実績客数) / SUM(予算客数) * 100) , 1) END AS 客数予算比"
	xSql = xSql & " ,CASE WHEN SUM(実績客数) = 0 THEN 0 "
	xSql = xSql & "                              ElSE ROUND((SUM(実績金額) / SUM(実績客数)) , 0) END AS 実績客単価"
	xSql = xSql & " ,SUM(実績金額) AS 実績金額"
	xSql = xSql & " ,CASE WHEN SUM(予算金額) = 0 THEN 0 "
	xSql = xSql & "                              ELSE ROUND((SUM(実績金額) / SUM(予算金額) * 100) , 1) END AS 金額予算比"
	xSql = xSql & " ,'' AS 前年売上日"
	xSql = xSql & " ,SUM(前年実績客数) AS 前年実績客数"
	xSql = xSql & " ,CASE WHEN SUM(前年実績客数) = 0 THEN 0 "
	xSql = xSql & "                                  ELSE ROUND((SUM(実績客数) / SUM(前年実績客数) * 100) , 1) END AS 客数前年比"
	xSql = xSql & " ,CASE WHEN SUM(前年実績客数) = 0 THEN 0 "
	xSql = xSql & "                                  ElSE ROUND((SUM(前年実績金額) / SUM(前年実績客数)) , 0) END AS 前年客単価"
	xSql = xSql & " ,SUM(前年実績金額) AS 前年実績金額"
	xSql = xSql & " ,CASE WHEN SUM(前年実績金額) = 0 THEN 0 "
	xSql = xSql & "                                  ELSE ROUND((SUM(実績金額) / SUM(前年実績金額) * 100) , 1) END AS 金額前年比"
	xSql = xSql & " ,MIN(売上日) AS 対象日F"
	xSql = xSql & " ,MAX(売上日) AS 対象日T"
	xSql = xSql & " ,MIN(前年売上日) AS 前年対象日F"
	xSql = xSql & " ,MAX(前年売上日) AS 前年対象日T"
	xSql = xSql & " ,0 AS 出力順"
	xSql = xSql & " ,1 AS 合計ﾌﾗｸﾞ"
	xSql = xSql & "   FROM SVA_日別予算実績表"
	xSql = xSql & "   LEFT JOIN M_企業"
	If aplngSelKigyoCd <> 0 Then
		xSql = xSql & "     ON M_企業.企業CD = " & aplngSelKigyoCd
	Else
		xSql = xSql & "     ON SVA_日別予算実績表.企業CD = M_企業.企業CD"
	End If
	xSql = xSql & "  WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "    AND 作成日時 = '" & apstrCreateDate & "'"
	If Cstr(apintSyuturyoku) <> "1" Then
		'表示内容で「明細」「明細+総合計」を選択した場合
		xSql = xSql & "    AND SVA_日別予算実績表.企業CD = " & Clng(Left(apstrMeisaiTenpoCd,8))
		xSql = xSql & "    AND 店舗CD = " & Clng(Right(apstrMeisaiTenpoCd,5))
	Else
		'表示内容で「総合計」を選択した場合
		xSql = xSql & "    AND 店舗CD = 99999"
	End If
	xSql = xSql & "  GROUP BY M_企業.企業略称"
	xSql = xSql & "          ,店舗CD"
	xSql = xSql & "  ORDER BY 合計ﾌﾗｸﾞ ASC"
	xSql = xSql & "          ,出力順"
	Select Case cfMkArraySearchData(xSql,xCnt,apstrMeisaiData,False)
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
				apintErrCd = 11
			End If
			Exit Function
		Case SQL_SUCCESS
	End Select

	afGetMeisaiData = True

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
'*  更新履歴　　: Rev 11.8.4 新規作成 by 神田
'************************************************************************
Dim xHyoujiJun
Dim xHyoujiJouken
Dim xKigyoTitle

	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, apstrCreateDate)
	End If

	'ﾀｲﾄﾙ設定(表示順)
	Select Case Cstr(apintSort)
		Case "1"
			xHyoujiJun = "日順"
		Case "2"
			xHyoujiJun = "金額順"
		Case "3"
			xHyoujiJun = "客数順"
	End Select

	'ﾀｲﾄﾙ設定(表示条件)
	Select Case Cstr(apintUriage)
		Case "1"
			xHyoujiJouken = "純売上(税込)"
		Case "2"
			xHyoujiJouken = "純売上(税抜)"
		Case "3"
			xHyoujiJouken = "総売上(税込)"
		Case "4"
			xHyoujiJouken = "総売上(税抜)"
	End Select

	'ﾀｲﾄﾙ設定(企業)
	xKigyoTitle = ""
	Select Case Cstr(Session("PROCID"))
		Case P_CON_SEE , P_CON_SOR
		'ｼﾞｰ・ｻﾞｰ
			If Cstr(Session("PROCID")) = P_CON_SEE Then
				xKigyoTitle = "企業名(R)"
			Else
				xKigyoTitle = "企業名(E)"
			End If
	End Select

%>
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
		<td width="100px">対象日</td>
		<td>：&nbsp;&nbsp;</td>
		<td id="taishoubi"></td>
		<td style="padding-left:50px;" width="60px">表示順</td>
		<td>：&nbsp;&nbsp;<%=xHyoujiJun%></td>
	</tr>
	<tr>
		<td width="100px">前年実績対象日</td>
		<td>：&nbsp;&nbsp;</td>
		<td id="taishoubi_past"></td>
		<td style="padding-left:50px;">表示条件</td>
		<td>：&nbsp;&nbsp;<%=xHyoujiJouken%></td>
	</tr>
<%	If Cstr(xKigyoTitle) <> "" Then%>
	<tr>
		<td width="100px"><%= xKigyoTitle %></td>
		<td>：&nbsp;&nbsp;</td>
		<td id="kigyoumei" colspan="3"></td>
	</tr>
<%	End If%>

<%	If Cstr(Session("wk_ComType")) <> CON_TENPO Then%>
	<tr>
		<td>店舗名</td>
		<td>：&nbsp;&nbsp;</td>
		<td colspan="3">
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
			<img src="<%=G_CON_IMG_BTN_ALLDATA_PDF%>" class="img_button" id="btnPDFAll" alt="全店舗PDF出力"/>
		</td>
<%		End If%>
		<td>
			<img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button" id="btnPDFSELECT" alt="選択店舗PDF出力"/>
		</td>
<%	Else%>
		<td>
			<img src="<%=G_CON_IMG_BTN_DATA_PDF%>" class="img_button" id="btnPDFSELECT" alt="PDF出力"/>
		</td>
<%	End If%>
	</tr>
</table>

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
            $("#divMeisaiForPDF").load("../tar180/crw.asp"
				, {
				processing		: <%= P_CON_PHASE_PDFALL %>
				,selKigyo       : <%= aplngSelKigyoCd %>
				,CreateDate		: "<%= apstrCreateDate %>"
				,rdoSort        : <%= apintSort %>
				,rdoUriage      : <%= apintUriage %>
				,rdoShuturyoku  : <%= apintSyuturyoku %>
				,TaisyoYearFrom : "<%= apintYear %>"
				,TaisyoMonthFrom: "<%= apintMonth %>"
				,rdoGokei       : <%= apintRuikei %>
				,hidPage		: csGetCookie('hidPage')
				,hidDate		: csGetCookie('hidDate')
				,hidTime		: csGetCookie('hidTime')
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
            $("#divMeisaiForPDF").load("../tar180/crw.asp"
				, {
				processing		: <%= P_CON_PHASE_PDFSELECT %>
				,selKigyo       : <%= aplngSelKigyoCd %>
				,selMeisaiTenpo : jTenpoCD
				,CreateDate		: "<%= apstrCreateDate %>"
				,rdoSort        : <%= apintSort %>
				,rdoUriage      : <%= apintUriage %>
				,rdoShuturyoku  : <%= apintSyuturyoku %>
				,TaisyoYearFrom : "<%= apintYear %>"
				,TaisyoMonthFrom: "<%= apintMonth %>"
				,rdoGokei       : <%= apintRuikei %>
				,hidPage		: csGetCookie('hidPage')
				,hidDate		: csGetCookie('hidDate')
				,hidTime		: csGetCookie('hidTime')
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

	//DrillDown用Cookieを保存
	asSetCookieForDrillDown();

	//Ajax処理
	$("#divMeisai_meisai").load("../tar180/crw.asp"
		, {
		processing      : <%= P_CON_PHASE_CHANGEPAGE %>
		,selKigyo       : <%= aplngSelKigyoCd %>
		,selMeisaiTenpo : jTenpoCD
		,CreateDate     : "<%= apstrCreateDate %>"
		,rdoSort        : <%= apintSort %>
		,rdoUriage      : <%= apintUriage %>
		,rdoShuturyoku  : <%= apintSyuturyoku %>
		,TaisyoYearFrom : "<%= apintYear %>"
		,TaisyoMonthFrom: "<%= apintMonth %>"
		,rdoGokei       : <%= apintRuikei %>
		}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)){
	 		if (text.indexOf("<%= MSG_ERR018 %>") == -1){
	 		//明細表示
	 			$("#btnPDFAll").show();
	 			$("#btnPDFSELECT").show();
	 			$("#taishoubi").css('width','');
	 		}else{
	 		//総合計無し
	 			$("#btnPDFAll").show();
	 			$("#btnPDFSELECT").hide();
				$("#taishoubi").text('');
				$("#taishoubi_past").text('');
				$("#kigyoumei").text('');
				$("#taishoubi").css('width','250px');
	 		}
		}
	})
}

</script>
<%
End Sub
%>

<%
Sub asMakeDrillDownJavaScript()
'************************************************************************
'*  関数名　　　: Sub asMakeDrillDownJavaScript()
'*  機能概要　　: DrillDown用関数の作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.8.4 新規作成 by 神田
'************************************************************************
Dim xKigyoCd

	xKigyoCd = aplngSelKigyoCd
	If Cstr(Session("PROCID")) = P_CON_SVR Then
		'SVRの時は企業CD=0で店舗CDを取得
		xKigyoCd = 0
	End If
%>

<script type="text/javascript">

//DrillDown用Cookie保存
function asSetCookieForDrillDown(){

var kensakudata = new Array();
var jBackFlg;
var jCookieCount;
var jYear;
var jMonth;
var jDay;
var jTenpoCD;
var jKigyoCd;

	if (document.getElementById('selTenpo_meisai')){
		if ($("#selTenpo_meisai").is(':visible')){
			//本部ﾛｸﾞｲﾝ時
			jTenpoCD = $("#selTenpo_meisai option:selected").val()
			jKigyoCd = parseInt(jTenpoCD.substr(0,8),10)
			jTenpoCD = parseInt(cfRight(jTenpoCD,5),10)
		}else{
			//店舗ﾛｸﾞｲﾝ時
			jTenpoCD = $("#selTenpo_meisai").val()
			jKigyoCd = <%= aplngLogonKigyoCd %>		//ﾛｸﾞｲﾝ企業CD
		}
	}else{
		//ｾﾚｸﾄが読み込まれてない(ｴﾗｰ時)
		jTenpoCD = 0
		jKigyoCd = <%= aplngLogonKigyoCd %>		//ﾛｸﾞｲﾝ企業CD
	}

	jBackFlg     = document.frmKensaku.hidBackflg.value;
    jCookieCount = document.frmKensaku.hidCookieCount.value

	//検索条件
	kensakudata['rdoSortOrder180']  = '<%= apintSort %>'		//表示順
	kensakudata['KigyoCd']          = '<%= xKigyoCd %>'			//企業名
	kensakudata['TenpoCd']          = '<%= apstrSelTenpoIdx %>'	//店舗名
	kensakudata['rdoDayTotal']      = '<%= apintRuikei %>'		//表示条件(日計・累計)
	kensakudata['rdoUriage']        = '<%= apintUriage %>'		//表示条件(総売・純売)
	kensakudata['rdoDayWeek']       = '<%= apintDay %>'			//対象期間(同日・同曜日)
	kensakudata['rdoDateJyoken']    = '2'						//表示期間(年度月度日ラジオ)2：年度で固定
	kensakudata['selFromYear']      = '<%= apintYear %>'		//対象期間(年)
	kensakudata['selFromMonth']     = '<%= apintMonth %>'		//対象期間(月)
	kensakudata['selFromDay']       = '01'						//対象期間(日)
	kensakudata['selToYear']        = '<%= apintYear %>'
    kensakudata['selToMonth']       = '<%= apintMonth %>'
    kensakudata['selToDay']         = '01'
    kensakudata['rdoDateKikan']     = '1'						//表示期間単日範囲ラジオ(1：単日指定で固定)
	kensakudata['selPage']          = '<%= apintDayPerPage %>'	//グラフ表示
	kensakudata['rdoShuturyoku']    = '<%= apintSyuturyoku %>'	//出力内容

	//明細条件
	kensakudata['MeisaiselKigyo']   = jKigyoCd	//明細企業CD
	kensakudata['MeisaiselTenpo']   = jTenpoCD	//明細店舗CD

	//--- ﾄﾞﾘﾙﾀﾞｳﾝ用項目
	kensakudata['hidDispCount']	  = document.frmKensaku.hidDispCount.value;
	kensakudata['hidCookieCount'] = document.frmKensaku.hidCookieCount.value;
	kensakudata['hidBackflg']	  = document.frmKensaku.hidBackflg.value;
	kensakudata['hidKensakuOn']	  = document.frmKensaku.hidKensakuOn.value;
	kensakudata['hidSeniMot']	  = document.frmKensaku.hidSeniMot.value;

	// 次画面での検索実行ﾌﾗｸﾞ
	kensakudata['nextSearchExecuteFlg'] = 1;

	// 検索条件のCookie保存
	csSetCookieDdown(kensakudata,jBackFlg,jCookieCount);
}


</script>
<%
End Sub
%>

<%
Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細画面のHTML作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 11.8.4 新規作成 by 神田
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
Dim xIdx
Dim xTaishoubi
Dim xTaishoubiPast
Dim xKigyoumei
Dim xKeiName

	'企業名のｾｯﾄ
	xKigyoumei = Replace(apstrMeisaiData(P_CON_WA_KIGYO_NAME,0),"企業(R)","")
	xKigyoumei = Replace(xKigyoumei,"企業(E)","")
	xKigyoumei = Replace(xKigyoumei,":","")
	xKigyoumei = Replace(xKigyoumei,Clng(Left(apstrMeisaiTenpoCd,8)),"")
	xKigyoumei = Replace(xKigyoumei," ","")

	'計名のｾｯﾄ
	If Cstr(apintRuikei) = "0" Then
		xKeiName = "日　　　　　計"
	Else
		xKeiName = "累　　　　　計"
	End If
%>
<!-- 明細 -->
<table class="tbl_radius tbl_shadow tbl_center tableMeisai" width="1160px" style="min-width: 1160px; margin:5px;">
<colgroup>
	<col width="40px" nowrap><%'売上日%>
	<col width="25px" nowrap><%'曜日%>
	<!-- 予算 -->
	<col width="65px" nowrap><%'客数%>
	<col width="90px" nowrap><%'客単価%>
	<col width="90px" nowrap><%'金額%>
	<!-- 実績 -->
	<col width="70px" nowrap><%'客数%>
	<col width="70px" nowrap><%'予算比%>
	<col width="90px" nowrap><%'客単価%>
	<col width="90px" nowrap><%'金額%>
	<col width="70px" nowrap><%'予算比%>
	<!-- 前年実績 -->
	<col width="50px" nowrap><%'前年売上日%>
	<col width="70px" nowrap><%'客数%>
	<col width="70px" nowrap><%'前年比%>
	<col width="90px" nowrap><%'客単価%>
	<col width="90px" nowrap><%'金額%>
	<col width="70px" nowrap><%'前年比%>
</colgroup>
	<thead>
		<tr>
			<td class="cell_header cell_center" rowspan="3" colspan="2">売上日</td>
			<td class="cell_header cell_center" colspan="14"><%= xKeiName %></td>
		</tr>
		<tr>
			<td class="cell_header cell_center" colspan="3">予算</td>
			<td class="cell_header cell_center" colspan="5">実績</td>
			<td class="cell_header cell_center" colspan="6">前年実績</td>
		</tr>
		<tr>
			<!-- 予算 -->
			<td class="cell_header cell_center">客数</td>
			<td class="cell_header cell_center">客単価</td>
			<td class="cell_header cell_center">金額</td>
			<!-- 実績 -->
			<td class="cell_header cell_center">客数</td>
			<td class="cell_header cell_center">予算比</td>
			<td class="cell_header cell_center">客単価</td>
			<td class="cell_header cell_center">金額</td>
			<td class="cell_header cell_center">予算比</td>
			<!-- 前年実績 -->
			<td class="cell_header cell_center">売上日</td>
			<td class="cell_header cell_center">客数</td>
			<td class="cell_header cell_center">前年比</td>
			<td class="cell_header cell_center">客単価</td>
			<td class="cell_header cell_center">金額</td>
			<td class="cell_header cell_center">前年比</td>
		</tr>
	</thead>
	<tbody>
<%For xIdx = 0 To Ubound(apstrMeisaiData,2)
	If apstrMeisaiData(P_CON_WA_URIAGE,xIdx) <> "合計" Then%>
		<tr>
			<td class="cell_center" nowrap><%= Right(apstrMeisaiData(P_CON_WA_URIAGE,xIdx),5) %></td>
			<td class="cell_center" nowrap><%= WeekDayName(Weekday(apstrMeisaiData(P_CON_WA_URIAGE,xIdx)), True) %></td>
			<!-- 予算 -->
			<td class="cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_KYAKU,xIdx),0,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_TANKA,xIdx),0,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_KIN,xIdx),0,-1,0,-1) %></td>
			<!-- 実績 -->
			<td class="cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_KYAKU,xIdx),0,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_HI_KYAKU,xIdx),1,-1,0,-1) %>%</td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_TANKA,xIdx),0,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_KIN,xIdx),0,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_HI_KIN,xIdx),1,-1,0,-1) %>%</td>
			<!-- 前年実績 -->
			<td class="cell_center"><%= Right(apstrMeisaiData(P_CON_WA_PAST_URIAGE,xIdx),5) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_KYAKU,xIdx),0,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_HI_KYAKU,xIdx),1,-1,0,-1) %>%</td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_TANKA,xIdx),0,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_KIN,xIdx),0,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_HI_KIN,xIdx),1,-1,0,-1) %>%</td>
		</tr>
<%	Else%>
	</tbody>
<%		If Cstr(apintRuikei) = "0" Then
		'日計のときのみ"合計"を表示する%>
	<tfoot>
		<tr>
			<td class="cell_header cell_center" colspan="2">合計</td>
			<!-- 予算 -->
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_KYAKU,xIdx),0,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_TANKA,xIdx),0,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_KIN,xIdx),0,-1,0,-1) %></td>
			<!-- 実績 -->
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_KYAKU,xIdx),0,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_HI_KYAKU,xIdx),1,-1,0,-1) %>%</td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_TANKA,xIdx),0,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_KIN,xIdx),0,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_HI_KIN,xIdx),1,-1,0,-1) %>%</td>
			<!-- 前年実績 -->
			<td class="sub_cell_field cell_right"><%= apstrMeisaiData(P_CON_WA_PAST_URIAGE,xIdx) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_KYAKU,xIdx),0,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_HI_KYAKU,xIdx),1,-1,0,-1) %>%</td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_TANKA,xIdx),0,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_KIN,xIdx),0,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_HI_KIN,xIdx),1,-1,0,-1) %>%</td>
		</tr>
	</tfoot>
<%		End If%>
<%	'対象日のｾｯﾄ
	xTaishoubi = ""
	xTaishoubi = xTaishoubi & CStr(apintYear) & "年" & CStr(apintMonth) & "月度　"
	xTaishoubi = xTaishoubi & Left(apstrMeisaiData(P_CON_WA_TAISHOU_F,xIdx),4) & "年"
	xTaishoubi = xTaishoubi & Mid(apstrMeisaiData(P_CON_WA_TAISHOU_F,xIdx),6,2) & "月"
	xTaishoubi = xTaishoubi & Right(apstrMeisaiData(P_CON_WA_TAISHOU_F,xIdx),2) & "日"
	xTaishoubi = xTaishoubi & " ～ "
	xTaishoubi = xTaishoubi & Left(apstrMeisaiData(P_CON_WA_TAISHOU_T,xIdx),4) & "年"
	xTaishoubi = xTaishoubi & Mid(apstrMeisaiData(P_CON_WA_TAISHOU_T,xIdx),6,2) & "月"
	xTaishoubi = xTaishoubi & Right(apstrMeisaiData(P_CON_WA_TAISHOU_T,xIdx),2) & "日"
	xTaishoubiPast = ""
	xTaishoubiPast = xTaishoubiPast & CStr(Clng(apintYear) - 1) & "年" & CStr(apintMonth) & "月度　"
	xTaishoubiPast = xTaishoubiPast & Left(apstrMeisaiData(P_CON_WA_TAISHOU_PAST_F,xIdx),4) & "年"
	xTaishoubiPast = xTaishoubiPast & Mid(apstrMeisaiData(P_CON_WA_TAISHOU_PAST_F,xIdx),6,2) & "月"
	xTaishoubiPast = xTaishoubiPast & Right(apstrMeisaiData(P_CON_WA_TAISHOU_PAST_F,xIdx),2) & "日"
	xTaishoubiPast = xTaishoubiPast & " ～ "
	xTaishoubiPast = xTaishoubiPast & Left(apstrMeisaiData(P_CON_WA_TAISHOU_PAST_T,xIdx),4) & "年"
	xTaishoubiPast = xTaishoubiPast & Mid(apstrMeisaiData(P_CON_WA_TAISHOU_PAST_T,xIdx),6,2) & "月"
	xTaishoubiPast = xTaishoubiPast & Right(apstrMeisaiData(P_CON_WA_TAISHOU_PAST_T,xIdx),2) & "日"
	End If
  Next%>
</table>

<script Language="JavaScript">
<!--
    $(function () {
        //明細に交互に色を付ける
        $('.tableMeisai tbody tr:even td').addClass("cell_field_odd");
        $('.tableMeisai tbody tr:odd td').addClass("cell_field_even");
		
		$("#taishoubi").text('<%=xTaishoubi%>');
		$("#taishoubi_past").text('<%=xTaishoubiPast%>');
		$("#kigyoumei").text('<%=xKigyoumei%>');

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
Function afInsertWkData_Graph()
'************************************************************************
'*  関数名　　　: Function afInsertWkData_Graph()
'*  機能概要　　: WKデータ作成(グラフ)
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.8.4 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xstrTitle
	
	afInsertWkData_Graph = False

On Error Resume Next
	
	'タイトルの設定
	xstrTitle = ""
	xstrTitle = xstrTitle & "予算実績表（日別）"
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
	xstrTitle = xstrTitle & CStr(apintYear) & "年" & CStr(apintMonth) & "月度"
	Select Case apintSort
		Case 1
			xstrTitle = xstrTitle & "（日順"
		Case 2
			xstrTitle = xstrTitle & "（金額順"
		Case 3
			xstrTitle = xstrTitle & "（客数順"
	End Select
	xstrTitle = xstrTitle & " － 日計）"
	
	'データ登録
	'SQL作成
	xSql = ""
	xSql = xSql & "INSERT INTO SVA_G日別予算実績表"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , タイトル"
	xSql = xSql & "     , 改頁区分"
	xSql = xSql & "     , 売上日"
	xSql = xSql & "     , 予算客数"
	xSql = xSql & "     , 予算金額"
	xSql = xSql & "     , 実績客数"
	xSql = xSql & "     , 実績金額"
	xSql = xSql & "     , 前年実績客数"
	xSql = xSql & "     , 前年実績金額 ) "
	xSql = xSql & "SELECT SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , '" & xstrTitle & "'"
	xSql = xSql & "     , (ROW_NUMBER() OVER (ORDER BY"
	Select Case Cstr(apintSort)
		Case "1"	'売上日順
			xSql = xSql & "  売上日 ASC"
		Case "2"	'金額順
			xSql = xSql & "  SUM(実績金額) DESC"
			xSql = xSql & ", 売上日 ASC"
		Case "3"	'客数順
			xSql = xSql & "  SUM(実績客数) DESC"
			xSql = xSql & ", 売上日 ASC"
	End Select
	xSql = xSql & "       ) - 1) / " & CStr(apintDayPerPage)
	xSql = xSql & "     , 売上日"
	xSql = xSql & "     , SUM(予算客数) AS 予算客数"
	xSql = xSql & "     , SUM(予算金額) AS 予算金額"
	xSql = xSql & "     , SUM(実績客数) AS 実績客数"
	xSql = xSql & "     , SUM(実績金額) AS 実績金額"
	xSql = xSql & "     , SUM(前年実績客数) AS 前年実績客数"
	xSql = xSql & "     , SUM(前年実績金額) AS 前年実績金額"
	xSql = xSql & "  FROM SVA_日別予算実績表"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrCreateDate & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 売上日"
	If (Not apblnFlgTenpoNoSelect) And (Not apblnFlgTenpoMultiSelect) Then
		xSql = xSql & "     , 店舗名称"
	End If
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'ｴﾗｰ
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertWkData_Graph(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		Exit Function
	End If
	
	afInsertWkData_Graph = True

End Function
%>

<%
Function afInsertWkDataSummary()
'************************************************************************
'*  関数名　　　: Function afInsertWkDataSummary()
'*  機能概要　　: WKデータ作成(総合計)
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.8.4 新規作成 by 神田
'************************************************************************
Dim xSql
	
	afInsertWkDataSummary = False

On Error Resume Next
	
	xSql = ""
	xSql = xSql & "INSERT INTO SVA_日別予算実績表"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 企業名称R"
	xSql = xSql & "     , 売上日"
	xSql = xSql & "     , 週CD"
	xSql = xSql & "     , 曜日区分"
	xSql = xSql & "     , 前年売上日"
	xSql = xSql & "     , 予算客数"
	xSql = xSql & "     , 予算金額"
	xSql = xSql & "     , 実績客数"
	xSql = xSql & "     , 実績金額"
	xSql = xSql & "     , 前年実績客数"
	xSql = xSql & "     , 前年実績金額 ) "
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
	xSql = xSql & "     , 売上日"
	xSql = xSql & "     , ''"
	xSql = xSql & "     , 曜日区分"
	xSql = xSql & "     , 前年売上日"
	xSql = xSql & "     , SUM(予算客数) AS 予算客数"
	xSql = xSql & "     , SUM(予算金額) AS 予算金額"
	xSql = xSql & "     , SUM(実績客数) AS 実績客数"
	xSql = xSql & "     , SUM(実績金額) AS 実績金額"
	xSql = xSql & "     , SUM(前年実績客数) AS 前年実績客数"
	xSql = xSql & "     , SUM(前年実績金額) AS 前年実績金額"
	xSql = xSql & "  FROM SVA_日別予算実績表"
	xSql = xSql & " WHERE SESSIONID = '" & SESSION.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrCreateDate & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 売上日"
	xSql = xSql & "     , 曜日区分"
	xSql = xSql & "     , 前年売上日"
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertWkDataSummary(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		Exit Function
	End If


	'----------------------------------------------
	'　出力順データを登録
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "UPDATE SVA_日別予算実績表"
	xSql = xSql & "   SET 出力順 = WK_出力順.出力順"
	xSql = xSql & "  FROM SVA_日別予算実績表"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , 売上日"
	Select Case Cstr(apintSort)
		Case "1"	'売上日順
			xSql = xSql & "     , ROW_NUMBER() OVER (PARTITION BY SESSIONID, 作成日時, 企業CD, 店舗CD ORDER BY 売上日) AS 出力順"
		Case "2"	'金額順
			xSql = xSql & "     , ROW_NUMBER() OVER (PARTITION BY SESSIONID, 作成日時, 企業CD, 店舗CD ORDER BY 実績金額 DESC , 売上日 ASC) AS 出力順"
		Case "3"	'客数順
			xSql = xSql & "     , ROW_NUMBER() OVER (PARTITION BY SESSIONID, 作成日時, 企業CD, 店舗CD ORDER BY 実績客数 DESC , 売上日 ASC) AS 出力順"
	End Select
	xSql = xSql & "          FROM SVA_日別予算実績表"
	xSql = xSql & "         WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "           AND 作成日時  = '" & apstrCreateDate & "'"
	xSql = xSql & "       ) WK_出力順"
	xSql = xSql & "    ON SVA_日別予算実績表.企業CD = WK_出力順.企業CD"
	xSql = xSql & "   AND SVA_日別予算実績表.店舗CD = WK_出力順.店舗CD"
	xSql = xSql & "   AND SVA_日別予算実績表.売上日 = WK_出力順.売上日"
	xSql = xSql & " WHERE SVA_日別予算実績表.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND SVA_日別予算実績表.作成日時  = '" & apstrCreateDate & "'"
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
	'ｴﾗｰ
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertWkDataSummary(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		Exit Function
	End If


	afInsertWkDataSummary = True

End Function
%>

<%
Function afOpenReport()
'************************************************************************
'*  関数名　　　: Function afOpenReport()
'*  機能概要　　: 帳票表示
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.8.4 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afOpenReport = False
	
	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー"
	xSql = xSql & "     ,CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE 企業CD END AS SORT企業CD"
	xSql = xSql & "  FROM SVA_日別予算実績表"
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
	xSql = xSql & "     , 出力順"
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
		'ｴﾗｰ
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afOpenReport(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			apintErrCd = 10
			Exit Function
	End Select
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "tar180.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	xobjSvf.AddItemAssign "対象年月"     , apintYear & "年" & apintMonth & "月度"
	xobjSvf.AddItemAssign "累計ﾌﾗｸﾞ"     ,apintRuikei
	Select Case Cstr(apintSort)
		Case "1"
			xobjSvf.AddItemAssign "順番名", "日順"
		Case "2"
			xobjSvf.AddItemAssign "順番名", "金額順"
		Case "3"
			xobjSvf.AddItemAssign "順番名", "客数順"
	End Select
	Select Case Cstr(apintRuikei)
		Case "0"
			xobjSvf.AddItemAssign "計名", "日　　　　　計"
		Case "1"
			xobjSvf.AddItemAssign "計名", "累　　　　　計"
	End Select
	Select Case Cstr(apintUriage)
		Case "1"
			xobjSvf.AddItemAssign "表示金額", "(純売上(税込)表示)"
		Case "2"
			xobjSvf.AddItemAssign "表示金額", "(純売上(税抜)表示)"
		Case "3"
			xobjSvf.AddItemAssign "表示金額", "(総売上(税込)表示)"
		Case "4"
			xobjSvf.AddItemAssign "表示金額", "(総売上(税抜)表示)"
	End Select
	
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
			SubPdfWin = window.open('../tar180/pop_pdf.asp?hidPdfName=<%=fName%>&hidType=1','',jOption)
			
		//-->
		</script>
<%
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afOpenReport = True

End Function
%>

<%
Function afOpenGraph()
'************************************************************************
'*  関数名　　　: Function afOpenGraph()
'*  機能概要　　: ｸﾞﾗﾌ表示
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.8.4 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afOpenGraph = False
	
	'ｸﾞﾗﾌﾃﾞｰﾀ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "  FROM SVA_G日別予算実績表"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & " ORDER BY"
	Select Case Cstr(apintSort)
		Case "1"	'売上日順
			xSql = xSql & "  売上日 ASC"
		Case "2"	'金額順
			xSql = xSql & "  実績金額 DESC"
			xSql = xSql & ", 売上日 ASC"
		Case "3"	'客数順
			xSql = xSql & "  実績客数 DESC"
			xSql = xSql & ", 売上日 ASC"
	End Select
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, Fal)
		Case SQL_NG
		'ｴﾗｰ
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afOpenGraph(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			apintErrCd = 10
			Exit Function
	End Select
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "tar180g.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	Select Case Cstr(apintUriage)
		Case "1"
			xobjSvf.AddItemAssign "表示金額", "純売上(税込)金額（千円）"
		Case "2"
			xobjSvf.AddItemAssign "表示金額", "純売上(税抜)金額（千円）"
		Case "3"
			xobjSvf.AddItemAssign "表示金額", "総売上(税込)金額（千円）"
		Case "4"
			xobjSvf.AddItemAssign "表示金額", "総売上(税抜)金額（千円）"
	End Select
	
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
			SubPdfWin = window.open('../tar180/pop_pdf.asp?hidPdfName=<%=fName%>&hidType=0','',jOption)
			
		//-->
		</script>
<%
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()

	afOpenGraph = True

End Function
%>

<%@ Language=VBScript %>
<%option explicit%>
<%Response.Buffer = TRUE%> 
<%
Response.Charset = "Shift_JIS"

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt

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
'*  更新履歴　　　: Rev 11.7.22 新規作成 by 神田
'************************************************************************
%>

<%
'SESSION変数
Dim aplngLogonKigyoCd	'ﾛｸﾞｲﾝ企業CD
Dim apintTenpoKbn		'店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
Dim apintFcMode			'(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
Dim apstrLogonUserId	'ﾛｸﾞｵﾝﾕｰｻﾞID
Dim apstrTenpoCd		'ﾛｸﾞｲﾝ店舗CD
Dim apstrKigyoKbn		'利用者区分
Dim apstrPhase			'Phase

'検索部引継変数
Dim apintSort			'表示順(1:週順 , 2:金額順 , 3;客数順 )
Dim apintUriage			'表示条件(1:純売上(税込) , 2:純売上(税抜) , 3:総売上(税込) , 4:総売上(税抜) )
Dim apstrRdoHyoji		'対象期間(1:年度指定 , 2:日付指定)
Dim apstrTaisyoYear		'対象日(年)
Dim apstrTaisyoMonth	'対象日(月)
Dim apstrTaisyoDay		'対象日(日)
Dim apintWeekPerPage	'グラフ１ページ表示列数
Dim apintRdoShuturyoku	'表示内容(0:店舗明細 , 1:総合計 , 2:店舗明細+総合計)
Dim aplngSelKigyoCd		'選択企業CD
Dim apstrSelTenpoIdx	'選択店舗Index
Dim apstrSelTenpoCd		'選択店舗CD
Dim apstrKessanM		'決算日(月)
Dim apstrKessanD		'決算日(日)


'日付変数
Dim apstrDateF			'対象日FROM
Dim apstrDateT			'対象日TO
Dim apstrDateF_ZEN		'前年対象日FROM
Dim apstrDateT_ZEN		'前年対象日TO
Dim apintYear			'対象年
Dim apintNendoFlg		'年度ﾌﾗｸﾞ
Dim apintGetudoFlg		'月度ﾌﾗｸﾞ
Dim apstrSyu_Syonichi	'週初日
Dim apstrSyu_Yobi		'週初曜日

'対象企業ﾃﾞｰﾀ用変数
Dim apTaisyoKigyo()		'対象企業ﾃﾞｰﾀ
Const COL_KIGYO         = 0
Const COL_TENPO         = 1
Const COL_NENDOFLG      = 2
Const COL_GATSUDOFLG    = 3
Const COL_SYU_SYONICHI  = 4
Const COL_SYU_YOBI      = 5
Const COL_KESSANBI      = 6
Const P_CON_K_ARRAY_MAX = 6
Dim apintIndex		'ﾙｰﾌﾟｶｳﾝﾀ

'ﾜｰｸ作成用変数
Dim apstrCreateDate		'ﾜｰｸ作成日時
Dim apstrSyuCdF			'対象日FROM
Dim apstrSyuCdT			'対象日TO
Dim apstrSyuCdF_ZEN		'前年対象日FROM
Dim apstrSyuCdT_ZEN		'前年対象日TO
Dim apblnFlgOutputSumKigyo		'企業総合計出力フラグ

'明細ﾃﾞｰﾀ用変数
Dim apstrTenpoNoSelectFlg	'店舗選択無しﾌﾗｸﾞ("NOSELECT":店舗選択無し / "":店舗を選択)
Dim apblnGoukeiOutputFlg	'総合計出力ﾌﾗｸﾞ(True:総合計を出力 / False:出力しない)
Dim apstrMeisaiTenpoList()	'明細店舗ﾘｽﾄﾃﾞｰﾀ
Dim aplngMeisaiTenpoCnt		'明細店舗ﾘｽﾄ総数
Dim apstrMeisaiTenpoCd		'明細部で指定したCD(8桁企業CD + 5桁店舗CD)
Dim apstrMeisaiData()		'明細表示ﾃﾞｰﾀ
Const P_CON_WA_KIGYO_NAME	  = 0	'企業名称R
Const P_CON_WA_WEEK			  = 1	'売上週
Const P_CON_WA_YOSAN_KYAKU	  = 2	'予算客数
Const P_CON_WA_YOSAN_TANKA	  = 3	'予算客単価
Const P_CON_WA_YOSAN_KIN	  = 4	'予算金額
Const P_CON_WA_JISSEKI_KYAKU  = 5	'実績客数
Const P_CON_WA_YOSAN_HI_KYAKU = 6	'客数予算比
Const P_CON_WA_JISSEKI_TANKA  = 7	'実績客単価
Const P_CON_WA_JISSEKI_KIN	  = 8	'実績金額
Const P_CON_WA_YOSAN_HI_KIN	  = 9	'金額予算比
Const P_CON_WA_PAST_WEEK	  = 10	'前年週初日
Const P_CON_WA_PAST_KYAKU	  = 11	'前年実績客数
Const P_CON_WA_PAST_HI_KYAKU  = 12	'客数前年比
Const P_CON_WA_PAST_TANKA	  = 13	'前年客単価
Const P_CON_WA_PAST_KIN		  = 14	'前年実績金額
Const P_CON_WA_PAST_HI_KIN	  = 15	'金額前年比
Const P_CON_WA_TAISHO_KIKAN	  = 16	'対象期間
Const P_CON_WA_WEEK_CD        = 17	'週CD
Const P_CON_WA_REAL_WEEK_CD   = 18	'実週CD
Const P_CON_WA_WEEEK_DATE     = 19	'週初年月日
Const P_CON_WA_PAST_WEEK_DATE = 20	'前年週初年月日

Dim apstrLinkURLFlg					'予算実績表日別ﾘﾝｸ表示制御ﾌﾗｸﾞ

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
'*  更新履歴　　: Rev 11.7.22 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xSumCount

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If

	'*******************
	'*** 各値のｾｯﾄ *****
	'*******************

	'ｾｯｼｮﾝ値の取得
	apstrTenpoCd      = Trim(CStr(Session("wk_BrcCD")))		'店舗CD
	apstrKigyoKbn     = Trim(CStr(Session("wk_ComType")))	'利用者区分
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
    apintTenpoKbn	  = 0
	apintFcMode       = CInt(Right(Session("PROCID"),1))
	apstrLogonUserId  = Session("LOGONID")

	'ﾌｪｰｽﾞ
	apstrPhase         = Request("processing")
	'企業CD
	aplngSelKigyoCd    = Request("selKigyo")
	'選択店舗Index
	apstrSelTenpoIdx   = Replace(CStr(Request("selTenpo")), " ", "")
	'表示順(1:週順 , 2:金額順 , 3;客数順 )
	apintSort          = Request("rdoSort")
	'表示条件(1:純売上(税込) , 2:純売上(税抜) , 3:総売上(税込) , 4:総売上(税抜) )
	apintUriage        = Request("rdoUriage")
	'対象期間(1:年度指定 , 2:日付指定)
	apstrRdoHyoji      = Request("rdoHyoji")
	'対象年(年度)	
	apintYear          = Request("TaisyoYear")
	'対象年(年・月・日)
	apstrTaisyoYear    = Request("selTaisyoDateY")
	apstrTaisyoMonth   = Request("selTaisyoDateM")
	apstrTaisyoDay     = Request("selTaisyoDateD")
	'1頁表示日数(グラフのみ利用)
	apintWeekPerPage   = Request("selWeekPerPage")
	'表示内容(0:店舗明細 , 1:総合計 , 2:店舗明細+総合計)
	apintRdoShuturyoku = Request("rdoShuturyoku")
	'月度ﾌﾗｸﾞ、年度ﾌﾗｸﾞ
	apintNendoFlg      = Request("hidNendoFlg")
	apintGetudoFlg     = Request("hidGetudoFlg")
	'週初日、週初曜日
	apstrSyu_Syonichi  = Request("hidSyu_Syonichi")
	apstrSyu_Yobi      = Request("hidSyu_Yobi")
	'決算日(月)・決算日(日)
	apstrKessanM       = Request("hidKessanM")
	apstrKessanD       = Request("hidKessanD")

	'明細店舗ﾘｽﾄで選択した店舗CD(8桁企業CD + 5桁店舗CD)
	apstrMeisaiTenpoCd = Request("selMeisaiTenpo")


	'作成日時ｾｯﾄ
	apstrCreateDate = Request("CreateDate")
	If Cstr(apstrCreateDate) = "" Then
		apstrCreateDate = cfSetDatetime()
	End If

	'店舗選択無しﾌﾗｸﾞ
	apstrTenpoNoSelectFlg = ""
	If InStr(apstrSelTenpoIdx , 0) > 0 Then
		apstrTenpoNoSelectFlg = "NOSELECT"
	End If
	
	'総合計出力ﾌﾗｸﾞ
	apblnGoukeiOutputFlg = False
	If Cstr(apintRdoShuturyoku) = "1" Or Cstr(apintRdoShuturyoku) = "2" Then
		'表示内容で「総合計」「店舗明細+総合計」を選択した場合
		apblnGoukeiOutputFlg = True
	End If


	'****************
	'*** DB接続 *****
	'****************
	If Not cfConnectDatabase() Then
		Call asOutputLogTxt("asMain","crw.asp","","DB接続ｴﾗｰ")
		apintErrCd = 99
		Call asMakeErrorHtml()
		Exit Sub
	End If


	'************************
	'*** 明細からの遷移 *****
	'************************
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
			If afOpenRpt() = False Then
				Call asMakeErrorHtml()
				Exit Sub
			End If
			Exit Sub
    End Select



	'**************************
	'*** 各ﾃﾞｰﾀ取得・登録 *****
	'**************************

	'操作監視履歴(検索開始)
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False,apstrCreateDate)
	End If


	If Cstr(Trim(apstrSelTenpoIdx)) <> "0" Then
		'対象店舗CDを取得
		If afGetTenpoCd() = False Then
			Call asMakeErrorHtml()
			Exit Sub
		End If
	End If

	'対象企業、店舗取得
	If afGetTaisyoTenpo(apTaisyoKigyo) = False Then
		Call asMakeErrorHtml()
		Exit Sub
	End If

	'対象企業分ループ
	For apintIndex = 0 To Ubound(apTaisyoKigyo,2)
	
		'日付ﾃﾞｰﾀｹﾞｯﾄ
		Call asGetHiduke

		'SVA_週別予算実績表2の作成
		If afMakeWkTbl(apstrCreateDate) = False Then
			Call asMakeErrorHtml()
			Exit Sub
		End If
	Next

	'複数企業の場合、総合計ﾌﾗｸﾞをTrueに
	If Ubound(apTaisyoKigyo,2) > 0 Then
		apblnFlgOutputSumKigyo = True
	End If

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
		If apblnGoukeiOutputFlg = True Then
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
						If Cstr(apintRdoShuturyoku) = "1" Then
							apintErrCd = 11
							Call asMakeErrorHtml()
							Exit Sub
						End If
					Else
					'総合計出力可能
						'総合計を作成
						If afMakeGoukeiWkTbl() = False Then
							Call asMakeErrorHtml()
							Exit Sub
						End If
					End If
			End Select
		End If
	End If

	'使用ユーザ判断チェック（2011/09/03 add by doi）
	If Not cfCheckUseFunction_t("TAR18", False) Then
		apstrLinkURLFlg = "1"
	End if

	'*****************************
	'*** 画面表示 Or PDF出力 *****
	'*****************************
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
			If afOpenRpt() = False Then
				Call asMakeErrorHtml()
				Exit Sub
		    End If

		Case P_CON_PHASE_GRAPH
		'ｸﾞﾗﾌ表示処理
			If afOpenGrf() = False Then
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
'*  更新履歴　　: Rev 11.7.22 新規作成 by 神田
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
			'店舗CDのみ
			If xIdx = 0 Then
				apstrSelTenpoCd = xData(1,xIdx)
			Else
				apstrSelTenpoCd = apstrSelTenpoCd & "," & xData(1,xIdx)
			End If
		Else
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
Function afGetTaisyoTenpo(vTaisyoKigyo)
'************************************************************************
'*  関数名　　　: Function afGetTaisyoTenpo()
'*  機能概要　　: 対象企業ﾃﾞｰﾀ取得処理
'*  引数　　　　: vTaisyoKigyo : 企業ﾃﾞｰﾀ配列
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.22 新規作成 by 神田
'************************************************************************
Dim xTemp
Dim xTempS
Dim xTempArray()
Dim xCnt
Dim xIdx
Dim xIdxK
Dim xIdxS
Dim xOldKigyo
Dim xSql
Dim xTenpoAll
Dim xKessan

	afGetTaisyoTenpo = False

	'初期化
	apblnFlgOutputSumKigyo = False
	
	'決算日(年/日)
	xKessan = cfZeroFmt(apstrKessanM,2) & "/" & cfZeroFmt(apstrKessanD,2)

	If apstrTenpoNoSelectFlg = "NOSELECT" Then
	'選択店舗CDにどれか一つでも"選択無し"を選択した場合、全ての店舗CDを取得
		If Not cfGetTenpoCSV(aplngLogonKigyoCd, Session("LogonId"), 0, Right(Session("PROCID"),1), xTenpoAll, False, True, "", False) Then
			'ｴﾗｰ
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetTaisyoTenpo(crw.asp):店舗CSV取得ｴﾗｰ(" & err.Description & ")", "Error",Session("PROCID"))
			Exit Function
		End If
	End If
	
	Select Case UCase(SESSION("PROCID"))
	Case "TAR190"
	'== 本部・店舗 ================================================================
		Redim Preserve vTaisyoKigyo(P_CON_K_ARRAY_MAX , 0)
		vTaisyoKigyo(COL_KIGYO , 0) = aplngSelKigyoCd
		If apstrTenpoNoSelectFlg = "NOSELECT" Then
			vTaisyoKigyo(COL_TENPO , 0) = xTenpoAll
		Else
			vTaisyoKigyo(COL_TENPO , 0) = apstrSelTenpoCd
		End If
		vTaisyoKigyo(COL_NENDOFLG , 0)     = apintNendoFlg		'年度ﾌﾗｸﾞ
		vTaisyoKigyo(COL_GATSUDOFLG , 0)   = apintGetudoFlg		'月度ﾌﾗｸﾞ
		vTaisyoKigyo(COL_SYU_SYONICHI , 0) = apstrSyu_Syonichi	'週初日
		vTaisyoKigyo(COL_SYU_YOBI , 0)     = apstrSyu_Yobi		'週初曜日
		vTaisyoKigyo(COL_KESSANBI , 0)     = xKessan			'決算日

	Case "TAR191","TAR192"
	'== ｼﾞｰ・ｻﾞｰ ==================================================================
		If apstrTenpoNoSelectFlg = "NOSELECT" Then
		'店舗選択無し
			apblnFlgOutputSumKigyo = True
			
			If aplngSelKigyoCd = "0" Then
			'企業=選択なし　店舗=選択なし
				xTemp = Split(xTenpoAll,",")
			Else
			'企業=選択あり　店舗=選択なし
				xTempS = Split(xTenpoAll,",")
				xIdxK = 0
				For xIdxS = 0 To Ubound(xTempS)
					'選択企業にマッチするもののみ配列に移す
					If Clng(Left(xTempS(xIdxS) , 8)) = Clng(aplngSelKigyoCd) Or _
					   Clng(aplngSelKigyoCd) = 0 And Clng(left(xTempS(xIdxS),8)) = Clng(aplngSelKigyoCd) Then '自企業
					
						If xIdxK = 0 Then
							xTemp = Split(xTempS(xIdxS))
						Else
							Redim Preserve xTemp(xIdxK)
							xTemp(xIdxK) = xTempS(xIdxS)
						End If
						xIdxK = xIdxK + 1
					End If
				Next
			End If
		Else
			'店舗選択あり
			xTemp = Split(apstrSelTenpoCd,",")
		End If

		xOldKigyo = 0
		xIdxK     = 0
		For xIdx = 0 To Ubound(xTemp)
			If Clng(xOldKigyo) <> Clng(Left(xTemp(xIdx),8)) Then
			'企業ブレイク
				Redim Preserve vTaisyoKigyo(P_CON_K_ARRAY_MAX , xIdxK)
						
				If Clng(Left(xTemp(xIdx) , 8)) = Clng(aplngLogonKigyoCd) Then
					'自企業のとき
					vTaisyoKigyo(COL_KIGYO , xIdxK)        = Clng(aplngLogonKigyoCd)
					vTaisyoKigyo(COL_NENDOFLG , xIdxK)     = apintNendoFlg		'年度ﾌﾗｸﾞ
					vTaisyoKigyo(COL_GATSUDOFLG , xIdxK)   = apintGetudoFlg		'月度ﾌﾗｸﾞ
					vTaisyoKigyo(COL_SYU_SYONICHI , xIdxK) = apstrSyu_Syonichi	'週初日
					vTaisyoKigyo(COL_SYU_YOBI , xIdxK)     = apstrSyu_Yobi		'週初曜日
					vTaisyoKigyo(COL_KESSANBI , xIdxK)     = xKessan			'決算日
				Else
					'自企業以外のとき
					vTaisyoKigyo(COL_KIGYO , xIdxK) = Clng(Left(xTemp(xIdx) , 8))
					xSql = ""
					xSql = xSql & " SELECT 年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,週初日,週初曜日,決算月,決算日"
					xSql = xSql & "   FROM M_企業"
					xSql = xSql & "  WHERE 企業CD = " & Clng(Left(xTemp(xIdx) , 8))
					If cfMkArraySearchData(xSql,xCnt,xTempArray,False) <> SQL_SUCCESS Then
						Call csOutputLogTxt(err.number, "afGetTaisyoTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
						apintErrCd = 99
						Exit Function
					End If
					vTaisyoKigyo(COL_NENDOFLG , xIdxK)     = xTempArray(0,0)'年度ﾌﾗｸﾞ
					vTaisyoKigyo(COL_GATSUDOFLG , xIdxK)   = xTempArray(1,0)'月度ﾌﾗｸﾞ
					vTaisyoKigyo(COL_SYU_SYONICHI , xIdxK) = xTempArray(2,0)'週初日
					vTaisyoKigyo(COL_SYU_YOBI , xIdxK)     = xTempArray(3,0)'週初曜日
					vTaisyoKigyo(COL_KESSANBI , xIdxK)     = cfZeroFmt(Cint(xTempArray(4,0)),2) & "/" & cfZeroFmt(Cint(xTempArray(5,0)),2)
				End If	
				xOldKigyo = vTaisyoKigyo(COL_KIGYO , xIdxK)
				xIdxK     = xIdxK + 1
			End If
			'店舗CD集約
 			If Trim(vTaisyoKigyo(COL_TENPO , xIdxK-1)) = "" Then
 				vTaisyoKigyo(COL_TENPO , xIdxK-1) = Clng(Right(xTemp(xIdx) , 4))
 			Else
 				vTaisyoKigyo(COL_TENPO , xIdxK-1) = vTaisyoKigyo(COL_TENPO , xIdxK-1) & "," & Clng(right(xTemp(xIdx) , 4))
			End If
		Next

	Case "TAR193"
	'== SVR =======================================================================
		If apstrTenpoNoSelectFlg = "NOSELECT" Then
		'店舗選択なし
			xTemp = Split(xTenpoAll,",")
			apblnFlgOutputSumKigyo = True
		Else
		'店舗選択あり
			xTemp = Split(apstrSelTenpoCd,",")
		End If
		
		xOldKigyo = 0
		xIdxK     = 0
		For xIdx = 0 To Ubound(xTemp)
			If Clng(xOldKigyo) <> Clng(Left(xTemp(xIdx) , 8)) Then
			'企業ブレイク
				Redim Preserve vTaisyoKigyo(P_CON_K_ARRAY_MAX , xIdxK)
				If Clng(Left(xTemp(xIdx) , 8)) = Clng(aplngLogonKigyoCd) Then
					'自企業のとき
					vTaisyoKigyo(COL_KIGYO , xIdxK)        = Clng(aplngLogonKigyoCd)
					vTaisyoKigyo(COL_NENDOFLG , xIdxK)     = apintNendoFlg		'年度ﾌﾗｸﾞ
					vTaisyoKigyo(COL_GATSUDOFLG , xIdxK)   = apintGetudoFlg		'月度ﾌﾗｸﾞ
					vTaisyoKigyo(COL_SYU_SYONICHI , xIdxK) = apstrSyu_Syonichi	'週初日
					vTaisyoKigyo(COL_SYU_YOBI , xIdxK)     = apstrSyu_Yobi		'週初曜日
					vTaisyoKigyo(COL_KESSANBI , xIdxK)     = xKessan			'決算日
				Else
					'自企業以外のとき
					vTaisyoKigyo(COL_KIGYO , xIdxK) = Clng(Left(xTemp(xIdx) , 8))
					xSql = ""
					xSql = xSql & " SELECT 年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,週初日,週初曜日,決算月,決算日"
					xSql = xSql & "   FROM M_企業"
					xSql = xSql & "  WHERE 企業CD = " & Clng(Left(xTemp(xIdx) , 8))
					If cfMkArraySearchData(xSql,xCnt,xTempArray,False) <> SQL_SUCCESS Then
						Call csOutputLogTxt(err.number, "afGetTaisyoTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
						apintErrCd = 99
						Exit Function
					End If
					vTaisyoKigyo(COL_NENDOFLG , xIdxK)     = xTempArray(0,0)'年度ﾌﾗｸﾞ
					vTaisyoKigyo(COL_GATSUDOFLG , xIdxK)   = xTempArray(1,0)'月度ﾌﾗｸﾞ
					vTaisyoKigyo(COL_SYU_SYONICHI , xIdxK) = xTempArray(2,0)'週初日
					vTaisyoKigyo(COL_SYU_YOBI , xIdxK)     = xTempArray(3,0)'週初曜日
					vTaisyoKigyo(COL_KESSANBI , xIdxK)     = cfZeroFmt(Cint(xTempArray(4,0)),2) & "/" & cfZeroFmt(Cint(xTempArray(5,0)),2)
				End If	
				xOldKigyo = vTaisyoKigyo(COL_KIGYO , xIdxK)
				xIdxK     = xIdxK + 1
			End If
			'店舗CD集約
 			If Trim(vTaisyoKigyo(COL_TENPO , xIdxK-1)) = "" Then
 				vTaisyoKigyo(COL_TENPO , xIdxK-1) = Clng(right(xTemp(xIdx),4))
 			Else
 				vTaisyoKigyo(COL_TENPO , xIdxK-1) = vTaisyoKigyo(COL_TENPO , xIdxK-1) & "," & Clng(right(xTemp(xIdx) , 4))
			End If	
		Next
	End Select


	afGetTaisyoTenpo = True

End Function
%>

<%
Sub asGetHiduke()
'************************************************************************
'*  関数名　　　: Sub asGetHiduke()
'*  機能概要　　: 対象日付・累積日付を取得
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.22 新規作成 by 神田
'************************************************************************

	'対象期間指定
	If Cstr(apstrRdoHyoji) = "1" Then
		'年度指定
		Call asEditTaishoKikan(apstrDateF,apstrDateT,0)
		Call asEditTaishoKikan(apstrDateF_ZEN,apstrDateT_ZEN,1)
		
		apstrSyuCdF = cfGetWeekCd(apstrDateF,Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)),apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex),apTaisyoKigyo(COL_KESSANBI,apintIndex),Cint(apTaisyoKigyo(COL_NENDOFLG,apintIndex)),Cint(apTaisyoKigyo(COL_GATSUDOFLG,apintIndex)))
		apstrSyuCdT = cfGetWeekCd(apstrDateT,Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)),apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex),apTaisyoKigyo(COL_KESSANBI,apintIndex),Cint(apTaisyoKigyo(COL_NENDOFLG,apintIndex)),Cint(apTaisyoKigyo(COL_GATSUDOFLG,apintIndex)))
		apstrSyuCdF_ZEN = cfGetWeekCd(apstrDateF_ZEN,Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)),apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex),apTaisyoKigyo(COL_KESSANBI,apintIndex),Cint(apTaisyoKigyo(COL_NENDOFLG,apintIndex)),Cint(apTaisyoKigyo(COL_GATSUDOFLG,apintIndex)))
		apstrSyuCdT_ZEN = cfGetWeekCd(apstrDateT_ZEN,Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)),apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex),apTaisyoKigyo(COL_KESSANBI,apintIndex),Cint(apTaisyoKigyo(COL_NENDOFLG,apintIndex)),Cint(apTaisyoKigyo(COL_GATSUDOFLG,apintIndex)))
	Else
		Call asEditTaishoKikanByDate()
	End If

End Sub
%>

<%
Sub asEditTaishoKikan(vDayateF,vDayateT,vYearFlg)
'************************************************************************
'*  関数名　　　: Sub asEditTaishoKikan()
'*  機能概要　　: 開始日付と終了日付を取得
'*  引数　　　　: vDayateF : 開始日付(yyyy/mm/dd)
'*  　　　　　　: vDayateT:終了日付(yyyy/mm/dd)
'*  　　　　　　: vYearFlg:対象期間　0:今年　1:前年
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.22 新規作成 by 神田
'************************************************************************
Dim xYear
Dim xMonth
Dim xDay
Dim xSyoYoubi
Dim vDayateF_Next	'翌年の週初日（暦上）
Dim xTaisyoYear
Dim xNendoStart		'年度の開始日
Dim xNendoEnd		'年度の終了日

	'対象年
''	xTaisyoYear = Cint(apintYear) - Cint(apTaisyoKigyo(COL_NENDOFLG , apintIndex)) - vYearFlg
	Call csChangeNendo(apintYear ,Left(apTaisyoKigyo(COL_KESSANBI , apintIndex),2) ,Right(apTaisyoKigyo(COL_KESSANBI , apintIndex),2) ,apTaisyoKigyo(COL_NENDOFLG , apintIndex) ,apTaisyoKigyo(COL_GATSUDOFLG , apintIndex) ,xNendoStart ,xNendoEnd)
	xTaisyoYear = Left(xNendoStart,4) - vYearFlg

	'週初日
	xSyoYoubi = Weekday(xTaisyoYear & "/" & apTaisyoKigyo(COL_SYU_SYONICHI , apintIndex))
	
	'対象期間の開始日を求める
	If Cint(apTaisyoKigyo(COL_SYU_YOBI , apintIndex)) = xSyoYoubi Then
		'週初曜日=週初日の曜日区分の場合、週初日が開始日に
		xYear  = xTaisyoYear
		xMonth = Left(apTaisyoKigyo(COL_SYU_SYONICHI , apintIndex),2)
		xDay   = Right(apTaisyoKigyo(COL_SYU_SYONICHI , apintIndex),2)
	Else
		'<>の場合、週初曜日の日付を開始日に
		If Cint(apTaisyoKigyo(COL_SYU_YOBI , apintIndex)) < xSyoYoubi Then
			'週初曜日<週初日の曜日区分の場合
			xYear  = Datepart("yyyy",Dateadd("d",(xSyoYoubi-Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1,xTaisyoYear & "/" & apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex)))
			xMonth = Right("00" & Datepart("m",Dateadd("d",(xSyoYoubi-Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1,xTaisyoYear & "/" & apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex))),2)
			xDay   = Right("00" & Datepart("d",Dateadd("d",(xSyoYoubi-Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1,xTaisyoYear & "/" & apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex))),2)
		Else
			'週初曜日>週初日の曜日区分の場合
			xYear  = Datepart("yyyy",Dateadd("d",(xSyoYoubi+(7-Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex))))*-1,xTaisyoYear & "/" & apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex)))
			xMonth = Right("00" & Datepart("m",Dateadd("d",(xSyoYoubi+(7-Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex))))*-1,xTaisyoYear & "/" & apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex))),2)
			xDay   = Right("00" & Datepart("d",Dateadd("d",(xSyoYoubi+(7-Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex))))*-1,xTaisyoYear & "/" & apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex))),2)
		End If
	End If
	
	vDayateF = xYear & "/" & xMonth & "/" & xDay

	'翌年の週初日を求める
	xSyoYoubi = Weekday(xTaisyoYear+1 & "/" & apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex))
	
	'対象期間の開始日を求める
	If Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)) = xSyoYoubi Then
		'週初曜日=週初日の曜日区分の場合、週初日が開始日に
		xYear  = xTaisyoYear+1
		xMonth = Left(apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex),2)
		xDay   = Right(apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex),2)
	Else
		'<>の場合、週初曜日の日付を開始日に
		If Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)) < xSyoYoubi Then
			'週初曜日<週初日の曜日区分の場合
			xYear  = Datepart("yyyy",Dateadd("d",(xSyoYoubi-Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1,xTaisyoYear+1 & "/" & apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex)))
			xMonth = Right("00" & Datepart("m",Dateadd("d",(xSyoYoubi-Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1,xTaisyoYear+1 & "/" & apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex))),2)
			xDay   = Right("00" & Datepart("d",Dateadd("d",(xSyoYoubi-Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1,xTaisyoYear+1 & "/" & apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex))),2)
		Else
			'週初曜日>週初日の曜日区分の場合
			xYear  = Datepart("yyyy",Dateadd("d",(xSyoYoubi+(7-Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex))))*-1,xTaisyoYear+1 & "/" & apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex)))
			xMonth = Right("00" & Datepart("m",Dateadd("d",(xSyoYoubi+(7-Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex))))*-1,xTaisyoYear+1 & "/" & apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex))),2)
			xDay   = Right("00" & Datepart("d",Dateadd("d",(xSyoYoubi+(7-Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex))))*-1,xTaisyoYear+1 & "/" & apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex))),2)
		End If
	End If

	vDayateF_Next = xYear & "/" & xMonth & "/" & xDay
	
	'翌年の週初日から対象期間の終了日を求める
	xYear  = Datepart("yyyy",Dateadd("d",-1,vDayateF_Next))
	xMonth = Right("00" & Datepart("m",Dateadd("d",-1,vDayateF_Next)),2)
	xDay   = Right("00" & Datepart("d",Dateadd("d",-1,vDayateF_Next)),2)
	
	vDayateT = xYear & "/" & xMonth & "/" & xDay
	
End Sub
%>

<%
Sub asEditTaishoKikanByDate()
'************************************************************************
'*  関数名　　　: Sub asEditTaishoKikanByDate()
'*  機能概要　　: 開始日付と終了日付を取得
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.22 新規作成 by 神田
'************************************************************************
Dim xYear
Dim xMonth
Dim xDay	
Dim xStartDate
Dim xStartDateYoubi
Dim xSyuCD

	'当年--------------------------------------

	'期間開始日を取得
	xStartDate= Cint(apstrTaisyoYear) & _
				"/" & Right("0" & apstrTaisyoMonth,2) & _
				"/" & Right("0" & apstrTaisyoDay,2)
				
	xStartDateYoubi = Weekday(xStartDate)

	xYear  = Datepart("yyyy",DateAdd("d",(xStartDateYoubi-Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1,xStartDate))
	xMonth = Right("00" & Datepart("m",DateAdd("d",(xStartDateYoubi-Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1,xStartDate)),2)
	xDay   = Right("00" & Datepart("d",DateAdd("d",(xStartDateYoubi-Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1,xStartDate)),2)

	apstrDateF = xYear & "/" & xMonth & "/" & xDay

	
	'期間終了日を取得
	xStartDate = DateAdd("YYYY",1,xStartDate)
	
	xStartDateYoubi = Weekday(xStartDate)
	
	xYear  = Datepart("yyyy",DateAdd("d",(xStartDateYoubi-Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1-1,xStartDate))
	xMonth = Right("00" & Datepart("m",DateAdd("d",(xStartDateYoubi-Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1-1,xStartDate)),2)
	xDay   = Right("00" & Datepart("d",DateAdd("d",(xStartDateYoubi-Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1-1,xStartDate)),2)
	
	apstrDateT = xYear & "/" & xMonth & "/" & xDay


	'期間開始日、終了日から当年の週CD(FROM-TO)取得	
	apstrSyuCdF = cfGetWeekCd(apstrDateF,Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)),apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex),apTaisyoKigyo(COL_KESSANBI,apintIndex),Cint(apTaisyoKigyo(COL_NENDOFLG,apintIndex)),Cint(apTaisyoKigyo(COL_GATSUDOFLG,apintIndex)))
	apstrSyuCdT = cfGetWeekCd(apstrDateT,Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)),apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex),apTaisyoKigyo(COL_KESSANBI,apintIndex),Cint(apTaisyoKigyo(COL_NENDOFLG,apintIndex)),Cint(apTaisyoKigyo(COL_GATSUDOFLG,apintIndex)))
	

	'前年--------------------------------------	
	
	'当年の週CD(FROM-TO)から前年の週CD(FROM-TO)を取得
	apstrSyuCdF_ZEN = Clng(left(apstrSyuCdF,4))-1 & Right(apstrSyuCdF,2)
	apstrSyuCdT_ZEN = Clng(left(apstrSyuCdT,4))-1 & Right(apstrSyuCdT,2)
	
	'週CDから前年の開始日、終了日を取得

	'とりあえず前年の同日の週CD取得
	xStartDate= Cint(apstrTaisyoYear) - 1 & _
				"/" & Right("0" & apstrTaisyoMonth,2) & _
				"/" & Right("0" & apstrTaisyoDay,2)	
		
	xSyuCD = cfGetWeekCd(xStartDate,Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)),apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex),apTaisyoKigyo(COL_KESSANBI,apintIndex),Cint(apTaisyoKigyo(COL_NENDOFLG,apintIndex)),Cint(apTaisyoKigyo(COL_GATSUDOFLG,apintIndex)))

	'取得した週CDとマッチするまでループ	
	If Clng(xSyuCD) > Clng(apstrSyuCdF_ZEN) Then
		Do Until Clng(xSyuCD) <= Clng(apstrSyuCdF_ZEN)
			'一週間前に移動
			xStartDate = Format(DateAdd("d",-7,xStartDate),"YYYY/MM/DD")
			xSyuCD     = cfGetWeekCd(xStartDate,Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)),apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex),apTaisyoKigyo(COL_KESSANBI,apintIndex),Cint(apTaisyoKigyo(COL_NENDOFLG,apintIndex)),Cint(apTaisyoKigyo(COL_GATSUDOFLG,apintIndex)))
		Loop
	Else
		Do Until Clng(xSyuCD) >= Clng(apstrSyuCdF_ZEN)
			'一週間後に移動
			xStartDate = Format(DateAdd("d",7,xStartDate),"YYYY/MM/DD")
			xSyuCD     = cfGetWeekCd(xStartDate,Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)),apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex),apTaisyoKigyo(COL_KESSANBI,apintIndex),Cint(apTaisyoKigyo(COL_NENDOFLG,apintIndex)),Cint(apTaisyoKigyo(COL_GATSUDOFLG,apintIndex)))
		Loop
	End If

	'週CDのマッチした日の曜日と週初曜日から、週初日（開始日）を取得
	xStartDateYoubi = Weekday(xStartDate)

	xYear  = Datepart("yyyy",DateAdd("d",(xStartDateYoubi-Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1,xStartDate))
	xMonth = Right("00" & Datepart("m",DateAdd("d",(xStartDateYoubi-Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1,xStartDate)),2)
	xDay   = Right("00" & Datepart("d",DateAdd("d",(xStartDateYoubi-Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1,xStartDate)),2)

	apstrDateF_ZEN = xYear & "/" & xMonth & "/" & xDay

	
	'前年期間終了日を取得
	xStartDate = DateAdd("YYYY",1,xStartDate)
	
	xStartDateYoubi = Weekday(xStartDate)
	
	xYear  = Datepart("yyyy",DateAdd("d",(xStartDateYoubi-Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1-1,xStartDate))
	xMonth = Right("00" & Datepart("m",DateAdd("d",(xStartDateYoubi-Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1-1,xStartDate)),2)
	xDay   = Right("00" & Datepart("d",DateAdd("d",(xStartDateYoubi-Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)))*-1-1,xStartDate)),2)
	
	apstrDateT_ZEN = xYear & "/" & xMonth & "/" & xDay

End Sub
%>

<%
Function afMakeWkTbl(vSystemDate)
'************************************************************************
'*  関数名　　　: Function afMakeWkTbl()
'*  機能概要　　: ﾜｰｸ登録処理
'*  引数　　　　: vSystemDate : 登録日付
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.22 新規作成 by 神田
'************************************************************************
Dim xTenpoArray()
Dim xSql
Dim xCnt
Dim xIdx
Dim xIdxSyu
Dim xIdxZenSyu
Dim xSyuCd
Dim xZenSyuCd
Dim xSyuSyonichi
Dim xSyuSyonichi_ZEN
Dim xKikan
Dim xTaisyoTenpoCd
Dim xUriage				'表示金額("純売上" or "総売上")
Dim xJoinSql
Dim xItemKigyoCd_L
Dim xItemKigyoNm_L
Dim xItemKigyoDisp_R
Dim xItemTenpoNm
Dim xJissekiKigyoCd


	afMakeWkTbl = False

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next


	'----------------------------------------------
	'　表示金額を設定
	'----------------------------------------------
	Select Case Cstr(apintUriage)
		Case "1"
		'純売上(税込)
			xUriage = "A_日別売上F.純売上 + A_日別売上F.消費税"
		Case "2"
		'純売上(税抜)
			xUriage = "A_日別売上F.純売上"
		Case "3"
		'総売上(税込)
			xUriage = "A_日別売上F.総売上 + A_日別売上F.消費税 + A_日別売上F.値割引税"
		Case "4"
		'総売上(税抜)
			xUriage = "A_日別売上F.総売上"
	End Select

	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(aplngLogonKigyoCd, apstrTenpoCd, apstrKigyoKbn, "WA_対象店舗", "企業CD", "店舗CD" _
						, xJoinSql, xItemKigyoCd_L, xItemKigyoNm_L, xItemKigyoDisp_R _
						, xItemTenpoNm, False) Then
		'ｴﾗｰ
		apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
		Exit Function
	End If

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


	'対象店舗のうち、ﾃﾞｰﾀのある店舗を取得
	xSql = ""
	xSql = xSql & " SELECT A_日別売上F.店舗CD"
	'実績ﾃｰﾌﾞﾙ取得開始日は前年対象開始日 ,取得終了日は対象終了日をｾｯﾄ
	xSql = xSql & "   FROM " & cfGetJissekiDataSubQuery("A_日別売上F",apstrDateF_ZEN,apstrDateT, _
	                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
	                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
	xSql = xSql & "  WHERE A_日別売上F.企業CD = " & apTaisyoKigyo(COL_KIGYO,apintIndex)
	xSql = xSql & "    AND A_日別売上F.店舗CD IN (" & apTaisyoKigyo(COL_Tenpo,apintIndex) & ")"
	xSql = xSql & "    AND (週CD BETWEEN '" & apstrSyuCdF & "' AND '" & apstrSyuCdT & "'"			'当年実績
	xSql = xSql & "      OR 週CD BETWEEN '" & apstrSyuCdF_ZEN & "' AND '" & apstrSyuCdT_ZEN & "')"	'前年実績
	xSql = xSql & "  UNION"
	xSql = xSql & " SELECT A_日別売上予算F.店舗CD"
	'実績ﾃｰﾌﾞﾙ取得開始日は対象開始日 ,取得終了日は対象終了日をｾｯﾄ
	xSql = xSql & "   FROM " & cfGetJissekiDataSubQuery("A_日別売上予算F",apstrDateF,apstrDateT, _
	                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
	                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
	xSql = xSql & "  WHERE A_日別売上予算F.企業CD = " & apTaisyoKigyo(COL_KIGYO,apintIndex)
	xSql = xSql & "    AND A_日別売上予算F.店舗CD IN (" & apTaisyoKigyo(COL_Tenpo,apintIndex) & ")"
	xSql = xSql & "    AND A_日別売上予算F.売上日 BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'" '当年予算
	Select Case cfMkArraySearchData(xSql,xCnt,xTenpoArray,false)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afMakeWkTbl(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = 99
		Exit Function
	Case SQL_DATA_NONE
		apintErrCd = 10
		afMakeWkTbl = True
		Exit Function
	Case SQL_SUCCESS
		For xIdx = 0 To Ubound(xTenpoArray,2)
			'対象店舗CDｶﾝﾏ編集
			If xIdx = 0 Then
				xTaisyoTenpoCd = xTenpoArray(0,xIdx)
			Else
				xTaisyoTenpoCd = xTaisyoTenpoCd & "," & xTenpoArray(0,xIdx)
			End If 
		Next
	End Select
	
	If Trim(apstrRdoHyoji) = "1" Then
		xKikan = "対象年 ： " & Left(apintYear,4) & "年度　" 
	Else
		xKikan = "対象期間 ： "
	End If
	xKikan = xKikan & Left(apstrDateF,4) & "年" & Mid(apstrDateF,6,2) & "月" & Right(apstrDateF,2) & "日" & _
	         " ～ " & Left(apstrDateT,4) & "年" & Mid(apstrDateT,6,2) & "月" & Right(apstrDateT,2) & "日" 


	'ﾃﾞｰﾀがあった店舗に対しては、全週CDのﾚｺｰﾄﾞを作成する（ﾃﾞｰﾀがない週のものも作成）
	xSyuCd = Clng(apstrSyuCdF) - 1
	xIdxZenSyu = 0
	For xIdxSyu	= 0 To 54
		'最終週CDまできたら抜ける
		If Clng(xSyuCd) >= Clng(apstrSyuCdT) Then
			Exit for
		End If
			
		'週初日
		xSyuSyonichi = Format(DateAdd("D",7*xIdxSyu,apstrDateF),"yyyy/mm/dd")
		'週CD
		If Trim(apstrRdoHyoji) = "1" Then	'年度指定時、第1週からカウントアップ
			xSyuCd = Clng(xSyuCd) + 1
		Else								'日付指定時、週CD毎回取得（年度またぎ時にずれることを防ぐため）
			xSyuCd = cfGetWeekCd(xSyuSyonichi,Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)),apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex),apTaisyoKigyo(COL_KESSANBI,apintIndex),Cint(apTaisyoKigyo(COL_NENDOFLG,apintIndex)),Cint(apTaisyoKigyo(COL_GATSUDOFLG,apintIndex)))
		End If
			
		'週初日(前年)
		xSyuSyonichi_ZEN = Format(DateAdd("D",7*xIdxZenSyu,apstrDateF_ZEN),"yyyy/mm/dd")
		'計算で算出した週初日(前年)の週が存在するかﾁｪｯｸ
		xZenSyuCd = cfGetWeekCd(xSyuSyonichi_ZEN,Cint(apTaisyoKigyo(COL_SYU_YOBI,apintIndex)),apTaisyoKigyo(COL_SYU_SYONICHI,apintIndex),apTaisyoKigyo(COL_KESSANBI,apintIndex),Cint(apTaisyoKigyo(COL_NENDOFLG,apintIndex)),Cint(apTaisyoKigyo(COL_GATSUDOFLG,apintIndex)))
		If Clng(Right(xSyuCd,2)) <> Clng(Right(xZenSyuCd,2)) Then
			'前年度の週CDが存在しない
			xSyuSyonichi_ZEN = ""
			xIdxZenSyu = xIdxZenSyu - 1
		End If

		'ﾜｰｸ情報INSERT（週情報と、予算をまず登録）
		xSql = "INSERT INTO SVA_週別予算実績表2("
		xSql = xSql & "  SESSIONID"
		xSql = xSql & " ,作成日時"
		xSql = xSql & " ,企業CD"
		xSql = xSql & " ,店舗CD"
		xSql = xSql & " ,店舗名称"
		xSql = xSql & "     , 企業CDL"
		xSql = xSql & "     , 企業名称L"
		xSql = xSql & "     , 企業名称R"
		xSql = xSql & " ,週CD"
		xSql = xSql & " ,週初日"
		xSql = xSql & " ,前年週初日"
		xSql = xSql & " ,予算客数"
		xSql = xSql & " ,予算金額"
		xSql = xSql & " ,実績客数"
		xSql = xSql & " ,実績金額"
		xSql = xSql & " ,前年実績客数"
		xSql = xSql & " ,前年実績金額"
		xSql = xSql & " ,実週CD"
		xSql = xSql & " ,対象期間"
		xSql = xSql & " ,週初年月日"
		xSql = xSql & " ,前年週初年月日"
		xSql = xSql & " )"
		xSql = xSql & " SELECT '" & Session.SessionID & "'"
		xSql = xSql & " ,'" & vSystemDate & "'"
		xSql = xSql & " ,WA_対象店舗.企業CD"
		xSql = xSql & " ,WA_対象店舗.店舗CD"
	    xSql = xSql & "     , " & xItemTenpoNm     & " AS 店舗名称"
	    xSql = xSql & "     , " & xItemKigyoCd_L   & " AS 企業CDL"
	    xSql = xSql & "     , " & xItemKigyoNm_L   & " AS 企業名称L"
	    xSql = xSql & "     , " & xItemKigyoDisp_R & " AS 企業表示R"
		xSql = xSql & " ,'" & Right("0" & xIdxSyu+1,2) & "'"
		xSql = xSql & ",'" & Right(xSyuSyonichi,5) & "'"
		xSql = xSql & " ,'" & Right(xSyuSyonichi_ZEN,5) & "'"
		xSql = xSql & " ,ISNULL(予算客数,0)"
		xSql = xSql & " ,ISNULL(予算金額,0)"
		xSql = xSql & " ,0"
		xSql = xSql & " ,0"
		xSql = xSql & " ,0"
		xSql = xSql & " ,0"
		xSql = xSql & " ,'" & xSyuCd & "' AS 実週CD"
		xSql = xSql & " ,'" & xKikan & "' AS 対象期間 "
		xSql = xSql & " ,'" & xSyuSyonichi & "' AS 週初年月日"
		xSql = xSql & " ,'" & xSyuSyonichi_ZEN & "' AS 前年週初年月日"
		xSql = xSql & " FROM ("
		xSql = xSql & "   SELECT 企業CD,店舗CD,店舗名称"
		xSql = xSql & "     FROM M_店舗 " 
		xSql = xSql & "    WHERE 企業CD = " & apTaisyoKigyo(COL_KIGYO,apintIndex)
		xSql = xSql & "      AND 店舗CD IN (" & xTaisyoTenpoCd & ")"
		xSql = xSql & ") WA_対象店舗 "
	    xSql = xSql & xJoinSql
		'予算JOIN
		xSql = xSql & " LEFT JOIN ("
		xSql = xSql & "  SELECT 企業CD,店舗CD,SUM(客数) 予算客数,SUM(金額) 予算金額"
		'実績ﾃｰﾌﾞﾙ取得開始日,取得終了日はその週の開始･終了日をｾｯﾄ
		xSql = xSql & "   FROM " & cfGetJissekiDataSubQuery("A_日別売上予算F",xSyuSyonichi,Format(DateAdd("D",6,xSyuSyonichi),"yyyy/mm/dd"), _
		                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
		                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
		xSql = xSql & "   WHERE A_日別売上予算F.企業CD = " & apTaisyoKigyo(COL_KIGYO,apintIndex)
		xSql = xSql & "     AND A_日別売上予算F.店舗CD IN (" & xTaisyoTenpoCd & ")"
		xSql = xSql & "     AND 売上日 BETWEEN '" & xSyuSyonichi & "' AND '" & Format(DateAdd("D",6,xSyuSyonichi),"yyyy/mm/dd") & "'"
		xSql = xSql & "   GROUP BY 企業CD,店舗CD"
		xSql = xSql & ") A_日別売上予算F"
		xSql = xSql & "  ON  WA_対象店舗.企業CD=A_日別売上予算F.企業CD "
		xSql = xSql & "  AND WA_対象店舗.店舗CD=A_日別売上予算F.店舗CD "

		objConn.EXECUTE xSql, xCnt
		If err <> 0 Then
			'ﾛｸﾞ
			Call csOutputLogTxt(err.number, "afMakeWkTbl(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		End If
		
		xIdxZenSyu = xIdxZenSyu + 1
	Next

		
	'当年実績と前年実績をUPDATE
	xSql = ""
	xSql = xSql & " UPDATE SVA_週別予算実績表2 SET "
	xSql = xSql & " 実績客数 = ISNULL(A_当年売上F.実績客数,0)"
	xSql = xSql & ",実績金額 = ISNULL(A_当年売上F.実績金額,0)"
	xSql = xSql & ",前年実績客数 = ISNULL(A_前年売上F.前年実績客数,0)"
	xSql = xSql & ",前年実績金額 = ISNULL(A_前年売上F.前年実績金額,0)"
	xSql = xSql & " FROM SVA_週別予算実績表2"
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & "   SELECT 企業CD"
	xSql = xSql & "         ,店舗CD"
	xSql = xSql & "         ,RIGHT(A_日別売上F.週CD,2) 週CD"
	xSql = xSql & "         ,SUM(A_日別売上F.客数) AS 実績客数"
	xSql = xSql & "         ,SUM(" & xUriage & ") AS 実績金額"
	'実績ﾃｰﾌﾞﾙ取得開始日は対象開始日 ,取得終了日は対象終了日をｾｯﾄ
	xSql = xSql & "   FROM " & cfGetJissekiDataSubQuery("A_日別売上F",apstrDateF,apstrDateT, _
	                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
	                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
	xSql = xSql & "   WHERE A_日別売上F.企業CD = " & apTaisyoKigyo(COL_KIGYO,apintIndex)
	xSql = xSql & "     AND A_日別売上F.店舗CD IN (" & apTaisyoKigyo(COL_Tenpo,apintIndex) & ")"
	xSql = xSql & "     AND 週CD BETWEEN '" & apstrSyuCdF & "' AND '" & apstrSyuCdT & "'"
	xSql = xSql & "   GROUP BY 企業CD,店舗CD,Right(A_日別売上F.週CD,2)) AS A_当年売上F"
	xSql = xSql & "  ON  SVA_週別予算実績表2.企業CD = A_当年売上F.企業CD "
	xSql = xSql & "  AND SVA_週別予算実績表2.店舗CD = A_当年売上F.店舗CD "
	xSql = xSql & "  AND RIGHT(SVA_週別予算実績表2.実週CD,2)=A_当年売上F.週CD "
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & "   SELECT 企業CD"
	xSql = xSql & "         ,店舗CD"
	xSql = xSql & "         ,RIGHT(A_日別売上F.週CD,2) 週CD"
	xSql = xSql & "         ,SUM(A_日別売上F.客数) AS 前年実績客数"
	xSql = xSql & "         ,SUM(" & xUriage & ") AS 前年実績金額"
	'実績ﾃｰﾌﾞﾙ取得開始日は対象開始日 ,取得終了日は対象終了日をｾｯﾄ
	xSql = xSql & "   FROM " & cfGetJissekiDataSubQuery("A_日別売上F",apstrDateF_ZEN,apstrDateT_ZEN, _
	                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
	                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
	xSql = xSql & "   WHERE A_日別売上F.企業CD = " & apTaisyoKigyo(COL_KIGYO,apintIndex)
	xSql = xSql & "     AND A_日別売上F.店舗CD IN (" & apTaisyoKigyo(COL_Tenpo,apintIndex) & ")"
	xSql = xSql & "     AND 週CD BETWEEN '" & apstrSyuCdF_ZEN & "' AND '" & apstrSyuCdT_ZEN & "'"
	xSql = xSql & "   GROUP BY 企業CD,店舗CD,RIGHT(A_日別売上F.週CD,2)) AS A_前年売上F"
	xSql = xSql & "  ON  SVA_週別予算実績表2.企業CD = A_前年売上F.企業CD "
	xSql = xSql & "  AND SVA_週別予算実績表2.店舗CD = A_前年売上F.店舗CD "
	xSql = xSql & "  AND RIGHT(SVA_週別予算実績表2.実週CD,2) = A_前年売上F.週CD "
	xSql = xSql & " WHERE SVA_週別予算実績表2.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND SVA_週別予算実績表2.作成日時 = '" & vSystemDate & "'"
	xSql = xSql & "   AND SVA_週別予算実績表2.企業CD = " & apTaisyoKigyo(COL_KIGYO,apintIndex)
	xSql = xSql & "   AND SVA_週別予算実績表2.店舗CD IN (" & apTaisyoKigyo(COL_Tenpo,apintIndex) & ")"

	objConn.EXECUTE xSql, xCnt
	If err <> 0 Then
		'ﾛｸﾞ
		Call csOutputLogTxt(err.number, "afMakeWkTbl(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = 99
		Exit Function
	End If

	
	afMakeWkTbl = true
	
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
'*  更新履歴　　: Rev 11.7.22 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xTemp()
Dim xResult

	'週CDに対して週初日が一通りでない場合、総合計出力しない（複数企業で決算日、週初日等の設定が異なる場合）
	xSql = ""
	xSql = xSql & " SELECT 週CD,週初日,前年週初日 "
	xSql = xSql & "   FROM SVA_週別予算実績表2"
	xSql = xSql & "  WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "    AND 作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "    AND 週CD = 1"
	xSql = xSql & "  GROUP BY 週CD,週初日,前年週初日"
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
Function afMakeGoukeiWkTbl()
'************************************************************************
'*  関数名　　　: Function afMakeGoukeiWkTbl()
'*  機能概要　　: WKﾃﾞｰﾀ(総合計)作成
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.22 新規作成 by 神田
'************************************************************************
Dim xSql 
Dim xCnt

On Error Resume Next

	afMakeGoukeiWkTbl= False

	xSql = ""
	xSql = xSql & " INSERT INTO SVA_週別予算実績表2 ("
	xSql = xSql & "  SESSIONID"
	xSql = xSql & " ,作成日時"
	xSql = xSql & " ,企業CD"
	xSql = xSql & " ,店舗CD"
	xSql = xSql & " ,店舗名称"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 企業名称R"
	xSql = xSql & " ,週CD"
	xSql = xSql & " ,週初日"
	xSql = xSql & " ,予算客数"
	xSql = xSql & " ,予算金額"
	xSql = xSql & " ,実績客数"
	xSql = xSql & " ,実績金額"
	xSql = xSql & " ,前年週初日"
	xSql = xSql & " ,前年実績客数"
	xSql = xSql & " ,前年実績金額"
	xSql = xSql & " ,対象期間"
	xSql = xSql & " ,実週CD"
	xSql = xSql & " ,週初年月日"
	xSql = xSql & " ,前年週初年月日"
	xSql = xSql & " )"
	xSql = xSql & " SELECT SESSIONID"
	xSql = xSql & "       ,作成日時"
	xSql = xSql & "       ,99999999 企業CD"
	xSql = xSql & "       ,99999 店舗CD"
	xSql = xSql & "       ,'' 店舗名称"
	'企業Lは表示させる
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	'企業Rは非表示
	xSql = xSql & "     , NULL"
	xSql = xSql & "       ,週CD"
	xSql = xSql & "       ,週初日"
	xSql = xSql & "       ,SUM(予算客数)"
	xSql = xSql & "       ,SUM(予算金額)"
	xSql = xSql & "       ,SUM(実績客数)"
	xSql = xSql & "       ,SUM(実績金額)"
	xSql = xSql & "       ,前年週初日"
	xSql = xSql & "       ,SUM(前年実績客数)"
	xSql = xSql & "       ,SUM(前年実績金額)"
	xSql = xSql & "       ,対象期間"
	xSql = xSql & "       ,実週CD"
	xSql = xSql & "       ,週初年月日"
	xSql = xSql & "       ,前年週初年月日"
	xSql = xSql & "  FROM SVA_週別予算実績表2"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrCreateDate & "'" 
	xSql = xSql & " GROUP BY SESSIONID"
	xSql = xSql & "         ,作成日時"
	xSql = xSql & "         , 企業CDL"
	xSql = xSql & "         , 企業名称L"
	xSql = xSql & "         ,週CD"
	xSql = xSql & "         ,週初日"
	xSql = xSql & "         ,前年週初日"
	xSql = xSql & "         ,対象期間"
	xSql = xSql & "         ,実週CD"
	xSql = xSql & "         ,週初年月日"
	xSql = xSql & "         ,前年週初年月日"
	If Cstr(SESSION("PROCID")) = P_CON_HONBU Then
		xSql = xSql & ",企業CD"
	End If
	
	objConn.EXECUTE xSql, xCnt
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afMakeGoukeiWkTbl(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = 99
		Exit Function
	End If	

	afMakeGoukeiWkTbl= True

End Function
%>

<%
Function afInsertWkData_Graph()
'************************************************************************
'*  関数名　　　: Function afInsertWkData_Graph()
'*  機能概要　　: WKﾃﾞｰﾀ(ｸﾞﾗﾌ)作成
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.22 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xTitle
Dim xTenpoArray
Dim xKikan
	
	afInsertWkData_Graph = False

On Error Resume Next

	'グラフタイトル(店舗名称)設定
	xTenpoArray = Split(apstrSelTenpoIdx,",")
	
	'タイトルの設定
	xTitle = ""
	xTitle = xTitle & "予算実績表（週別）"
	If apstrTenpoNoSelectFlg = "NOSELECT" Then
		'店舗選択無し
		xTitle = xTitle & "【全店舗合計】"
	ElseIf Ubound(xTenpoArray) > 0 Then
		'店舗複数選択
		xTitle = xTitle & "【合計】"
	Else
		'単一店舗選択
		xTitle = xTitle & "【' + 店舗名称 + '】"
	End If

	If Trim(apstrRdoHyoji) = "1" Then
		'年度指定
		xTitle = xTitle & CStr(apintYear) & "年"
	Else
		xKikan = xKikan & Left(apstrDateF,4) & "年" & Mid(apstrDateF,6,2) & "月" & Right(apstrDateF,2) & "日" & _
		         " ～ " & Left(apstrDateT,4) & "年" & Mid(apstrDateT,6,2) & "月" & Right(apstrDateT,2) & "日" 
		xTitle = xTitle & xKikan
	End If

	Select Case apintSort
		Case 1
			xTitle = xTitle & "（週順）"
		Case 2
			xTitle = xTitle & "（金額順）"
		Case 3
			xTitle = xTitle & "（客数順）"
	End Select

	'データ登録
	'SQL作成
	xSql = ""
	xSql = xSql & "INSERT INTO SVA_G週別予算実績表"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , タイトル"
	xSql = xSql & "     , 改頁区分"
	xSql = xSql & "     , 週CD"
	xSql = xSql & "     , 予算客数"
	xSql = xSql & "     , 予算金額"
	xSql = xSql & "     , 実績客数"
	xSql = xSql & "     , 実績金額"
	xSql = xSql & "     , 前年実績客数"
	xSql = xSql & "     , 前年実績金額 ) "
	xSql = xSql & "SELECT SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , '" & xTitle & "'"
	xSql = xSql & "     , (ROW_NUMBER() OVER (ORDER BY"
	Select Case Cstr(apintSort)
		Case "1"	'週順
			xSql = xSql & "  週CD ASC"
		Case "2"	'金額順
			xSql = xSql & "  SUM(実績金額) DESC"
			xSql = xSql & ", 週CD ASC"
		Case "3"	'客数順
			xSql = xSql & "  SUM(実績客数) DESC"
			xSql = xSql & ", 週CD ASC"
	End Select
	xSql = xSql & "       ) - 1) / " & CStr(apintWeekPerPage)
	xSql = xSql & "     , 週CD + '週'"
	xSql = xSql & "     , SUM(予算客数) AS 予算客数"
	xSql = xSql & "     , SUM(予算金額) AS 予算金額"
	xSql = xSql & "     , SUM(実績客数) AS 実績客数"
	xSql = xSql & "     , SUM(実績金額) AS 実績金額"
	xSql = xSql & "     , SUM(前年実績客数) AS 前年実績客数"
	xSql = xSql & "     , SUM(前年実績金額) AS 前年実績金額"
	xSql = xSql & "  FROM SVA_週別予算実績表2"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrCreateDate & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 週CD"
	If Not(apstrTenpoNoSelectFlg = "NOSELECT") And Not (Ubound(xTenpoArray) > 0) Then
		'単一店舗選択時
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
Sub asCreateHtml_Jouken()
'************************************************************************
'*  関数名　　　: Function asCreateHtml_Jouken()
'*  機能概要　　: 検索条件HTML作成
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.22 新規作成 by 神田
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
			xHyoujiJun = "週順"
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
		<td width="60px">対象日</td>
		<td>：&nbsp;&nbsp;</td>
		<td id="taishoubi"></td>
		<td style="padding-left:50px;">表示順&nbsp;&nbsp;：&nbsp;&nbsp;<%=xHyoujiJun%></td>
		<td style="padding-left:50px;">表示条件&nbsp;&nbsp;：&nbsp;&nbsp;<%=xHyoujiJouken%></td>
	</tr>
<%	If Cstr(xKigyoTitle) <> "" Then%>
	<tr>
		<td width="60px"><%= xKigyoTitle %></td>
		<td>：&nbsp;&nbsp;</td>
		<td id="kigyoumei" colspan="3"></td>
	</tr>
<%	End If%>

<%	If Cstr(Session("wk_ComType")) <> CON_TENPO Then%>
	<tr>
		<td width="60px">店舗名</td>
		<td>：&nbsp;&nbsp;</td>
		<td colspan="3">
			<select id="selTenpo_meisai" class="sel_MeisaiTenpo">
				<%Call csMakeList(apstrMeisaiTenpoList, 0, 1, Null, False, aplngMeisaiTenpoCnt)%>
			</select>
		</td>
	</tr>
<%	Else%>
	    <input type="hidden" id="selTenpo_meisai" value="<%= cfZeroFmt(aplngLogonKigyoCd,8) & cfZeroFmt(apstrTenpoCd,5) %>">
<%	End If%>
</table>
</div>

<!-- PDF出力ﾎﾞﾀﾝ表示 -->
<br>
<table>
	<tr>
<%	If Cstr(Session("wk_ComType")) <> CON_TENPO Then%>
<%		If Cstr(apintRdoShuturyoku) <> "1" Then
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
            $("#divMeisaiForPDF").load("../tar190/crw.asp"
				, {
				processing		: <%= P_CON_PHASE_PDFALL %>
				,selKigyo       : <%= aplngSelKigyoCd %>
				,CreateDate		: "<%= apstrCreateDate %>"
				,rdoSort        : <%= apintSort %>
				,rdoUriage      : <%= apintUriage %>
				,rdoShuturyoku  : <%= apintRdoShuturyoku %>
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
            $("#divMeisaiForPDF").load("../tar190/crw.asp"
				, {
				processing		: <%= P_CON_PHASE_PDFSELECT %>
				,selKigyo       : <%= aplngSelKigyoCd %>
				,selMeisaiTenpo : jTenpoCD
				,CreateDate		: "<%= apstrCreateDate %>"
				,rdoSort        : <%= apintSort %>
				,rdoUriage      : <%= apintUriage %>
				,rdoShuturyoku  : <%= apintRdoShuturyoku %>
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
		jTenpoCD = $("#selTenpo_meisai option:selected").val()
	}else{
		//店舗ﾛｸﾞｲﾝ時
		jTenpoCD = $("#selTenpo_meisai").val()
	}

    //ボタン非表示
    asDisplayProcessing(false,true,false);

	//Ajax処理
	$("#divMeisai_meisai").load("../tar190/crw.asp"
		, {
		processing      : <%= P_CON_PHASE_CHANGEPAGE %>
		,selKigyo       : <%= aplngSelKigyoCd %>
		,selMeisaiTenpo : jTenpoCD
		,CreateDate     : "<%= apstrCreateDate %>"
		,rdoSort        : <%= apintSort %>
		,rdoUriage      : <%= apintUriage %>
		,rdoShuturyoku  : <%= apintRdoShuturyoku %>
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
				$("#kigyoumei").text('');
				$("#taishoubi").css('width','250px');
	 		}
		}
	})
}

//DrillDown用Cookie保存
function asSetCookieForDrillDown(vWeekDate){

var kensakudata = new Array();
var jBackFlg;
var jCookieCount;
var jYear;
var jMonth;
var jDay;
var jTenpoCD;
var jKigyoCd;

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

	if ('<%= apintYear %>' != ''){
		jYear  = '<%= apintYear %>';
		jMonth = '';
		jDay   = '';
	}else{
		jYear  = '<%= apstrTaisyoYear %>';
		jMonth = '<%= apstrTaisyoMonth %>';
		jDay   = '<%= apstrTaisyoDay %>';
	}

	jBackFlg     = document.frmKensaku.hidBackflg.value;
    jCookieCount = document.frmKensaku.hidCookieCount.value

	//検索条件
	kensakudata['rdoSortOrder190']  = '<%= apintSort %>'		//表示順
	kensakudata['KigyoCd']          = '<%= aplngSelKigyoCd %>'	//企業名
	kensakudata['TenpoCd']          = '<%= apstrSelTenpoIdx %>'	//店舗名
	kensakudata['rdoUriage']        = '<%= apintUriage %>'		//表示条件
	kensakudata['rdoYearDayJyoken'] = '<%= apstrRdoHyoji %>'	//対象期間
	kensakudata['selFromYear']      = jYear						//対象期間(年)
	kensakudata['selFromMonth']     = jMonth					//対象期間(月)
	kensakudata['selFromDay']       = jDay						//対象期間(日)
	kensakudata['selPage']          = '<%= apintWeekPerPage %>'	//グラフ表示
	kensakudata['rdoShuturyoku']    = '<%= apintRdoShuturyoku %>'//出力内容

	//明細条件
	kensakudata['MeisaiselKigyo']   = jKigyoCd	//明細企業CD
	kensakudata['MeisaiselTenpo']   = jTenpoCD	//明細店舗CD

	//--- ﾄﾞﾘﾙﾀﾞｳﾝ用項目
	kensakudata['hidDispCount']	  = document.frmKensaku.hidDispCount.value;
	kensakudata['hidCookieCount'] = document.frmKensaku.hidCookieCount.value;
	kensakudata['hidBackflg']	  = document.frmKensaku.hidBackflg.value;
	kensakudata['hidKensakuOn']	  = document.frmKensaku.hidKensakuOn.value;
	kensakudata['hidSeniMot']	  = document.frmKensaku.hidSeniMot.value;

	//選択した年月日を渡す
	document.frmKensaku.hidUriageDate.value = vWeekDate;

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
'*  関数名　　　: Sub asCreateHtml_Meisai()
'*  機能概要　　: 明細画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.22 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xTaishoubi
Dim xKigyoumei

	'対象日のｾｯﾄ
	xTaishoubi = Replace(apstrMeisaiData(P_CON_WA_TAISHO_KIKAN , 0),"対象年 ： ","")
	'企業名のｾｯﾄ
	xKigyoumei = Replace(apstrMeisaiData(P_CON_WA_KIGYO_NAME , 0),"企業(R)  : ","")
	xKigyoumei = Replace(xKigyoumei,"企業(E)  : ","")
	xKigyoumei = Replace(xKigyoumei,Clng(Left(apstrMeisaiTenpoCd,8)),"")
%>
<!-- 明細 -->
<br>
<table class="tbl_radius tbl_shadow tbl_center tableMeisai" width="1180px" style="margin:5px;">
<colgroup>
	<col width="80px" nowrap><%'売上週%>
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
	<col width="65px" nowrap><%'前年同週%>
	<col width="70px" nowrap><%'客数%>
	<col width="70px" nowrap><%'前年比%>
	<col width="90px" nowrap><%'客単価%>
	<col width="90px" nowrap><%'金額%>
	<col width="70px" nowrap><%'前年比%>
</colgroup>
	<thead>
		<tr height="28px">
			<td class="cell_header cell_center" rowspan="2">売上週</td>
			<td class="cell_header cell_center" colspan="3">予算</td>
			<td class="cell_header cell_center" colspan="5">実績</td>
			<td class="cell_header cell_center" colspan="6">前年実績</td>
		</tr>
		<tr height="28px">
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
			<td class="cell_header cell_center" nowrap>前年同週</td>
			<td class="cell_header cell_center">客数</td>
			<td class="cell_header cell_center">前年比</td>
			<td class="cell_header cell_center">客単価</td>
			<td class="cell_header cell_center">金額</td>
			<td class="cell_header cell_center">前年比</td>
		</tr>
	</thead>
	<tbody>
<%For xIdx = 0 To Ubound(apstrMeisaiData,2)
	If apstrMeisaiData(P_CON_WA_WEEK,xIdx) <> "合計" Then%>
		<tr height="28px">
			<td class="cell_center" nowrap>
			<%If Clng(Right(apstrMeisaiTenpoCd,5)) <> 99999 OR apstrLinkURLFlg = "1" Then%>
				<a href="#" class="link" onclick="asLinkClick('<%= apstrMeisaiData(P_CON_WA_WEEEK_DATE,xIdx) %>')">
					<%= apstrMeisaiData(P_CON_WA_WEEK,xIdx) %></a>
			<%Else%>
					<%= apstrMeisaiData(P_CON_WA_WEEK,xIdx) %>
			<%End If%>
			</td>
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
			<td class="cell_center">
			<%If Clng(Right(apstrMeisaiTenpoCd,5)) <> 99999 OR apstrLinkURLFlg = "1" Then%>
				<a href="#" class="link" onclick="asLinkClick('<%= apstrMeisaiData(P_CON_WA_PAST_WEEK_DATE,xIdx) %>')">
					<%= apstrMeisaiData(P_CON_WA_PAST_WEEK,xIdx) %></a>
			<%Else%>
					<%= apstrMeisaiData(P_CON_WA_PAST_WEEK,xIdx) %>
			<%End If%>
			</td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_KYAKU,xIdx),0,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_HI_KYAKU,xIdx),1,-1,0,-1) %>%</td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_TANKA,xIdx),0,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_KIN,xIdx),0,-1,0,-1) %></td>
			<td class="cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_HI_KIN,xIdx),1,-1,0,-1) %>%</td>
		</tr>
<%	Else%>
	</tbody>
	<tfoot>
		<tr height="28px">
			<td class="cell_header cell_center">合計</td>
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
			<td class="sub_cell_field cell_right"><%= apstrMeisaiData(P_CON_WA_PAST_WEEK,xIdx) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_KYAKU,xIdx),0,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_HI_KYAKU,xIdx),1,-1,0,-1) %>%</td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_TANKA,xIdx),0,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_KIN,xIdx),0,-1,0,-1) %></td>
			<td class="sub_cell_field cell_right"><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_HI_KIN,xIdx),1,-1,0,-1) %>%</td>
		</tr>
	</tfoot>
<%	End If
  Next%>
</table>

<script Language="JavaScript">
<!--
    $(function () {
        //明細に交互に色を付ける
        $('.tableMeisai tbody tr:even td').addClass("cell_field_odd");
        $('.tableMeisai tbody tr:odd td').addClass("cell_field_even");
		
		$("#taishoubi").text('<%=xTaishoubi%>');
		$("#kigyoumei").text('<%=xKigyoumei%>');
		
		//ｽｸﾛｰﾙされないﾊﾞｸﾞ対応
		$("#divMeisai_meisai").hide();
		$("#divMeisai_meisai").show();
	})

//ﾘﾝｸｸﾘｯｸ処理
function asLinkClick(vWeekDate){

	//Cookieｾｯﾄ
	asSetCookieForDrillDown(vWeekDate);
	
	//画面遷移
	document.frmKensaku.action = "../tar18<%= apintFcMode %>/default.asp";
	document.frmKensaku.submit();
}

//-->
</script>
<%
End Sub
%>

<%
Function afGetMeisaiTenpoList()
'************************************************************************
'*  関数名　　　: Function afGetMeisaiTenpoList()
'*  機能概要　　: 明細店舗ﾘｽﾄ用ﾃﾞｰﾀ取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.22 新規作成 by 神田
'************************************************************************
Dim xSql

	afGetMeisaiTenpoList = False

	xSql = ""
	xSql = xSql & " SELECT RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 5) AS 店舗CD"
	xSql = xSql & "        ,CASE WHEN 店舗CD = 99999 THEN '★総合計★' ELSE 店舗名称 END AS 店舗名称"
''	xSql = xSql & "        ,CASE WHEN 企業CD = " & aplngSelKigyoCd & " THEN 0 ELSE 企業CD END AS SORT企業CD"
	xSql = xSql & "        ,CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE 企業CD END AS SORT企業CD"
	xSql = xSql & "   FROM SVA_週別予算実績表2"
	xSql = xSql & "  WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "    AND 作成日時 = '" & apstrCreateDate & "'"
	If Cstr(apintRdoShuturyoku) = "1" Then
		'表示内容で「総合計」を選択した場合
		xSql = xSql & "    AND 店舗CD = 99999"
	ElseIf apblnGoukeiOutputFlg = True Then
		'表示内容で「店舗明細+総合計」を選択した場合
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

	If Cstr(apintRdoShuturyoku) = "1" Then
		'表示内容で「総合計」を選択した場合
	ElseIf apblnGoukeiOutputFlg = True Then
		'表示内容で「店舗明細+総合計」を選択した場合
		'　総合計ﾃﾞｰﾀを追加する(ﾘｽﾄ表示用)　※総合計ﾃﾞｰﾀが存在しなくても明細ﾘｽﾄには表示
		Redim Preserve apstrMeisaiTenpoList(2,Ubound(apstrMeisaiTenpoList,2)+1)
		apstrMeisaiTenpoList(0,Ubound(apstrMeisaiTenpoList,2)) = "99999999" & "99999"	'企業CD + 店舗CD
		apstrMeisaiTenpoList(1,Ubound(apstrMeisaiTenpoList,2)) = "★総合計★"
		apstrMeisaiTenpoList(2,Ubound(apstrMeisaiTenpoList,2)) = "99999999"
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
'*  更新履歴　　: Rev 11.7.22 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt

	afGetMeisaiData = False

	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "  CASE WHEN (店舗CD = 99999 AND " & aplngSelKigyoCd & " = 0) THEN '' ELSE ISNULL(M_企業.企業略称,'') END AS 企業名称"
	xSql = xSql & " ,'第' + 週CD + '週' + SVA_週別予算実績表2.週初日 AS 売上週"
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
	xSql = xSql & " ,前年週初日"
	xSql = xSql & " ,前年実績客数"
	xSql = xSql & " ,CASE WHEN 前年実績客数 = 0 THEN 0 "
	xSql = xSql & "                             ELSE ROUND((実績客数 / 前年実績客数 * 100) , 1) END AS 客数前年比"
	xSql = xSql & " ,CASE WHEN 前年実績客数 = 0 THEN 0 "
	xSql = xSql & "                             ElSE ROUND((前年実績金額 / 前年実績客数) , 0) END AS 前年客単価"
	xSql = xSql & " ,前年実績金額"
	xSql = xSql & " ,CASE WHEN 前年実績金額 = 0 THEN 0 "
	xSql = xSql & "                             ELSE ROUND((実績金額 / 前年実績金額 * 100) , 1) END AS 金額前年比"
	xSql = xSql & " ,対象期間"
	xSql = xSql & " ,週CD"
	xSql = xSql & " ,実週CD"
	xSql = xSql & " ,週初年月日"
	xSql = xSql & " ,前年週初年月日"
	xSql = xSql & " ,0 AS 合計ﾌﾗｸﾞ"
	xSql = xSql & "   FROM SVA_週別予算実績表2"
	xSql = xSql & "   LEFT JOIN M_企業"
	If aplngSelKigyoCd <> 0 Then
		xSql = xSql & "     ON M_企業.企業CD = " & aplngSelKigyoCd
	Else
		xSql = xSql & "     ON SVA_週別予算実績表2.企業CD = M_企業.企業CD"
	End If
	xSql = xSql & "  WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "    AND 作成日時 = '" & apstrCreateDate & "'"
	If Cstr(apintRdoShuturyoku) <> "1" Then
		'表示内容で「明細」「明細+総合計」を選択した場合
		xSql = xSql & "    AND SVA_週別予算実績表2.企業CD = " & Clng(Left(apstrMeisaiTenpoCd,8))
		xSql = xSql & "    AND 店舗CD = " & Clng(Right(apstrMeisaiTenpoCd,5))
	Else
		'表示内容で「総合計」を選択した場合
		xSql = xSql & "    AND 店舗CD = 99999"
	End If
	xSql = xSql & "UNION"
	xSql = xSql & " SELECT "
	xSql = xSql & "  CASE WHEN (店舗CD = 99999 AND " & aplngSelKigyoCd & " = 0) THEN '' ELSE ISNULL(M_企業.企業略称,'') END AS 企業名称"
	xSql = xSql & " ,'合計' AS 売上週"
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
	xSql = xSql & " ,'' AS 前年週初日"
	xSql = xSql & " ,SUM(前年実績客数) AS 前年実績客数"
	xSql = xSql & " ,CASE WHEN SUM(前年実績客数) = 0 THEN 0 "
	xSql = xSql & "                                  ELSE ROUND((SUM(実績客数) / SUM(前年実績客数) * 100) , 1) END AS 客数前年比"
	xSql = xSql & " ,CASE WHEN SUM(前年実績客数) = 0 THEN 0 "
	xSql = xSql & "                                  ElSE ROUND((SUM(前年実績金額) / SUM(前年実績客数)) , 0) END AS 前年客単価"
	xSql = xSql & " ,SUM(前年実績金額) AS 前年実績金額"
	xSql = xSql & " ,CASE WHEN SUM(前年実績金額) = 0 THEN 0 "
	xSql = xSql & "                                  ELSE ROUND((SUM(実績金額) / SUM(前年実績金額) * 100) , 1) END AS 金額前年比"
	xSql = xSql & " ,対象期間"
	xSql = xSql & " ,0 AS 週CD"
	xSql = xSql & " ,0 AS 実週CD"
	xSql = xSql & " ,'' AS 週初年月日"
	xSql = xSql & " ,'' AS 前年週初年月日"
	xSql = xSql & " ,1 AS 合計ﾌﾗｸﾞ"
	xSql = xSql & "   FROM SVA_週別予算実績表2"
	xSql = xSql & "   LEFT JOIN M_企業"
	If aplngSelKigyoCd <> 0 Then
		xSql = xSql & "     ON M_企業.企業CD = " & aplngSelKigyoCd
	Else
		xSql = xSql & "     ON SVA_週別予算実績表2.企業CD = M_企業.企業CD"
	End If
	xSql = xSql & "  WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "    AND 作成日時 = '" & apstrCreateDate & "'"
	If Cstr(apintRdoShuturyoku) <> "1" Then
		'表示内容で「明細」「明細+総合計」を選択した場合
		xSql = xSql & "    AND SVA_週別予算実績表2.企業CD = " & Clng(Left(apstrMeisaiTenpoCd,8))
		xSql = xSql & "    AND 店舗CD = " & Clng(Right(apstrMeisaiTenpoCd,5))
	Else
		'表示内容で「総合計」を選択した場合
		xSql = xSql & "    AND 店舗CD = 99999"
	End If
	xSql = xSql & "  GROUP BY M_企業.企業略称"
	xSql = xSql & "          ,店舗CD"
	xSql = xSql & "          ,対象期間"
	xSql = xSql & "  ORDER BY 合計ﾌﾗｸﾞ ASC"
	Select Case apintSort
		Case "1"	'週順
			xSql = xSql & "          ,週CD ASC"
		Case "2"	'金額順
			xSql = xSql & "          ,実績金額 DESC,実週CD ASC"
		Case "3"	'客数順
			xSql = xSql & "          ,実績客数 DESC,実週CD ASC"
	End Select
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
			'総合計でﾃﾞｰﾀ無しの場合、ﾒｯｾｰｼﾞ表示
				apintErrCd = 11
			End If
			Exit Function
		Case SQL_SUCCESS
	End Select

	afGetMeisaiData = True

End Function
%>

<%
Function afOpenRpt()
'************************************************************************
'*  関数名　　　: Function afOpenRpt()
'*  機能概要　　: ﾚﾎﾟｰﾄ表示
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.22 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xobjSvf	'帳票エンジン

	afOpenRpt = False

	'------------------------------------------------------------------------	
	'WKﾃｰﾌﾞﾙより該当ﾃﾞｰﾀ取得
	'------------------------------------------------------------------------	
	'SQL文作成
	xSql = ""
	xSql = xSql & " SELECT *"
	xSql = xSql & "       , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー"
	xSql = xSql & "       ,CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE 企業CD END AS SORT企業CD"
	xSql = xSql & "   FROM SVA_週別予算実績表2"
	xSql = xSql & "  WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "    AND 作成日時 = '" & apstrCreateDate & "'"
	If Cstr(apstrPhase) = P_CON_PHASE_PDFSELECT Then
		'選択ﾃﾞｰﾀ出力ﾎﾞﾀﾝ押下時
		xSql = xSql & "    AND 企業CD = " & Clng(Left(apstrMeisaiTenpoCd,8))
		xSql = xSql & "    AND 店舗CD = " & Clng(Right(apstrMeisaiTenpoCd,5))
	ElseIf Cstr(apintRdoShuturyoku) = "1" Then
		'表示内容で「総合計」を選択した場合
		xSql = xSql & "    AND 店舗CD = 99999"
	End If
	xSql = xSql & "  ORDER BY"
	xSql = xSql & "        SORT企業CD ASC"
	xSql = xSql & "       ,店舗CD ASC"
	Select Case apintSort
		Case "1"	'週順
			xSql = xSql & ",週CD ASC" 
		Case "2"	'金額順
			xSql = xSql & ",実績金額 DESC,実週CD ASC" 
		Case "3"	'客数順
			xSql = xSql & ",実績客数 DESC,実週CD ASC" 
	End Select
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
			'ｴﾗｰ
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 10
			Exit Function
	End Select


	'SVF作成
	'★★★★ここから★★★★★
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "tar190.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	Select Case Cstr(apintSort)
		Case "1"
			xobjSvf.AddItemAssign "順番名", "週順"
		Case "2"
			xobjSvf.AddItemAssign "順番名", "金額順"
		Case "3"
			xobjSvf.AddItemAssign "順番名", "客数順"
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
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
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
			SubPdfWin = window.open('../tar190/pop_pdf.asp?hidPdfName=<%=fName%>&hidType=1','',jOption)
			
		//-->
		</script>
<%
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
'*  関数名　　　: Function afOpenGrf()
'*  機能概要　　: ｸﾞﾗﾌ表示
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.22 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afOpenGrf = False
	
	'グラフデータ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "  FROM SVA_G週別予算実績表"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & " ORDER BY "
	Select Case apintSort
		Case 1	'週順
			xSql = xSql & "  週CD ASC"
		Case 2	'金額順
			xSql = xSql & "  実績金額 DESC"
			xSql = xSql & ", 週CD ASC"
		Case 3	'客数順
			xSql = xSql & "  実績客数 DESC"
			xSql = xSql & ", 週CD ASC"
	End Select
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
			'ｴﾗｰ
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afOpenGrf(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 10
			Exit Function
	End Select
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "tar190g.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接入力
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
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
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
			SubPdfWin = window.open('../tar190/pop_pdf.asp?hidPdfName=<%=fName%>&hidType=0','',jOption)
			
		//-->
		</script>
<%
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afOpenGrf = True

End Function
%>

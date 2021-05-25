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
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->
<%
'************************************************************************
'*	ファイル名		: crw.asp
'*	機能概要		: 店舗別日次予実表：ﾌﾟﾚﾋﾞｭｰ画面作成
'*	備考			: 
'*	更新履歴		: Rev 11.8.11 新規作成 by 神田
'*  				: Rev 13.1.24  No.12_043 虎コーポレーション 出力種類のパターン追加 by 吉村
'*                  : Rev 15.4.16  対象期間の日付範囲指定を追加  by 森川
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
Dim apstrSessionID		'SESSIONID
Dim apstrCreateDate		'ﾜｰｸ作成日時
Dim apstrServerName     'ｻｰﾊﾞｰ名
Dim apstrPhase			'Phase
'検索引継項目
Dim apintPrintType		'帳票種類(0:日次予実表(パターン1) , 2:日次予実表(パターン2) , 1:年間・月次予実表)
Dim apintOutputRatio	'出力内容(ﾁｪｯｸﾎﾞｯｸｽ)
Dim apintWeekKbn		'週計区分(0:週初日 , 1:月初)
Dim apintKikanShiteiKbn	'対象期間(1:月度 , 2:日付範囲指定)
Dim apintZennenTaihiKbn	'前年対比(1:同日 2:同曜日)
Dim apintYear			'対象期間(年From)
Dim apintMonth			'対象期間(月From)
Dim apintUriageKbn		'表示条件(1:純売上(税込) , 2:純売上(税抜) , 3:総売上(税込) , 4:総売上(税抜) )
Dim apintSyuturyoku		'出力内容(0:店舗明細 , 1:総合計 , 2:店舗明細+総合計)
Dim apintKingakuKbn		'金額表示区分(0:本部仕入金額 , 1:店舗仕入金額)
Dim apstrDefaultDate	'初期表示日付(ｼｽﾃﾑ日付を含む年度)
Dim agintKeihi			'仕入実績に経費を含むかどうかのﾌﾗｸﾞ(0:含まない,1:含む)
Dim aplngSelKigyoCd		'選択企業CD
Dim apstrSelTenpoIdx	'選択店舗Index
Dim apstrSelTenpoCd		'選択店舗CD(ｶﾝﾏ編集)
Dim apstrAllTenpoData	'全店舗ﾃﾞｰﾀ(ｶﾝﾏ編集)
'判断ﾌﾗｸﾞ
Dim apintOutputRatioFlg			'予算比・前年比を昨日以前で算出するﾌﾗｸﾞ
Dim apblnKigyoDataExistFlg		'企業ﾃﾞｰﾀ存在ﾌﾗｸﾞ
Dim apblnFlgOutputSum			'総合計出力ﾌﾗｸﾞ
Dim apblnSummationFlg			'総合計出力可否ﾌﾗｸﾞ
Dim apblnFlgTenpoNoSelect		'店舗選択無しﾌﾗｸﾞ(True:店舗選択無し)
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
Dim WK_apstrDateF				'対象日FROM
Dim WK_apstrDateT				'対象日TO
Dim apUriDateBase				'売上日用基準日付
Dim apstrHeader					'対象日ﾍｯﾀﾞ
Dim apstrHikaku					'累計対象日FROM
Dim apstrSyuCd					'対象日Fromの週CD
'ﾙｰﾌﾟ処理用変数
Dim aplngLoopKigyoCd			'ﾙｰﾌﾟ処理内企業CD
Dim aparrKigyoCdLoopTbl			'企業CDﾙｰﾌﾟの配列
Dim apintKintaiKbn				'勤怠予定区分(0:勤怠ｱｯﾌﾟﾛｰﾄﾞ,1:ｼﾌﾄ)
Dim apstrTaisyo					'表示日付(対象月開始として代用)
'明細ﾃﾞｰﾀ用変数
Dim apstrMeisaiTenpoList()		'明細店舗ﾘｽﾄﾃﾞｰﾀ
Dim aplngMeisaiTenpoCnt			'明細店舗ﾘｽﾄ総数
Dim apstrMeisaiTenpoCd			'明細部で指定したCD(8桁企業CD + 5桁店舗CD)
Dim apstrMeisaiData()			'明細表示ﾃﾞｰﾀ
Const P_CON_WA_KIGYO_NAME          = 0		'企業名称R
Const P_CON_WA_WEEK_FLG            = 1		'週計ﾌﾗｸﾞ
Const P_CON_WA_MONTH_FLG           = 2		'月計ﾌﾗｸﾞ
Const P_CON_WA_DISP_DATE           = 3		'表示日付
Const P_CON_WA_WEEK_DAY            = 4		'曜日
Const P_CON_WA_WEATHER             = 5		'天候
Const P_CON_WA_YOSAN_KIN           = 6		'予算金額
Const P_CON_WA_YOSAN_RUI_KIN       = 7		'予算累計金額
Const P_CON_WA_JISSEKI_KIN         = 8		'実績金額
Const P_CON_WA_JISSEKI_RUI_KIN     = 9		'実績累計金額
Const P_CON_WA_PAST_KIN            = 10	'前年実績金額
Const P_CON_WA_PAST_RUI_KIN        = 11	'前年実績累計金額
Const P_CON_WA_YOSAN_HI            = 12	'売上予算比
Const P_CON_WA_PAST_HI             = 13	'売上前年比
Const P_CON_WA_YOSAN_TIME          = 14	'予算社員労働時間
Const P_CON_WA_YOSAN_PA_TIME       = 15	'予算PA労働時間
Const P_CON_WA_YOSAN_TIME_KEI      = 16	'予算労働時間日計
Const P_CON_WA_YOSAN_TIME_RUI      = 17	'予算労働時間累計
Const P_CON_WA_JISSEKI_TIME        = 18	'実績社員労働時間
Const P_CON_WA_JISSEKI_PA_TIME     = 19	'実績PA労働時間
Const P_CON_WA_JISSEKI_TIME_KEI    = 20	'実績労働時間日計
Const P_CON_WA_JISSEKI_TIME_RUI    = 21	'実績労働時間累計
Const P_CON_WA_TIME_SAI            = 22	'時間差異
Const P_CON_WA_YOSAN_URI_KEI       = 23	'予算人時売上高日計
Const P_CON_WA_YOSAN_URI_RUI       = 24	'予算人時売上高累計
Const P_CON_WA_JISSEKI_URI_KEI     = 25	'実績人時売上高日計
Const P_CON_WA_JISSEKI_URI_RUI     = 26	'実績人時売上高累計
Const P_CON_WA_JINJI_SAI           = 27	'人時差異
Const P_CON_WA_SHIIRE_KIN          = 28	'仕入金額
Const P_CON_WA_SHIIRE_RITU         = 29	'仕入率
Const P_CON_WA_JISSEKI_KYAKU       = 30	'実績客数
Const P_CON_WA_JISSEKI_KYAKU_TANKA = 31	'実績客単価
Const P_CON_WA_URIAGE_DATE         = 32	'売上日
Const P_CON_WA_URIAGE_PAST_DATE    = 33	'前年売上日
Const P_CON_WA_TAISHO_KIKAN        = 34	'対象期間
Const P_CON_WA_START_DATE          = 35	'開始日
Const P_CON_WA_END_DATE            = 36	'終了日
Const P_CON_WA_SAI_KIN             = 37	'売上差異
Const P_CON_WA_PAST_SAI_KIN        = 38	'前年実績差異
Const P_CON_WA_YOSAN_KYAKU         = 39	'予算客数
Const P_CON_WA_YOSAN_KYAKU_TANKA   = 40	'予算客単価
Const P_CON_WA_SAI_KYAKU           = 41	'差異客数
Const P_CON_WA_SAI_KYAKU_TANKA     = 42	'差異客単価
Const P_CON_WA_TANA_KIN            = 43	'棚卸金額
Const P_CON_WA_GENKA_KIN           = 44	'累計原価金額
Const P_CON_WA_GENKA_RITU          = 45	'累計原価率
Const P_CON_WA_ZENGETSU_TANA_DATE  = 46	'前月末棚卸日
Const P_CON_WA_ZENGETSU_TANA_KIN   = 47	'前月末棚卸金額
Const P_CON_WA_ZENSHU_TANA_KIN     = 48	'前週末棚卸金額
    
    Call csMonitorLog("crw.asp", "START")
    
	'ﾒｲﾝ処理
	Call asMain()

	'DB接続解除
	Call cfCloseDatabase()
	
	Call csMonitorLog("crw.asp", "END" & vbCrLf)

Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain()
'*	機能概要		: 明細ﾒｲﾝ処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.8.11 新規作成 by 神田
'*  				: Rev 13.1.24  No.12_043 虎コーポレーション 出力種類のパターン追加 by 吉村
'*                  : Rev 15.4.16  対象期間の日付範囲指定を追加  by 森川
'************************************************************************
Dim xIdx			'ﾙｰﾌﾟｶｳﾝﾀ
Dim xIndex
Dim xSumCount
Dim xBeforeDateF
	
	Call csMonitorLog("crw.asp", "asMain")
	
	'ｾｯｼｮﾝﾁｪｯｸ
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
	
	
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
	
	apstrPhase          = CStr(Request("processing"))					'ﾌｪｰｽﾞ
	apintPrintType      = cfTryCInt(Request("rdoPrintType"), 0)		    '出力種類(0:日次予実表(パターン1) , 2:日次予実表(パターン2) , 1:年間・月次予実表)
	apintOutputRatio    = cfTryCInt(Request("chkOutputRatio"), 0)		'出力種類(ﾁｪｯｸﾎﾞｯｸｽ)
	apintZennenTaihiKbn = cfTryCInt(Request("rdoDay"), 1)				'前年対比(1:同日 2:同曜日)
	apintKikanShiteiKbn = cfTryCInt(Request("rdoKikan"), 1)			    '対象期間(1:月度 2:日付範囲指定)
	apintYear           = cfTryCInt(Request("TaisyoYearFrom"), 0)		'対象期間(年)
	apintMonth          = cfTryCInt(Request("TaisyoMonthFrom"), 0)		'対象期間(月)
	apintUriageKbn      = cfTryCInt(Request("rdoUriage"), 0)			'表示条件(1:純売上(税込) , 2:純売上(税抜) , 3:総売上(税込) , 4:総売上(税抜) )
	apintWeekKbn        = cfTryCInt(Request("rdoWeekKbn"), 0)			'週計区分(0:週初日 , 1:月初)
	apintSyuturyoku     = cfTryCInt(Request("rdoShuturyoku"), 0)		'出力内容(0:店舗明細 , 1:総合計 , 2:店舗明細+総合計)
	apintKingakuKbn     = cfTryCInt(Request("rdoKingakuKbn"), 0)		'金額表示区分(0:本部仕入金額 , 1:店舗仕入金額)
	apstrDefaultDate    = CStr(Request("hidDefaultDate"))				'初期表示日付(ｼｽﾃﾑ日付を含む年度)
	agintKeihi          = 0											    '仕入実績に経費を含むかどうかのﾌﾗｸﾞ(0:含まない,1:含む)
	aplngSelKigyoCd     = cfTryCLng(Request("selKigyo"), 0)			    '選択企業CD
	apstrSelTenpoIdx    = Replace(CStr(Request("selTenpo")), " ", "")	'選択店舗Index
	
	'ﾁｪｯｸﾎﾞｯｸｽﾌﾗｸﾞをｾｯﾄ
	apintOutputRatioFlg = Request("hidOutputRatioFlg")
	If Cstr(apintOutputRatioFlg) = "" Then
		apintOutputRatioFlg = apintOutputRatio
	End If
	
	'明細店舗ﾘｽﾄで選択した店舗CD(8桁企業CD + 5桁店舗CD)
	apstrMeisaiTenpoCd = Request("selMeisaiTenpo")
	
	'作成日時ｾｯﾄ
	apstrCreateDate = Request("CreateDate")
	If Cstr(apstrCreateDate) = "" Then
		apstrCreateDate = cfSetDatetime()
	End If
	
	'SESSIONIDｾｯﾄ
	apstrSessionID = Request("SessionID")
	If Cstr(apstrSessionID) = "" Then
		apstrSessionID = Session.SessionID
	End If
	
	'ｻｰﾊﾞｰ名ｾｯﾄ
	apstrServerName = cfGetServerName()
	
	'店舗選択無しﾌﾗｸﾞの設定
	apblnFlgTenpoNoSelect = False
	If InStr("," & apstrSelTenpoIdx & "," , ",0,") > 0 Then
		apblnFlgTenpoNoSelect = True
	End If
	
	'総合計出力ﾌﾗｸﾞの設定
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
			Select Case apintPrintType
			Case 0
				'日次予実表(パターン1)
				Call asCreateHtml_NichijiMeisai(1)
			Case 2
				'日次予実表(パターン2)
				Call asCreateHtml_NichijiMeisai(2)
			Case Else
				'年間・月次予実表
				Call asCreateHtml_GetsujiMeisai()
			End Select
			Exit Sub
		'*** 出力ﾎﾞﾀﾝ押下時 ***
		Case P_CON_PHASE_PDFALL , P_CON_PHASE_PDFSELECT
			If afOpenReport() = False Then
				Call asMakeErrorHtml()
				Exit Sub
			End If
			Exit Sub
    End Select
	
	
	'----------------------------------------------
	'　各設定
	'----------------------------------------------
	'DrillDown用関数の読込
	Call asMakeDrillDownJavaScript()

	'操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, apstrCreateDate)
	End If
	
	'店舗Indexから店舗CDを取得(店舗選択無し時は取得しない)
	If Not(apblnFlgTenpoNoSelect) Then
		'対象店舗CDを取得
		If afGetTenpoCd() = False Then
			Call asMakeErrorHtml()
			Exit Sub
		End If
	End If
	
	'総合計出力可否ﾌﾗｸﾞを初期値に
	apblnSummationFlg = True
	
	
	'----------------------------------------------
	'　処理対象企業、店舗の設定
	'----------------------------------------------
	If Not afSetOutputKigyoTenpo() Then
		Call asMakeErrorHtml()
		Exit Sub
	End If
	
	'W_バッチ連携抽出条件_選択店舗に選択店舗データを追加
	If Not afInsertSelectTenpo() then
		Exit Sub
	End If

	
	'----------------------------------------------
	'　企業毎ループでワーク登録処理実行
	'----------------------------------------------
	'▽▽▽▽ 企業毎ループここから ▽▽▽▽
	xIndex = 0
	For xIdx = 0 To Ubound(aparrKigyoCdLoopTbl)
		
		'ﾙｰﾌﾟ中の企業CDセット
		aplngLoopKigyoCd = aparrKigyoCdLoopTbl(xIdx)
		
		'企業ﾏｽﾀ設定取得
		If Not afGetKigyoMData() Then
			Call asMakeErrorHtml()
			Exit Sub
		End If
		
		'企業毎の決算日付算出
		Call asGetHiduke()
		
		'前年対象期間
		Call asGetHiduke_LastYear()

		'仕入伝票データ集約プロシージャの事前実行
		If apintPrintType = 0 Or apintPrintType = 2 Then
		    If Not(afExecutePreProcedure_ShiireShuuyaku(0)) Then
			    Exit Sub
		    End If
		End If

		'ﾜｰｸ作成		
		apblnKigyoDataExistFlg = False
		Select Case apintPrintType
		Case 0
			'日次予実表(パターン1)
			If Not afInsertNichiji() Then
				Call asMakeErrorHtml()
				Exit Sub
			End If
		Case 2
			'日次予実表(パターン2)
			If Not afInsertNichiji() Then
				Call asMakeErrorHtml()
				Exit Sub
			End If
		Case Else
			'年間・月次予実表
			If Not afInsertGetsuji() Then
				Call asMakeErrorHtml()
				Exit Sub
			End If
		End Select
		
		'総合計ﾃﾞｰﾀ出力するか否か判定処理
		If apblnKigyoDataExistFlg = True Then
			'ﾃﾞｰﾀが存在する場合
			If xIndex = 0 Then
				'一件目ﾃﾞｰﾀ格納
				xBeforeDateF = apstrDateF
			End If
			If xBeforeDateF <> apstrDateF Then
				'出力する開始日が異なる場合、総合計出力不可
				apblnSummationFlg = False
			End If
			xBeforeDateF = apstrDateF
			xIndex = xIndex + 1
		End If
		
	Next
	'△△△△ 企業毎ループここまで △△△△
	
	
	'----------------------------------------------
	'　週計・月計・累計・比率・総合計出力処理
	'　　※総合計出力するか否かは関数内部で分岐
	'----------------------------------------------
	If Cstr(apintSyuturyoku) = "1" And apblnSummationFlg = False Then
		'出力内容が、「総合計」で総合計出力ﾌﾗｸﾞがFalseの場合、ｴﾗｰﾒｯｾｰｼﾞ表示
		apintErrCd = 11
		Call asMakeErrorHtml()
		Exit Sub
	End If
	
	'累計・週計・月計・比率・総合計ﾃﾞｰﾀ作成処理
	If afInsertSumData() = False Then
		Call asMakeErrorHtml()
		Exit Sub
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
			
	End Select
	
End Sub


Function afGetTenpoCd()
'************************************************************************
'*	関数名			: Function afGetTenpoCd()
'*	機能概要		: 店舗CDを取得
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.8.11 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xTenpoIdx
Dim xIdx
Dim xKigyoCd
    
    Call csMonitorLog("crw.asp", "afGetTenpoCd")

	afGetTenpoCd = False

	If InStr(apstrSelTenpoIdx, "0,") = 1 Then
		xTenpoIdx = Mid(apstrSelTenpoIdx, 3)
	Else
		xTenpoIdx = apstrSelTenpoIdx
	End If
	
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
	Call asOutputDebugModeSqlLogTxt("afGetTenpoCd(crw.asp)", xSql)
	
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


Function afSetOutputKigyoTenpo()
'************************************************************************
'*	関数名			: Function afSetOutputKigyoTenpo()
'*	機能概要		: 出力対象企業/店舗の設定
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.8.11 新規作成 by 神田
'************************************************************************
Dim xTempCnt
Dim xTempTbl()
Dim xIdx

    Call csMonitorLog("crw.asp", "afSetOutputKigyoTenpo")

	afSetOutputKigyoTenpo = False
	
	If apblnFlgTenpoNoSelect Then
		'全店舗分のCSV文字列を取得する
		'※グローバル変数apstrAllTenpoDataはこの関数では使わなくなるが、別の場所で使用中
		If Not cfGetTenpoCSV(aplngLogonKigyoCd, apstrLogonUserId, 0, apintFcMode, apstrAllTenpoData, True, True, "", False) Then
			Call csOutputLogTxt(err.number, "afSetOutputKigyoTenpo(crw.asp):店舗CSV取得ｴﾗｰ", "Error", Session("PROCID"))
			apintErrCd = 99
			Exit Function
		End If
	End If
	
	Select Case apintFcMode
	Case 0
		'本部、店舗
		aparrKigyoCdLoopTbl = Array(CStr(aplngLogonKigyoCd))
		Call asOutputDebugModeSqlLogTxt("afSetOutputKigyoTenpo(crw.asp)-aparrKigyoCdLoopTbl", Join(aparrKigyoCdLoopTbl, ","))
		afSetOutputKigyoTenpo = True
		Exit Function
	Case 1,2
		'ジー、ザー
		If aplngSelKigyoCd > 0 Then
			aparrKigyoCdLoopTbl = Array(CStr(aplngSelKigyoCd))
			Call asOutputDebugModeSqlLogTxt("afSetOutputKigyoTenpo(crw.asp)-aparrKigyoCdLoopTbl", Join(aparrKigyoCdLoopTbl, ","))
			afSetOutputKigyoTenpo = True
			Exit Function
		End If
	Case Else
		'SVR
	End Select
	
	'ジー、ザー、SVRﾛｸﾞｲﾝで企業指定無しの場合→表示対象企業の取得
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " DISTINCT TMP_店舗.[企業CD]"
	xStr = xStr & " FROM ("
	xStr = xStr & cfGetSelectedTenpoSubQuery(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", "0", apstrSelTenpoIdx)
	xStr = xStr & ") TMP_店舗"

	Call asOutputDebugModeSqlLogTxt("afSetOutputKigyoTenpo(crw.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, xTempCnt, xTempTbl, False)
	Case SQL_NG,SQL_DATA_NONE
		Call csOutputLogTxt(err.number, "afSetOutputKigyoTenpo(crw.asp):店舗CSV取得ｴﾗｰ", "Error", Session("PROCID"))
		apintErrCd = 99
		Exit Function
	Case Else
		'SQL_SUCCESS
		aparrKigyoCdLoopTbl = Array()
		For xIdx = 0 To UBound(xTempTbl, 2)
			ReDim Preserve aparrKigyoCdLoopTbl(xIdx)
			aparrKigyoCdLoopTbl(xIdx) = xTempTbl(0, xIdx)
		Next
	End Select
	Call asOutputDebugModeSqlLogTxt("afSetOutputKigyoTenpo(crw.asp)-aparrKigyoCdLoopTbl", Join(aparrKigyoCdLoopTbl, ","))
	
	afSetOutputKigyoTenpo = True

End Function


Function afGetKigyoMData()
'************************************************************************
'*	関数名			: Function afGetKigyoMData()
'*	機能概要		: 企業ﾏｽﾀﾃﾞｰﾀ取得
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.8.11 新規作成 by 神田
'*  				: Rev 13.1.24  No.12_043 虎コーポレーション 出力種類のパターン追加 by 吉村
'*                  : Rev 15.4.16  週初曜日の取得方法を修正  by 森川
'************************************************************************
Dim xSql	'SQL文字列
Dim xCnt	'件数
Dim xData()	'決算ﾃﾞｰﾀ

    Call csMonitorLog("crw.asp", "afGetKigyoMData")
	
	afGetKigyoMData = False
	
	'決算月・決算日を抽出
	xSql = " SELECT M_企業.企業CD"
	xSql = xSql & ",決算日"
	xSql = xSql & ",決算月"
	xSql = xSql & ",月度ﾌﾗｸﾞ"
	xSql = xSql & ",年度ﾌﾗｸﾞ"
	xSql = xSql & ",IsNull(勤怠予定出力区分,0) AS 勤怠予定出力区分"
	xSql = xSql & ",週初日"
	xSql = xSql & ",週初曜日"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & "  LEFT JOIN M_企業修正"
	xSql = xSql & "    ON M_企業.企業CD=M_企業修正.企業CD"
	xSql = xSql & " WHERE M_企業.企業CD = " & aplngLoopKigyoCd
	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetKigyoMData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
			Call asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			Call asErrorHTML(SQL_DATA_NONE)
			Exit Function
	End Select
	
	'取得データを変数に格納
	aplngLoopKigyoCd = xData(0,0)		'企業CD
	apstrKessanD    = Cint(xData(1,0))	'決算日
	apstrKessanM    = Cint(xData(2,0))	'決算月
	apintNendoFlg   = Cint(xData(4,0))	'年度ﾌﾗｸﾞ
	apintGetudoFlg  = Cint(xData(3,0))	'月度ﾌﾗｸﾞ
	apintKintaiKbn  = Cint(xData(5,0))	'勤怠予定出力区分(0:シフト,1:勤怠予定)
	apstrSyu_Syonichi = xData(6,0)		'週初日
	'※検索条件部で『月初』が指定された場合はasGetHiduke()で週初曜日を再度セットする
	apintSyu_Yobi = Cint(xData(7,0))	'週初曜日
	
	'正常終了
	afGetKigyoMData = True
	
End Function

Sub asGetHiduke()
'************************************************************************
'*	関数名			: Sub asGetHiduke()
'*	機能概要		: 対象日付・累積日付取得
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.8.11 新規作成 by 神田
'*  				: Rev 13.1.24  No.12_043 虎コーポレーション 出力種類のパターン追加 by 吉村
'*                  : Rev 15.4.16  対象期間の日付範囲指定を追加 週初曜日の取得方法を修正  by 森川
'************************************************************************
Dim xSpan
Dim xGatsudo
Dim xTemp
'※日付範囲指定かつ週計区分が『月初』の場合の週初曜日取得用
Dim xTempGatsudo    '対象期間(From)の月度
Dim xGatsudoF       '月度開始日
Dim xGatsudoT       '月度終了日

    Call csMonitorLog("crw.asp", "asGetHiduke")
	
	'日次予実表
	If apintPrintType = 0 Or apintPrintType = 2 Then
		If apintKikanShiteiKbn = P_CON_KIKANSHITEI_GATSUDO Then
		'--月度指定時
		    apstrHikaku = apintYear & "/" & apintMonth
		    '月度開始日、月度終了日取得
		    Call csGetGetudoDate(apstrHikaku,apstrKessanD,apintGetudoFlg,apstrDateF,apstrDateT)
    			
		    '対象日FROM
		    WK_apstrDateF = Left(apstrDateF,4) & "/" & Mid(apstrDateF,6,2) & "/" & Right("00" & apstrDateF,2)
		    '対象日TO
		    WK_apstrDateT = Left(apstrDateT,4) & "/" & Mid(apstrDateT,6,2) & "/" & Right("00" & apstrDateT,2)
		    
		    '週初曜日の設定
		    If apintWeekKbn = 1 Then
		    '週計区分が『月初』の場合→月度開始日の曜日を取得
		        apintSyu_Yobi = WeekDay(WK_apstrDateF)
		    End If
		Else
		'--日付範囲指定時
		    '対象日FROM
		    WK_apstrDateF = cfTryCStr(Request("TaisyoKikanFrom"))
		    '対象日TO
		    WK_apstrDateT = cfTryCStr(Request("TaisyoKikanTo"))
		    
		    '指定範囲の月度開始日を取得
		    Call csGetGetudo(WK_apstrDateF, apstrKessanD, apintGetudoFlg, xTempGatsudo)
		    Call csGetGetudoDate(xTempGatsudo,apstrKessanD,apintGetudoFlg,xGatsudoF,xGatsudoT)
		    
		    '週初曜日の設定
		    If apintWeekKbn = 1 Then
		    '週計区分が『月初』の場合→月度開始日の曜日を取得
		        apintSyu_Yobi = WeekDay(xGatsudoF)
		    End If
		    
		End If

		If apintSyu_Yobi>WeekDay(WK_apstrDateF) Then
			xSpan = WeekDay(WK_apstrDateF) + 7 - apintSyu_Yobi
		Else
			xSpan = WeekDay(WK_apstrDateF) - apintSyu_Yobi
		End If
	
		apstrDateF = Format(DateAdd("d",-xSpan,WK_apstrDateF),"yyyy/mm/dd")

		If apintSyu_Yobi - 1 < WeekDay(WK_apstrDateT) Then
			xSpan = apintSyu_Yobi - 1 + 7 - WeekDay(WK_apstrDateT)
		Else
			xSpan = apintSyu_Yobi - 1 - WeekDay(WK_apstrDateT)
		End If

		apstrDateT = Format(DateAdd("d",xSpan,WK_apstrDateT),"yyyy/mm/dd")

		'ﾍｯﾀﾞ
		If apintKikanShiteiKbn = P_CON_KIKANSHITEI_GATSUDO Then
		    apstrHeader = apintYear & "年" & apintMonth & "月度　"
		Else
		    apstrHeader =""
		End If
	'年間・月次予実表
	Else
		'年度開始日、年度終了日取得
		Call csChangeNendo(apintYear ,apstrKessanM ,apstrKessanD ,apintNendoFlg ,apintGetudoFlg ,apstrDateF ,apstrDateT)

		'対象日FROM
		WK_apstrDateF = Left(apstrDateF,4) & "/" & Mid(apstrDateF,6,2) & "/" & Right("00" & apstrDateF,2)
		'対象日TO
		WK_apstrDateT = Left(apstrDateT,4) & "/" & Mid(apstrDateT,6,2) & "/" & Right("00" & apstrDateT,2)
		
		apstrDateF = Format(WK_apstrDateF,"yyyy/mm/dd")
		apstrDateT = Format(WK_apstrDateT,"yyyy/mm/dd")
		
		apstrHeader = apintYear & "年度"
		
		'表示日付(対象月開始として代用)および、売上日用基準日付の算出
		Call csGetGetudo(WK_apstrDateF, apstrKessanD, apintGetudoFlg, xGatsudo)
		If CInt(apintGetudoFlg) = 1 Then
			Call csGetGetudoDate(xGatsudo ,apstrKessanD ,apintGetudoFlg ,xTemp ,apUriDateBase)
		Else
			Call csGetGetudoDate(xGatsudo ,apstrKessanD ,apintGetudoFlg ,apUriDateBase ,xTemp)
		End If
		apstrTaisyo = Right(xGatsudo, 2)
		
	End If

End Sub

Sub asGetHiduke_LastYear()
'************************************************************************
'*	関数名			: Sub asGetHiduke_LastYear()
'*	機能概要		: 前年対象期間取得
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.8.11 新規作成 by 神田
'************************************************************************
Dim xSyoYobi		'初曜日
Dim xSyuSyonichi	'初日
Dim xIdx 			'ﾙｰﾌﾟｶｳﾝﾀ
Dim xLastYear		'前年（年4桁）
Dim xYear
Dim xMonth
Dim xDay
Dim xSyuFromNum		'比較週の初日
Dim xSyuToNum		'比較週の最終日
Dim xTaihoNum		'対象日Fromを数値化したもの
Dim xDateYear
    
    Call csMonitorLog("crw.asp", "asGetHiduke_LastYear")
	
	'対象年
	If Clng(DatePart("yyyy",apstrDateF) & Right("00" & DatePart("m",apstrDateF),2) & Right("00" & DatePart("d",apstrDateF),2)) _
	  < Clng(DatePart("yyyy",apstrDateF) & Left(apstrSyu_Syonichi,2) & Right(apstrSyu_Syonichi,2)) Then
		xDateYear = Left(apstrDateF,4) - 1
	Else
		xDateYear = Left(apstrDateF,4)
	End If

	'----------------------------------------------------------------------------
	'翌年の第1週目の初日を取得 ※ｽﾄｱﾄﾞで使用
	'----------------------------------------------------------------------------
	xSyoYobi = WeekDay(xDateYear+1 & "/" & apstrSyu_Syonichi)

	'第1週の開始日を求める
	If Cint(apintSyu_Yobi) = xSyoYobi Then
		'週初曜日=週初日の曜日区分の場合、週初日が開始日に
		xYear  = xDateYear+1
		xMonth = Left(apstrSyu_Syonichi,2)
		xDay   = Right(apstrSyu_Syonichi,2)
	Else
		'<>の場合、週初曜日の日付を開始日に
		If Cint(apintSyu_Yobi) < xSyoYobi Then
			'週初曜日<週初日の曜日区分の場合
			xYear  = DatePart("yyyy",DateAdd("d",(xSyoYobi-Cint(apintSyu_Yobi))*-1,xDateYear+1 & "/" & apstrSyu_Syonichi))
			xMonth = Right("00" & DatePart("m",DateAdd("d",(xSyoYobi-Cint(apintSyu_Yobi))*-1,xDateYear+1 & "/" & apstrSyu_Syonichi)),2)
			xDay   = Right("00" & DatePart("d",DateAdd("d",(xSyoYobi-Cint(apintSyu_Yobi))*-1,xDateYear+1 & "/" & apstrSyu_Syonichi)),2)
		Else
			'週初曜日>週初日の曜日区分の場合
			xYear  = DatePart("yyyy",DateAdd("d",(xSyoYobi+(7-Cint(apintSyu_Yobi)))*-1,xDateYear+1 & "/" & apstrSyu_Syonichi))
			xMonth = Right("00" & DatePart("m",DateAdd("d",(xSyoYobi+(7-Cint(apintSyu_Yobi)))*-1,xDateYear+1 & "/" & apstrSyu_Syonichi)),2)
			xDay   = Right("00" & DatePart("d",DateAdd("d",(xSyoYobi+(7-Cint(apintSyu_Yobi)))*-1,xDateYear+1 & "/" & apstrSyu_Syonichi)),2)
		End If
	End If

	'----------------------------------------------------------------------------
	'第1週目の初日を取得
	'----------------------------------------------------------------------------
	xSyoYobi = WeekDay(xDateYear & "/" & apstrSyu_Syonichi)

	'第1週の開始日を求める
	If Cint(apintSyu_Yobi) = xSyoYobi Then
		'週初曜日=週初日の曜日区分の場合、週初日が開始日に
		xYear = xDateYear
		xMonth = Left(apstrSyu_Syonichi,2)
		xDay = Right(apstrSyu_Syonichi,2)
	Else
		'<>の場合、週初曜日の日付を開始日に
		If Cint(apintSyu_Yobi) < xSyoYobi Then
			'週初曜日<週初日の曜日区分の場合
			xYear = DatePart("yyyy",DateAdd("d",(xSyoYobi-Cint(apintSyu_Yobi))*-1,xDateYear & "/" & apstrSyu_Syonichi))
			xMonth = Right("00" & DatePart("m",DateAdd("d",(xSyoYobi-Cint(apintSyu_Yobi))*-1,xDateYear & "/" & apstrSyu_Syonichi)),2)
			xDay = Right("00" & DatePart("d",DateAdd("d",(xSyoYobi-Cint(apintSyu_Yobi))*-1,xDateYear & "/" & apstrSyu_Syonichi)),2)
		Else
			'週初曜日>週初日の曜日区分の場合
			xYear = DatePart("yyyy",DateAdd("d",(xSyoYobi+(7-Cint(apintSyu_Yobi)))*-1,xDateYear & "/" & apstrSyu_Syonichi))
			xMonth = Right("00" & DatePart("m",DateAdd("d",(xSyoYobi+(7-Cint(apintSyu_Yobi)))*-1,xDateYear & "/" & apstrSyu_Syonichi)),2)
			xDay = Right("00" & DatePart("d",DateAdd("d",(xSyoYobi+(7-Cint(apintSyu_Yobi)))*-1,xDateYear & "/" & apstrSyu_Syonichi)),2)
		End If
	End If
	xSyuSyonichi = xYear & "/" & xMonth & "/" & xDay

	'----------------------------------------------------------------------------
	'対象日FROMの週CDを求める
	'----------------------------------------------------------------------------
	For xIdx = 1 To 54
		xTaihoNum  = Clng(DatePart("yyyy",apstrDateF) & Right("00" & DatePart("m",apstrDateF),2) & Right("00" & DatePart("d",apstrDateF),2))
		xSyuFromNum = Clng(DatePart("yyyy",DateAdd("d",(xIdx-1)*7,xSyuSyonichi)) & Right("00" & DatePart("m",DateAdd("d",(xIdx-1)*7,xSyuSyonichi)),2) & Right("00" & DatePart("d",DateAdd("d",(xIdx-1)*7,xSyuSyonichi)),2))
		xSyuToNum   = Clng(DatePart("yyyy",DateAdd("d",(xIdx)*7,xSyuSyonichi)) & Right("00" & DatePart("m",DateAdd("d",(xIdx)*7,xSyuSyonichi)),2) & Right("00" & DatePart("d",DateAdd("d",(xIdx)*7,xSyuSyonichi)),2))
		If (xTaihoNum >= xSyuFromNum And _
		    xTaihoNum < xSyuToNum) Then
			apstrSyuCd = Right("00" & xIdx,2)
		    Exit For
		End If
	Next
	
	'----------------------------------------------------------------------------
	'前年の第1週目の初日を取得
	'----------------------------------------------------------------------------
	xLastYear = xDateYear -1
	xSyoYobi  = WeekDay(xLastYear & "/" & apstrSyu_Syonichi)

	'対象期間の開始日を求める
	If Cint(apintSyu_Yobi) = xSyoYobi Then
		'週初曜日=週初日の曜日区分の場合、週初日が開始日に
		xYear = xLastYear
		xMonth = Left(apstrSyu_Syonichi,2)
		xDay = Right(apstrSyu_Syonichi,2)
	Else
		'<>の場合、週初曜日の日付を開始日に
		If Cint(apintSyu_Yobi) < xSyoYobi Then
			'週初曜日<週初日の曜日区分の場合
			xYear = DatePart("yyyy",DateAdd("d",(xSyoYobi-Cint(apintSyu_Yobi))*-1,xLastYear & "/" & apstrSyu_Syonichi))
			xMonth = Right("00" & DatePart("m",DateAdd("d",(xSyoYobi-Cint(apintSyu_Yobi))*-1,xLastYear & "/" & apstrSyu_Syonichi)),2)
			xDay = Right("00" & DatePart("d",DateAdd("d",(xSyoYobi-Cint(apintSyu_Yobi))*-1,xLastYear & "/" & apstrSyu_Syonichi)),2)
		Else
			'週初曜日>週初日の曜日区分の場合
			xYear = DatePart("yyyy",DateAdd("d",(xSyoYobi+(7-Cint(apintSyu_Yobi)))*-1,xLastYear & "/" & apstrSyu_Syonichi))
			xMonth = Right("00" & DatePart("m",DateAdd("d",(xSyoYobi+(7-Cint(apintSyu_Yobi)))*-1,xLastYear & "/" & apstrSyu_Syonichi)),2)
			xDay = Right("00" & DatePart("d",DateAdd("d",(xSyoYobi+(7-Cint(apintSyu_Yobi)))*-1,xLastYear & "/" & apstrSyu_Syonichi)),2)
		End If
	End If
	xSyuSyonichi = xYear & "/" & xMonth & "/" & xDay
	
	'----------------------------------------------------------------------------
	'対象日FROMの週CDと曜日区分より前年の対象期間を求める
	'----------------------------------------------------------------------------
	If apintZennenTaihiKbn = P_CON_ZENNENNTAIHI_YOUBI Then
		'同曜日
		xSyuSyonichi = DateAdd("ww",Cint(apstrSyuCd)-1,xSyuSyonichi)
		For xIdx = 0 To 6
			If WeekDay(DateAdd("d",xIdx,xSyuSyonichi)) = WeekDay(apstrDateF) Then
				'前年対象期間From 
				apstrDateF_Zen = DatePart("yyyy",DateAdd("d",xIdx,xSyuSyonichi)) & "/" & _
								 Right("00" & DatePart("m",DateAdd("d",xIdx,xSyuSyonichi)),2) & "/" & _
								 Right("00" & DatePart("d",DateAdd("d",xIdx,xSyuSyonichi)),2)
				Exit For
			End If
		Next 

		'前年対象期間To
		apstrDateT_Zen = DatePart("yyyy",DateAdd("d",DateDiff("d",apstrDateF,apstrDateT),apstrDateF_Zen)) & "/" & _
						 Right("00" & DatePart("m",DateAdd("d",DateDiff("d",apstrDateF,apstrDateT),apstrDateF_Zen)),2) & "/" & _
						 Right("00" & DatePart("d",DateAdd("d",DateDiff("d",apstrDateF,apstrDateT),apstrDateF_Zen)),2)

		'近似日で算出
		If DateDiff("d",apstrDateF,DateAdd("yyyy",1,apstrDateF_Zen)) >=  4 or _
		   DateDiff("d",apstrDateF,DateAdd("yyyy",1,apstrDateF_Zen)) <= -4 Then
			If apstrDateF > apstrDateF_Zen Then
				apstrDateF_Zen = DateAdd("d",7,apstrDateF_Zen)
				apstrDateT_Zen = DateAdd("d",7,apstrDateT_Zen)
			Else
				apstrDateF_Zen = DateAdd("d",-7,apstrDateF_Zen)
				apstrDateT_Zen = DateAdd("d",-7,apstrDateT_Zen)
			End If
		End If
		
		
	Else
		'同日（1年前の同日）
		apstrDateF_Zen = DateAdd("yyyy",-1,apstrDateF)
		apstrDateT_Zen = DateAdd("yyyy",-1,apstrDateT)
	
	End If

	'年間・月次予実表
	If apintPrintType = 1 Then
		'同日（1年前の同日）
		apstrDateF_Zen = DateAdd("yyyy",-1,apstrDateF)
		apstrDateT_Zen = DateAdd("yyyy",-1,apstrDateT)
	End If


End Sub


Function afInsertNichiji()
'************************************************************************
'*	関数名			: Function afInsertNichiji()
'*	機能概要		: 日時予実表のﾜｰｸ登録処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.8.11 新規作成 by 神田
'*					: Rev 13.1.24  No.12_043 虎コーポレーション 出力種類のパターン追加 by 吉村
'*                  : Rev 15.4.16  [SVA_店舗別日次予実表]に[ｻｰﾊﾞｰ名]の項目追加  by 森川
'************************************************************************
Dim xSql 			'SQL文
Dim xWhere 			'WHERE句
Dim xWhereYOS 		'WHERE句予実
Dim xWhereZEN 		'WHERE句前実
Dim xWhereJIN 		'WHERE句人員
Dim xWhereSIR 		'WHERE句仕入
Dim xWhereJIT 		'WHERE句実働

Dim xIdx 			'ﾙｰﾌﾟｶｳﾝﾀ
Dim xIndex2 		'ﾙｰﾌﾟｶｳﾝﾀ
Dim xIndex			'ﾙｰﾌﾟｶｳﾝﾀ
Dim xLineCnt        '罫線ﾌﾗｸﾞ判断用

Dim xUriDate  		 	'売上日
Dim xUriDate_Zen  	 	'前年売上日
Dim xSyuSyonichi_Next	'対象期間の翌年の週初日（暦上）
Dim xSyuCd_WK 			'週CD
Dim xYobiKbn 			'曜日区分
Dim xDayCnt 			'対象期間が何日あるか
Dim xSyuCnt
Dim xSyuCntIdx
Dim xPrevMonthF
Dim xPrevMonthT

'帳票表示設定用
Dim xJoinSql
Dim xItemKigyoCD_L
Dim xItemKigyoNM_L
Dim xItemKigyoCD_R
Dim xItemKigyoDisp_R
Dim xItemTenpoNM

On Error Resume Next

    Call csMonitorLog("crw.asp", "afInsertNichiji1")


	afInsertNichiji = False


	'------------------------------------------------------------------------
	'WHERE句作成
	'------------------------------------------------------------------------
	xWhere    = ""
	xWhere    = xWhere & " WHERE A_日別売上F.企業CD = " & aplngLoopKigyoCd
	xWhere    = xWhere & "   AND A_日別売上F.売上日 >= '" & apstrDateF & "'"
	xWhere    = xWhere & "   AND A_日別売上F.売上日 <= '" & apstrDateT & "'"
	xWhereZEN = ""
	xWhereZEN = xWhereZEN & " WHERE A_日別売上F.企業CD = " & aplngLoopKigyoCd
	xWhereZEN = xWhereZEN & "   AND A_日別売上F.売上日 >= '" & apstrDateF_Zen & "'"
	xWhereZEN = xWhereZEN & "   AND A_日別売上F.売上日 <= '" & apstrDateT_Zen & "'"
	xWhereYOS = ""
	xWhereYOS = xWhereYOS & " WHERE A_日別売上予算F.企業CD = " & aplngLoopKigyoCd
	xWhereYOS = xWhereYOS & "   AND A_日別売上予算F.売上日 >= '" & apstrDateF & "'"
	xWhereYOS = xWhereYOS & "   AND A_日別売上予算F.売上日 <= '" & apstrDateT & "'"

	'勤怠予定出力区分により作成
	If Cstr(apintKintaiKbn) = "1" Then
		xWhereJIN = ""
		xWhereJIN = xWhereJIN & " WHERE E_人員配置F.企業CD = " & aplngLoopKigyoCd
		xWhereJIN = xWhereJIN & "   AND E_人員配置F.年月日 >= '" & apstrDateF & "'"
		xWhereJIN = xWhereJIN & "   AND E_人員配置F.年月日 <= '" & apstrDateT & "'"
		Call csMonitorLog("crw.asp", "afInsertNichiji2")
	Else
		xWhereJIN = ""
		xWhereJIN = xWhereJIN & " WHERE B_勤怠予定ﾃﾞｰﾀ.企業CD = " & aplngLoopKigyoCd
		xWhereJIN = xWhereJIN & "   AND B_勤怠予定ﾃﾞｰﾀ.年月日 >= '" & apstrDateF & "'"
		xWhereJIN = xWhereJIN & "   AND B_勤怠予定ﾃﾞｰﾀ.年月日 <= '" & apstrDateT & "'"
		Call csMonitorLog("crw.asp", "afInsertNichiji3")
	End If
	xWhereSIR = ""
	xWhereSIR = xWhereSIR & " WHERE W_S_仕入伝票HF_集約参照_合算データ.作成日時　= '" & apstrCreateDate & "'"
	xWhereSIR = xWhereSIR & "   AND W_S_仕入伝票HF_集約参照_合算データ.AspitID = '" & CStr(Session("AspitId")) & "'"
	xWhereSIR = xWhereSIR & "   AND W_S_仕入伝票HF_集約参照_合算データ.企業CD = " & aplngLoopKigyoCd
	xWhereSIR = xWhereSIR & "   AND W_S_仕入伝票HF_集約参照_合算データ.精算仕入日 >= '" & apstrDateF & "'"
	xWhereSIR = xWhereSIR & "   AND W_S_仕入伝票HF_集約参照_合算データ.精算仕入日 <= '" & apstrDateT & "'"
	If Cint(agintKeihi) = 0 Then
		xWhereSIR = xWhereSIR & "   AND W_S_仕入伝票HF_集約参照_合算データ.経費区分 <> 1"
		Call csMonitorLog("crw.asp", "afInsertNichiji4")
	End If
	xWhereJIT = ""
	xWhereJIT = xWhereJIT & " WHERE B_日別実働時間F.企業CD = " & aplngLoopKigyoCd
	xWhereJIT = xWhereJIT & "   AND B_日別実働時間F.年月日 >= '" & apstrDateF & "'"
	xWhereJIT = xWhereJIT & "   AND B_日別実働時間F.年月日 <= '" & apstrDateT & "'"

	'店舗条件設定
	If Cstr(Session("PROCID")) <> P_CON_HONBU Then
	'ｼﾞｰ・ｻﾞｰ・SVR
		xWhere    = xWhere    & "   AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR, A_日別売上F.企業CD) ,8) + RIGHT('000' + CONVERT(VARCHAR, A_日別売上F.店舗CD), 4)) IN ("
		xWhereZEN = xWhereZEN & "   AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR, A_日別売上F.企業CD) ,8) + RIGHT('000' + CONVERT(VARCHAR, A_日別売上F.店舗CD), 4)) IN ("
		xWhereYOS = xWhereYOS & "   AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR, A_日別売上予算F.企業CD) ,8) + RIGHT('000' + CONVERT(VARCHAR, A_日別売上予算F.店舗CD), 4)) IN ("
		If Cstr(apintKintaiKbn) = "1" Then
		    xWhereJIN = xWhereJIN & "   AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR, E_人員配置F.企業CD) ,8) + RIGHT('000' + CONVERT(VARCHAR, E_人員配置F.店舗CD), 4)) IN ("
		    Call csMonitorLog("crw.asp", "afInsertNichiji5")
		Else
		    xWhereJIN = xWhereJIN & "   AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR, B_勤怠予定ﾃﾞｰﾀ.企業CD) ,8) + RIGHT('000' + CONVERT(VARCHAR, B_勤怠予定ﾃﾞｰﾀ.店舗CD), 4)) IN ("
		    Call csMonitorLog("crw.asp", "afInsertNichiji6")
		End If
		xWhereSIR = xWhereSIR & "   AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR, W_S_仕入伝票HF_集約参照_合算データ.企業CD) ,8) + RIGHT('000' + CONVERT(VARCHAR, W_S_仕入伝票HF_集約参照_合算データ.店舗CD), 4)) IN ("
		xWhereJIT = xWhereJIT & "   AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR, B_日別実働時間F.企業CD) ,8) + RIGHT('000' + CONVERT(VARCHAR, B_日別実働時間F.店舗CD), 4)) IN ("
	Else
	'本部・店舗
		xWhere    = xWhere    & "   AND A_日別売上F.店舗CD IN ("
		xWhereZEN = xWhereZEN & "   AND A_日別売上F.店舗CD IN ("
		xWhereYOS = xWhereYOS & "   AND A_日別売上予算F.店舗CD IN ("
		If Cstr(apintKintaiKbn) = "1" Then
		    xWhereJIN = xWhereJIN & "   AND E_人員配置F.店舗CD IN ("
		    Call csMonitorLog("crw.asp", "afInsertNichiji7")
		Else
		    xWhereJIN = xWhereJIN & "   AND B_勤怠予定ﾃﾞｰﾀ.店舗CD IN ("
		    Call csMonitorLog("crw.asp", "afInsertNichiji8")
		End If
		xWhereSIR = xWhereSIR & "   AND W_S_仕入伝票HF_集約参照_合算データ.店舗CD IN ("
		xWhereJIT = xWhereJIT & "   AND B_日別実働時間F.店舗CD IN ("
	End If

	If apblnFlgTenpoNoSelect = True Then
	'店舗選択なし
		If Cstr(Trim(aplngSelKigyoCd)) = "0" Or Cstr(Session("PROCID")) = P_CON_HONBU Then
		'企業選択なし
			xWhere    = xWhere    & apstrAllTenpoData & ") "
			xWhereZEN = xWhereZEN & apstrAllTenpoData & ") "
			xWhereYOS = xWhereYOS & apstrAllTenpoData & ") "
			xWhereJIN = xWhereJIN & apstrAllTenpoData & ") "
			xWhereSIR = xWhereSIR & apstrAllTenpoData & ") "
			xWhereJIT = xWhereJIT & apstrAllTenpoData & ") "
			Call csMonitorLog("crw.asp", "afInsertNichiji9")
		Else
		'企業選択あり かつ ｼﾞｰ・ｻﾞｰ・SVR時(企業CD + 店舗CDでapstrAllTenpoDataを作成しているとき)
			Dim xKigyoTenpoTbl
			Dim xTenpo
			Dim xKigyoIdx
			xKigyoTenpoTbl = split(replace(apstrAllTenpoData,"'",""),",")
			For xKigyoIdx = 0 To Ubound(xKigyoTenpoTbl)
				If Clng(aplngLoopKigyoCd) = Clng(left(Trim(xKigyoTenpoTbl(xKigyoIdx)),8)) Then
					If xTenpo = "" Then
						xTenpo = "'" & xKigyoTenpoTbl(xKigyoIdx)
					Else
						xTenpo = xTenpo & "','" & xKigyoTenpoTbl(xKigyoIdx)
					End If
				End If
			next
			xTenpo = xTenpo & "'"
			
			xWhere    = xWhere    & xTenpo & ") "
			xWhereZEN = xWhereZEN & xTenpo & ") "
			xWhereYOS = xWhereYOS & xTenpo & ") "
			xWhereJIN = xWhereJIN & xTenpo & ") "
			xWhereSIR = xWhereSIR & xTenpo & ") "
			xWhereJIT = xWhereJIT & xTenpo & ") "
			Call csMonitorLog("crw.asp", "afInsertNichiji10")
		End If
	Else
		xWhere    = xWhere    & apstrSelTenpoCd & ") "
		xWhereZEN = xWhereZEN & apstrSelTenpoCd & ") "
		xWhereYOS = xWhereYOS & apstrSelTenpoCd & ") "
		xWhereJIN = xWhereJIN & apstrSelTenpoCd & ") "
		xWhereSIR = xWhereSIR & apstrSelTenpoCd & ") "
		xWhereJIT = xWhereJIT & apstrSelTenpoCd & ") "
		Call csMonitorLog("crw.asp", "afInsertNichiji11")
	End If
		
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(aplngLogonKigyoCd, apstrTenpoCd, apstrKigyoKbn, "WK_TBL", "企業CD", "店舗CD" _
						, xJoinSql, xItemKigyoCD_L, xItemKigyoNM_L, xItemKigyoDisp_R _
						, xItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afInsertNichiji(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",Session("PROCID"))
		apintErrCd = 99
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
	Dim xJissekiKigyoCd
	xJissekiKigyoCd = Replace(CStr(aplngLoopKigyoCd), " ", "")
	If Cstr(Session("PROCID")) = P_CON_SVR Then
		'SVR時は0をセットする
		xJissekiKigyoCd = 0
	End If


	'------------------------------------------------------
	' ワークテーブルの基盤データ(該当店舗の指定年月日数分)作成
	'------------------------------------------------------
	Dim xTaisyoTen()
	Dim xResult			'検索結果
	Dim xCnt			'検索結果件数

	xSql = ""
	xSql = xSql & "SELECT WK_TBL.企業CD,WK_TBL.店舗CD"
	xSql = xSql & "     , " & xItemTenpoNM   & " AS 店舗名称"
	xSql = xSql & "     , " & xItemKigyoCD_L & " AS 企業CDL"
	xSql = xSql & "     , " & xItemKigyoNM_L & " AS 企業名称L"
	xSql = xSql & "     , " & xItemKigyoDisp_R & " AS 企業名称R"
	xSql = xSql & " FROM ("
	xSql = xSql & "      SELECT u.企業CD,u.店舗CD"
	xSql = xSql & "         FROM ("
	xSql = xSql & "             SELECT a.企業CD,a.店舗CD"
	xSql = xSql & "                FROM ("
	xSql = xSql & "                    SELECT A_日別売上F.企業CD,A_日別売上F.店舗CD AS 店舗CD"
	xSql = xSql & "                       FROM " & cfGetJissekiDataSubQuery("A_日別売上F",apstrDateF,apstrDateT, _
	                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
	                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
	xSql = xSql &                         xWhere
	xSql = xSql & "                      UNION"
	xSql = xSql & "                     SELECT A_日別売上予算F.企業CD,A_日別売上予算F.店舗CD"
	xSql = xSql & "                       FROM " & cfGetJissekiDataSubQuery("A_日別売上予算F",apstrDateF,apstrDateT, _
	                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
	                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
	xSql = xSql &                         xWhereYOS
	xSql = xSql & "                    ) AS a "
	xSql = xSql & "               GROUP BY a.企業CD,a.店舗CD "
	xSql = xSql & "               UNION"
	xSql = xSql & "              SELECT A_日別売上F.企業CD,A_日別売上F.店舗CD"
	xSql = xSql & "                FROM " & cfGetJissekiDataSubQuery("A_日別売上F",apstrDateF_Zen,apstrDateT_Zen, _
	                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
	                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
	xSql = xSql &                  xWhereZEN
	xSql = xSql & "             ) AS u "
	xSql = xSql & "        GROUP BY u.企業CD,u.店舗CD"
	xSql = xSql & "      ) WK_TBL "
	xSql = xSql &   xJoinSql
	xSql = xSql & " ORDER BY WK_TBL.企業CD,WK_TBL.店舗CD"
	Call asOutputDebugModeSqlLogTxt("afInsertNichiji(crw.asp)-1", xSql)
	Call csSQLMonitorLog("crw.asp", "afInsertNichiji1", xSql, Nothing)
	
	xResult = cfMkArraySearchData(xSql, xCnt, xTaisyoTen, False)
	Select Case xResult
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afInsertNichiji(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
		'ﾃﾞｰﾀ無し
			afInsertNichiji = True
			Exit Function
	End Select

	'この企業ではﾃﾞｰﾀ有り
	apblnKigyoDataExistFlg = True
	
	'▼▼ 件数分繰り返す ▼▼ 
	For xIdx = 0 To xCnt-1
		xIndex     = 0	'対象期間の日のカウンタ
		xSyuCnt    = 0	'何週目かのカウンタ
		xSyuCntIdx = 0	'一週間のカウンタ
		xLineCnt   = 0  '罫線ﾌﾗｸﾞのカウンタ

		xDayCnt   = DateDiff("d",apstrDateF,apstrDateT) + 1	'対象期間日数
		xSyuCd_WK = apstrSyuCd								'対象期間開始日の週CD(何週目か)

		'対象期間の日数分ループ(1日～末日までのデータ生成)
		If apintSyu_Yobi <= DatePart("w",apstrDateF) Then
			xIndex2 = DatePart("w",apstrDateF) - apintSyu_Yobi
		Else
			xIndex2 = 7- (apintSyu_Yobi-(DatePart("w",apstrDateF)))
		End If

		'▽▽ 対象期間の日数分ループ(月初日～月末日までのデータ生成) ▽▽
		Do While xIndex < xDayCnt
			xUriDate = DATEADD("d",xIndex,apstrDateF)
			'前年売上日
			If apintZennenTaihiKbn = P_CON_ZENNENNTAIHI_YOUBI Then
				'同曜日･･･１日ずつ増やす
				xUriDate_Zen = DATEADD("d",xIndex,apstrDateF_Zen)
			Else
				'同日･･･当年の日付のちょうど1年前
				xUriDate_Zen = dateadd("yyyy",-1,xUriDate)
			End If
			If xIndex2 = 7  Then
				xIndex2 = 0
				If xSyuSyonichi_Next = xUriDate Then
					xSyuCd_WK = "01"
				Else
					xSyuCd_WK = RIGHT("00"+xSyuCd_WK+1,2)
				End If
			End If

			If  xSyuCntIdx = 7 Then
				xSyuCnt = xSyuCnt + 1
				xSyuCntIdx = 0
			End If
			
			'罫線ﾌﾗｸﾞ
			If xLineCnt = 3 Then
			    xLineCnt = 0
			End If

			xYobiKbn = DatePart("w",xUriDate)

			xSql = "INSERT INTO SVA_店舗別日次予実表( "
			xSql = xSql & "SESSIONID"
			xSql = xSql & ",作成日時"
			xSql = xSql & ",ｻｰﾊﾞｰ名"
			xSql = xSql & ",企業CD"
			xSql = xSql & ",店舗CD"
			xSql = xSql & ",店舗名称"
			xSql = xSql & ",企業CDL"
			xSql = xSql & ",企業名称L"
			xSql = xSql & ",企業名称R"
			xSql = xSql & ",週計ﾌﾗｸﾞ"
			xSql = xSql & ",月計ﾌﾗｸﾞ"
			xSql = xSql & ",売上日"
			xSql = xSql & ",表示日付"
			xSql = xSql & ",週CD"
			xSql = xSql & ",週番号"
			xSql = xSql & ",曜日"
			xSql = xSql & ",天候"
			xSql = xSql & ",予算金額"
			xSql = xSql & ",実績金額"
			xSql = xSql & ",前年売上日"
			xSql = xSql & ",前年実績金額"
			xSql = xSql & ",予算社員労働時間"
			xSql = xSql & ",予算PA労働時間"
			xSql = xSql & ",実績社員労働時間"
			xSql = xSql & ",実績PA労働時間"
			xSql = xSql & ",仕入金額"
			xSql = xSql & ",実績客数"
			xSql = xSql & ",対象日"
			xSql = xSql & ",開始日"
			xSql = xSql & ",終了日"
			xSql = xSql & ",地区業態CD "
			xSql = xSql & ",明細罫線ﾌﾗｸﾞ "
			xSql = xSql & " )VALUES( "
			xSql = xSql & "'" & apstrSessionID  & "',"
			xSql = xSql & "'" & apstrCreateDate & "'"
			xSql = xSql & "     ,  '" & apstrServerName & "'"
			xSql = xSql & "     ,  " & xTaisyoTen(0, xIdx)
			xSql = xSql & "     ,  " & xTaisyoTen(1, xIdx)
			xSql = xSql & "     , '" & xTaisyoTen(2, xIdx) & "'"
			If (xTaisyoTen(3, xIdx) <> "") Then
				xSql = xSql & "     ,  " & xTaisyoTen(3, xIdx)
				xSql = xSql & "     , '" & xTaisyoTen(4, xIdx) & "'"
			Else
				xSql = xSql & "     , NULL"
				xSql = xSql & "     , NULL"
			End If
			If (xTaisyoTen(5, xIdx) <> "") Then
				xSql = xSql & "     ,  '" & xTaisyoTen(5, xIdx) & "'"
			Else
				xSql = xSql & "     , NULL"
			End If
			xSql = xSql & ",0,0,"		'週計ﾌﾗｸﾞ,月計ﾌﾗｸﾞ
			xSql = xSql & "'" & xUriDate & "',"
			xSql = xSql & "'" & Right(xUriDate,2) & "',"
			xSql = xSql & ""  & xSyuCd_WK & ","
			xSql = xSql & ""  & xSyuCnt & ","
			xSql = xSql & ""  & xYobiKbn & ","
			xSql = xSql & "0,0,0,"
			xSql = xSql & "'"  & right(xUriDate_Zen,5) & "',"
			xSql = xSql & "0,0,0,0,0,0,0, "
			xSql = xSql & "'" & apstrHeader & Format(WK_apstrDateF,"YYYY年MM月DD日") & " ～ " & Format(WK_apstrDateT,"YYYY年MM月DD日") & "', "	'対象日：9999年99月度 9999年99月99日 ～ 9999年99月99日
			xSql = xSql & "'" & WK_apstrDateF & "','" & WK_apstrDateT & "'"
			xSql = xSql & ",0"	'地区業態CDは0で登録 Rev 12.1.23
			xSql = xSql & ","  & cfIIf(xLineCnt=2,1,0) & "" '罫線ﾌﾗｸﾞ
			xSql = xSql & ")"
			Call asOutputDebugModeSqlLogTxt("afInsertNichiji(crw.asp)-2", xSql)
			Call csSQLMonitorLog("crw.asp", "afInsertNichiji2_" & xIdx & "_" & xIndex, xSql, Nothing)
			'SQL実行
			objConn.EXECUTE xSql
			If err <> 0 Then
				'ｴﾗｰ
			    apintErrCd = 99
				Call csOutputLogTxt(err.number, "afInsertNichiji(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				Exit Function
			End If

			'各カウンタのインクリメント
			xIndex = xIndex + 1
			xIndex2 = xIndex2 + 1
			xSyuCntIdx = xSyuCntIdx + 1
			'罫線ﾌﾗｸﾞ用カウンタは売上日が対象期間内の場合のみ(週計計算用のデータの場合はｶｳﾝﾄｱｯﾌﾟしない)
			If cfFormatDateYMD(xUriDate) >= WK_apstrDateF AND cfFormatDateYMD(xUriDate) <= WK_apstrDateT Then
			    xLineCnt = xLineCnt + 1
			End If
		Loop
		'△△ 対象期間の日数分ループ(月初日～月末日までのデータ生成) △△
	Next
	'▲▲ 件数分繰り返す ▲▲


	'------------------------------------------------------------------------
	' ワークテーブルの基盤データ(該当店舗の指定年月日数分)に予実データをUPDATE
	'------------------------------------------------------------------------
	xSql = "UPDATE SVA_店舗別日次予実表 "
	xSql = xSql & "SET 天候 = YOJ.天候, "
	xSql = xSql & "    予算客数 = YOJ.予算客数, "
	xSql = xSql & "    予算金額 = YOJ.予算金額, "
	xSql = xSql & "    実績客数 = YOJ.実績客数, "
	xSql = xSql & "    実績金額 = YOJ.実績金額, "
	xSql = xSql & "    差異客数 = YOJ.実績客数 - YOJ.予算客数,"
	xSql = xSql & "    売上差異 = YOJ.実績金額 - YOJ.予算金額,"
	xSql = xSql & "    前年実績差異 = YOJ.実績金額 "
	xSql = xSql & "  FROM SVA_店舗別日次予実表 AS WA"
	xSql = xSql & " INNER JOIN ("
	xSql = xSql & "             SELECT a.企業CD , a.店舗CD , M_店舗.店舗名称 , a.売上日"
	xSql = xSql & "                  , CASE WHEN A_日別売上F.天候 IS NULL THEN 0 ELSE A_日別売上F.天候 END AS 天候"
	xSql = xSql & "                  , SUM(a.予算客数) AS 予算客数"
	xSql = xSql & "                  , SUM(a.予算金額) AS 予算金額"
	xSql = xSql & "                  , SUM(a.実績客数) AS 実績客数"
	xSql = xSql & "                  , SUM(a.実績金額) AS 実績金額"
	xSql = xSql & "               FROM ("
	xSql = xSql & "                     SELECT A_日別売上F.企業CD , A_日別売上F.店舗CD AS 店舗CD"
	xSql = xSql & "                          , A_日別売上F.売上日 , 0 AS 予算客数 , 0 AS 予算金額"
	xSql = xSql & "                          , A_日別売上F.客数 AS 実績客数"
	Select Case Cstr(apintUriageKbn)
	Case "1"'純売上(税込)
	    xSql = xSql & "                      , A_日別売上F.純売上 + A_日別売上F.消費税 AS 実績金額"
	    Call csMonitorLog("crw.asp", "afInsertNichiji12")
	Case "2"'純売上(税抜)
	    xSql = xSql & "                      , A_日別売上F.純売上 AS 実績金額"
	    Call csMonitorLog("crw.asp", "afInsertNichiji13")
	Case "3"'総売上(税込)
	    xSql = xSql & "                      , A_日別売上F.総売上 + A_日別売上F.消費税 + A_日別売上F.値割引税 AS 実績金額"
	    Call csMonitorLog("crw.asp", "afInsertNichiji14")
	Case "4"'総売上(税抜)
	    xSql = xSql & "                      , A_日別売上F.総売上 AS 実績金額"
	    Call csMonitorLog("crw.asp", "afInsertNichiji15")
	End Select
	xSql = xSql & "                       FROM " & cfGetJissekiDataSubQuery("A_日別売上F",apstrDateF,apstrDateT, _
	                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
	                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
	xSql = xSql & "                      INNER JOIN M_店舗"
	xSql = xSql & "                         ON A_日別売上F.企業CD = M_店舗.企業CD"
	xSql = xSql & "                        AND A_日別売上F.店舗CD = M_店舗.店舗CD"
	xSql = xSql &                        xWhere
	xSql = xSql & "                      UNION"
	xSql = xSql & "                     SELECT A_日別売上予算F.企業CD , A_日別売上予算F.店舗CD"
	xSql = xSql & "                          , A_日別売上予算F.売上日"
	xSql = xSql & "                          , A_日別売上予算F.客数 AS 予算客数, A_日別売上予算F.金額 AS 予算金額"
	xSql = xSql & "                          , 0 AS 実績客数, 0 AS 実績金額"
	xSql = xSql & "                       FROM " & cfGetJissekiDataSubQuery("A_日別売上予算F",apstrDateF,apstrDateT, _
	                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
	                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
	xSql = xSql & "                      INNER JOIN M_店舗"
	xSql = xSql & "                         ON A_日別売上予算F.企業CD = M_店舗.企業CD"
	xSql = xSql & "                        AND A_日別売上予算F.店舗CD = M_店舗.店舗CD"
	xSql = xSql &                        xWhereYOS
	xSql = xSql & "                    ) AS a "
	xSql = xSql & "               LEFT JOIN ("
	xSql = xSql & "                     SELECT A_日別売上F.*"
	xSql = xSql & "                       FROM " & cfGetJissekiDataSubQuery("A_日別売上F",apstrDateF,apstrDateT, _
	                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
	                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
	xSql = xSql & "                      INNER JOIN M_店舗"
	xSql = xSql & "                         ON A_日別売上F.企業CD = M_店舗.企業CD"
	xSql = xSql & "                        AND A_日別売上F.店舗CD = M_店舗.店舗CD"
	xSql = xSql & "                      WHERE A_日別売上F.企業CD = " & aplngLoopKigyoCd
	xSql = xSql & "                         ) AS A_日別売上F"
	xSql = xSql & "                 ON a.企業CD = A_日別売上F.企業CD"
	xSql = xSql & "                AND a.店舗CD = A_日別売上F.店舗CD"
	xSql = xSql & "                AND a.売上日 = A_日別売上F.売上日"
	xSql = xSql & "               ,M_店舗 " 
	xSql = xSql & "              WHERE M_店舗.企業CD = a.企業CD"
	xSql = xSql & "                AND M_店舗.店舗CD = a.店舗CD"
	xSql = xSql & "              GROUP BY a.企業CD , a.店舗CD , M_店舗.店舗名称 , a.売上日 , A_日別売上F.天候"
	xSql = xSql & "            ) AS YOJ"
	xSql = xSql & "    ON WA.企業CD = YOJ.企業CD"
	xSql = xSql & "   AND WA.店舗CD = YOJ.店舗CD"
	xSql = xSql & "   AND WA.売上日 = YOJ.売上日 "
	xSql = xSql & " WHERE WA.SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND WA.作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "   AND WA.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
	xSql = xSql & "   AND WA.企業CD = " & aplngLoopKigyoCd
	Call asOutputDebugModeSqlLogTxt("afInsertNichiji(crw.asp)-3", xSql)
	Call csSQLMonitorLog("crw.asp", "afInsertNichiji3", xSql, Nothing)
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertNichiji(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		Exit Function
	End If


	'------------------------------------------------------------------------
	' ワークテーブルの基盤データ(該当店舗の指定年月日数分)に前年データをUPDATE
	'------------------------------------------------------------------------
	xSql = "UPDATE SVA_店舗別日次予実表 "
	xSql = xSql & "SET 前年実績金額 = ZEN.前年実績金額, "
	xSql = xSql & "    前年実績差異 = WA.前年実績差異 - ZEN.前年実績金額"
	xSql = xSql & "  FROM SVA_店舗別日次予実表 AS WA"
	xSql = xSql & " INNER JOIN ("
	xSql = xSql & "             SELECT A_日別売上F.企業CD , A_日別売上F.店舗CD , M_店舗.店舗名称"
	xSql = xSql & "                  , RIGHT(A_日別売上F.週CD,2) AS 週CD , A_日別売上F.曜日区分"
	xSql = xSql & "                  , A_日別売上F.売上日"
	Select Case Cstr(apintUriageKbn)
		Case "1"'純売上(税込)
	xSql = xSql & "                  , A_日別売上F.純売上 + A_日別売上F.消費税 AS 前年実績金額"
		Case "2"'純売上(税抜)
	xSql = xSql & "                  , A_日別売上F.純売上 AS 前年実績金額"
		Case "3"'総売上(税込)
	xSql = xSql & "                  , A_日別売上F.総売上 + A_日別売上F.消費税 + A_日別売上F.値割引税 AS 前年実績金額"
		Case "4"'総売上(税抜)
	xSql = xSql & "                  , A_日別売上F.総売上 AS 前年実績金額"
	End Select
	xSql = xSql & "              FROM " & cfGetJissekiDataSubQuery("A_日別売上F",apstrDateF_Zen,apstrDateT_Zen, _
	                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
	                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
	xSql = xSql & "             INNER JOIN M_店舗"
	xSql = xSql & "                ON A_日別売上F.企業CD = M_店舗.企業CD"
	xSql = xSql & "               AND A_日別売上F.店舗CD = M_店舗.店舗CD"
	xSql = xSql &              xWhereZEN
	xSql = xSql & "           ) AS ZEN"
	xSql = xSql & "    ON WA.企業CD = ZEN.企業CD"
	xSql = xSql & "   AND WA.店舗CD = ZEN.店舗CD"
	If apintZennenTaihiKbn = P_CON_ZENNENNTAIHI_YOUBI Then
		xSql = xSql & "   AND WA.曜日 = ZEN.曜日区分"
	End If
	xSql = xSql & "   AND WA.前年売上日 = RIGHT(ZEN.売上日,5)"
	xSql = xSql & " WHERE WA.SESSIONID ='" & apstrSessionID & "'"
	xSql = xSql & "   AND WA.作成日時 ='" & apstrCreateDate & "'"
	xSql = xSql & "   AND WA.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
	xSql = xSql & "   AND WA.企業CD =" & aplngLoopKigyoCd
	Call asOutputDebugModeSqlLogTxt("afInsertNichiji(crw.asp)-4", xSql)
	Call csSQLMonitorLog("crw.asp", "afInsertNichiji4", xSql, Nothing)
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertNichiji(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		Exit Function
	End If


	'------------------------------------------------------------------------
	' ワークテーブルの基盤データ(該当店舗の指定年月日数分)に人員データをUPDATE
	'------------------------------------------------------------------------
	xSql = "UPDATE SVA_店舗別日次予実表 "
	xSql = xSql & "   SET 予算社員労働時間 = JIN.社員労働時間, "
	xSql = xSql & "       予算PA労働時間 = JIN.PA労働時間, "
	xSql = xSql & "       予算労働時間日計 = JIN.日計 "
	xSql = xSql & "  FROM SVA_店舗別日次予実表 AS WA"
	xSql = xSql & " INNER JOIN ("
	'勤怠予定出力区分により作成
	If apintKintaiKbn = 1 Then
		xSql = xSql & "       SELECT a.企業CD , a.店舗CD , a.年月日"
		xSql = xSql & "             , SUM(a.社員労働時間) AS 社員労働時間"
		xSql = xSql & "             , SUM(a.PA労働時間) AS PA労働時間"
		xSql = xSql & "             , SUM(a.社員労働時間 + a.PA労働時間) AS 日計"
		xSql = xSql & "         FROM ("
		xSql = xSql & "               SELECT E_人員配置F.企業CD , E_人員配置F.店舗CD , E_人員配置F.年月日"
		xSql = xSql & "                    , SUM(E_人員配置F.労働時間) AS 社員労働時間"
		xSql = xSql & "                    , 0 AS PA労働時間"
		xSql = xSql & "                 FROM " & cfGetJissekiDataSubQuery("E_人員配置F",apstrDateF,apstrDateT, _
		                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
		                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
		xSql = xSql & "                INNER JOIN M_店舗"
		xSql = xSql & "                   ON E_人員配置F.企業CD = M_店舗.企業CD"
		xSql = xSql & "                  AND E_人員配置F.店舗CD = M_店舗.店舗CD"
		xSql = xSql & "                INNER JOIN M_社員"
		xSql = xSql & "                   ON E_人員配置F.企業CD = M_社員.企業CD"
		xSql = xSql & "                  AND E_人員配置F.店舗CD = M_社員.店舗CD"
		xSql = xSql & "                  AND E_人員配置F.社員CD = M_社員.社員CD"
		xSql = xSql &                  xWhereJIN
		xSql = xSql & "                  AND M_社員.社員区分 = 0 "
		xSql = xSql & "                GROUP BY E_人員配置F.企業CD,E_人員配置F.店舗CD,E_人員配置F.年月日"
		xSql = xSql & "                UNION "
		xSql = xSql & "               SELECT E_人員配置F.企業CD , E_人員配置F.店舗CD , E_人員配置F.年月日"
		xSql = xSql & "                    , 0 AS 社員労働時間"
		xSql = xSql & "                    , SUM(E_人員配置F.労働時間) AS PA労働時間"
		xSql = xSql & "                 FROM " & cfGetJissekiDataSubQuery("E_人員配置F",apstrDateF,apstrDateT, _
		                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
		                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
		xSql = xSql & "                INNER JOIN M_店舗"
		xSql = xSql & "                   ON E_人員配置F.企業CD = M_店舗.企業CD"
		xSql = xSql & "                  AND E_人員配置F.店舗CD = M_店舗.店舗CD"
		xSql = xSql & "                INNER JOIN M_社員"
		xSql = xSql & "                   ON E_人員配置F.企業CD = M_社員.企業CD"
		xSql = xSql & "                  AND E_人員配置F.店舗CD = M_社員.店舗CD"
		xSql = xSql & "                  AND E_人員配置F.社員CD = M_社員.社員CD"
		xSql = xSql &                   xWhereJIN
		xSql = xSql & "                  AND M_社員.社員区分 > 0 "
		xSql = xSql & "                GROUP BY E_人員配置F.企業CD , E_人員配置F.店舗CD , E_人員配置F.年月日"
		xSql = xSql & "              ) AS a "
		xSql = xSql & "        GROUP BY a.企業CD,a.店舗CD,a.年月日"
		Call csMonitorLog("crw.asp", "afInsertNichiji16")
	Else
		xSql = xSql & "       SELECT 企業CD , 店舗CD , 年月日"
		xSql = xSql & "            , 社員H AS 社員労働時間"
		xSql = xSql & "            , PAH AS PA労働時間"
		xSql = xSql & "            , (社員H + PAH) AS 日計"
		xSql = xSql & "         FROM " & cfGetJissekiDataSubQuery("B_勤怠予定ﾃﾞｰﾀ",apstrDateF,apstrDateT, _
		                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
		                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
		xSql = xSql &        xWhereJIN
		Call csMonitorLog("crw.asp", "afInsertNichiji17")
	End If
	xSql = xSql & "            ) AS JIN"
	xSql = xSql & "    ON WA.企業CD = JIN.企業CD"
	xSql = xSql & "   AND WA.店舗CD = JIN.店舗CD"
	xSql = xSql & "   AND WA.売上日 = JIN.年月日"
	xSql = xSql & " WHERE WA.SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND WA.作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "   AND WA.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
	xSql = xSql & "   AND WA.企業CD = " & aplngLoopKigyoCd
	Call asOutputDebugModeSqlLogTxt("afInsertNichiji(crw.asp)-5", xSql)
	Call csSQLMonitorLog("crw.asp", "afInsertNichiji5", xSql, Nothing)
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertNichiji(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		Exit Function
	End If


	'------------------------------------------------------------------------
	' ワークテーブルの基盤データ(該当店舗の指定年月日数分)に実働データをUPDATE
	'------------------------------------------------------------------------
	xSql = "UPDATE SVA_店舗別日次予実表 "
	xSql = xSql & "   SET 実績社員労働時間 = JIT.社員労働時間, "
	xSql = xSql & "       実績PA労働時間 = JIT.PA労働時間, "
	xSql = xSql & "       実績労働時間日計 = JIT.日計 "
	xSql = xSql & "  FROM SVA_店舗別日次予実表 AS WA"
	xSql = xSql & " INNER JOIN ("
	xSql = xSql & "            SELECT B_日別実働時間F.企業CD , B_日別実働時間F.店舗CD"
	xSql = xSql & "                 , B_日別実働時間F.年月日"
	xSql = xSql & "                 , SUM(B_日別実働時間F.社員実労H) AS 社員労働時間"
	xSql = xSql & "                 , SUM(B_日別実働時間F.PA実労H) AS PA労働時間"
	xSql = xSql & "                 , SUM(B_日別実働時間F.社員実労H + B_日別実働時間F.PA実労H) AS 日計"
	xSql = xSql & "              FROM " & cfGetJissekiDataSubQuery("B_日別実働時間F",apstrDateF,apstrDateT, _
	                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
	                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
	xSql = xSql & "             INNER JOIN M_店舗"
	xSql = xSql & "                ON B_日別実働時間F.企業CD = M_店舗.企業CD"
	xSql = xSql & "               AND B_日別実働時間F.店舗CD = M_店舗.店舗CD"
	xSql = xSql &              xWhereJIT
	xSql = xSql & "             GROUP BY B_日別実働時間F.企業CD , B_日別実働時間F.店舗CD"
	xSql = xSql & "                    , B_日別実働時間F.年月日"
	xSql = xSql & "            ) AS JIT"
	xSql = xSql & "    ON WA.企業CD = JIT.企業CD"
	xSql = xSql & "   AND WA.店舗CD = JIT.店舗CD"
	xSql = xSql & "   AND WA.売上日 = JIT.年月日"
	xSql = xSql & " WHERE WA.SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND WA.作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "   AND WA.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
	xSql = xSql & "   AND WA.企業CD = " & aplngLoopKigyoCd
	Call asOutputDebugModeSqlLogTxt("afInsertNichiji(crw.asp)-6", xSql)
	Call csSQLMonitorLog("crw.asp", "afInsertNichiji6", xSql, Nothing)
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertNichiji(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		Exit Function
	End If


	'------------------------------------------------------------------------
	' ワークテーブルの基盤データ(該当店舗の指定年月日数分)に仕入データをUPDATE
	'------------------------------------------------------------------------
	xSql = "UPDATE SVA_店舗別日次予実表"
	xSql = xSql & "   SET 仕入金額 = SIR.店舗伝票合計金額"
	xSql = xSql & "  FROM SVA_店舗別日次予実表 AS WA"
	xSql = xSql & " INNER JOIN ("
	xSql = xSql & "             SELECT W_S_仕入伝票HF_集約参照_合算データ.企業CD , W_S_仕入伝票HF_集約参照_合算データ.店舗CD"
	xSql = xSql & "                  , W_S_仕入伝票HF_集約参照_合算データ.精算仕入日"
	If Cstr(apintKingakuKbn) = "0" Then
	'本部金額表示
		If Cstr(apintUriageKbn) = "1" Or Cstr(apintUriageKbn) = "3" Then
			'純売上(税込)・総売上(税込)を選択した場合【税込金額】
			xSql = xSql & "                  , SUM(CASE WHEN W_S_仕入伝票HF_集約参照_合算データ.伝票区分 = 1 THEN -1*(W_S_仕入伝票HF_集約参照_合算データ.伝票合計金額 + W_S_仕入伝票HF_集約参照_合算データ.伝票外税消費税金額)"
			xSql = xSql & "                                                            ELSE (W_S_仕入伝票HF_集約参照_合算データ.伝票合計金額 + W_S_仕入伝票HF_集約参照_合算データ.伝票外税消費税金額)"
			xSql = xSql & "                        END) AS 店舗伝票合計金額"
			Call csMonitorLog("crw.asp", "afInsertNichiji18")
		Else
			'純売上(税抜)・総売上(税抜)を選択した場合【税抜金額】
			xSql = xSql & "                  , SUM(CASE WHEN W_S_仕入伝票HF_集約参照_合算データ.伝票区分 = 1 THEN -1*W_S_仕入伝票HF_集約参照_合算データ.伝票合計金額"
			xSql = xSql & "                                                            ELSE W_S_仕入伝票HF_集約参照_合算データ.伝票合計金額"
			xSql = xSql & "                        END) AS 店舗伝票合計金額"
			Call csMonitorLog("crw.asp", "afInsertNichiji19")
		End If
	Else
	'店舗金額表示
		If Cstr(apintUriageKbn) = "1" Or Cstr(apintUriageKbn) = "3" Then
			'純売上(税込)・総売上(税込)を選択した場合【税込金額】
			xSql = xSql & "                  , SUM(CASE WHEN W_S_仕入伝票HF_集約参照_合算データ.伝票区分 = 1 THEN -1*(W_S_仕入伝票HF_集約参照_合算データ.店舗伝票合計金額 + W_S_仕入伝票HF_集約参照_合算データ.店舗伝票外税消費税金額)"
			xSql = xSql & "                                                            ELSE (W_S_仕入伝票HF_集約参照_合算データ.店舗伝票合計金額 + W_S_仕入伝票HF_集約参照_合算データ.店舗伝票外税消費税金額)"
			xSql = xSql & "                        END) AS 店舗伝票合計金額"
			Call csMonitorLog("crw.asp", "afInsertNichiji20")
		Else
			'純売上(税抜)・総売上(税抜)を選択した場合【税抜金額】
			xSql = xSql & "                  , SUM(CASE WHEN W_S_仕入伝票HF_集約参照_合算データ.伝票区分 = 1 THEN -1*W_S_仕入伝票HF_集約参照_合算データ.店舗伝票合計金額"
			xSql = xSql & "                                                            ELSE W_S_仕入伝票HF_集約参照_合算データ.店舗伝票合計金額"
			xSql = xSql & "                        END) AS 店舗伝票合計金額"
			Call csMonitorLog("crw.asp", "afInsertNichiji21")
		End If
	End If
	xSql = xSql & "               FROM " & cfGetJissekiDataSubQuery("W_S_仕入伝票HF_集約参照_合算データ",apstrDateF,apstrDateT, _
	                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
	                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
	xSql = xSql & "                  , M_店舗"
	xSql = xSql &                xWhereSIR
	xSql = xSql & "                AND M_店舗.企業CD = W_S_仕入伝票HF_集約参照_合算データ.企業CD"
	xSql = xSql & "                AND M_店舗.店舗CD = W_S_仕入伝票HF_集約参照_合算データ.店舗CD"
	xSql = xSql & "              GROUP BY W_S_仕入伝票HF_集約参照_合算データ.企業CD , W_S_仕入伝票HF_集約参照_合算データ.店舗CD,W_S_仕入伝票HF_集約参照_合算データ.精算仕入日"
	xSql = xSql & "            ) AS SIR"
	xSql = xSql & "    ON WA.企業CD = SIR.企業CD"
	xSql = xSql & "   AND WA.店舗CD = SIR.店舗CD"
	xSql = xSql & "   AND WA.売上日 = SIR.精算仕入日"
	xSql = xSql & " WHERE WA.SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND WA.作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "   AND WA.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
	xSql = xSql & "   AND WA.企業CD = " & aplngLoopKigyoCd
	Call asOutputDebugModeSqlLogTxt("afInsertNichiji(crw.asp)-7", xSql)
	Call csSQLMonitorLog("crw.asp", "afInsertNichiji7", xSql, Nothing)
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertNichiji(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		Exit Function
	End If

	If apintPrintType = 2 Then
		'------------------------------------------------------------------------
		' ワークテーブルの基盤データ(該当店舗の指定年月日数分)に前月末棚卸データをUPDATE
		'------------------------------------------------------------------------
		xPrevMonthF = DateAdd("m", -1, WK_apstrDateF)
		xPrevMonthT = DateAdd("d", -1, WK_apstrDateF)
		xPrevMonthF = cfFormatDate(datepart("yyyy",xPrevMonthF), datepart("m",xPrevMonthF), datepart("d",xPrevMonthF))
		xPrevMonthT = cfFormatDate(datepart("yyyy",xPrevMonthT), datepart("m",xPrevMonthT), datepart("d",xPrevMonthT))
		xSql = "UPDATE SVA_店舗別日次予実表 SET"
		xSql = xSql & " 前月末棚卸日 = TMP前月棚卸.年月日"
		xSql = xSql & ",前月末棚卸金額 = TMP前月棚卸.棚卸金額"
		xSql = xSql & " FROM ("
		xSql = xSql & "     SELECT 企業CD,店舗CD,年月日,棚卸金額"
		xSql = xSql & "     FROM ("
		xSql = xSql & "         SELECT 企業CD,店舗CD,年月日,SUM(棚卸金額) AS 棚卸金額,RANK() OVER (PARTITION BY 企業CD,店舗CD ORDER BY 年月日 DESC) AS REFINE_KEY"
		xSql = xSql & "         FROM G_棚卸F"
		xSql = xSql & "         WHERE 企業CD=" & aplngLoopKigyoCd
		xSql = xSql & "         AND 年月日 BETWEEN '" & xPrevMonthF & "' AND '" & xPrevMonthT & "'"
		xSql = xSql & "         GROUP BY 企業CD,店舗CD,年月日"
		xSql = xSql & "     ) AS TMP"
		xSql = xSql & " WHERE TMP.REFINE_KEY = 1"
		xSql = xSql & ") AS TMP前月棚卸"
		xSql = xSql & " WHERE TMP前月棚卸.企業CD = SVA_店舗別日次予実表.企業CD"
		xSql = xSql & " AND TMP前月棚卸.店舗CD = SVA_店舗別日次予実表.店舗CD"
		xSql = xSql & " AND SVA_店舗別日次予実表.SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & " AND SVA_店舗別日次予実表.作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql & " AND SVA_店舗別日次予実表.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
		xSql = xSql & " AND SVA_店舗別日次予実表.企業CD = " & aplngLoopKigyoCd
		Call asOutputDebugModeSqlLogTxt("afInsertNichiji(crw.asp)-8", xSql)
		Call csSQLMonitorLog("crw.asp", "afInsertNichiji8", xSql, Nothing)
		'SQL実行
		objConn.EXECUTE xSql
		If err <> 0 Then
			'エラー
		    apintErrCd = 99
			Call csOutputLogTxt(err.number, "afInsertNichiji(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		End If

		'------------------------------------------------------------------------
		' ワークテーブルの基盤データ(該当店舗の指定年月日数分)に棚卸データをUPDATE
		'------------------------------------------------------------------------
		xSql = "UPDATE SVA_店舗別日次予実表 SET"
		xSql = xSql & " 棚卸金額 = TMP棚卸.棚卸金額"
		xSql = xSql & ",累計原価金額 = 前月末棚卸金額 + TMP仕入.仕入金額累計 - TMP棚卸.棚卸金額"
		xSql = xSql & ",棚卸日ﾁｪｯｸ = CASE WHEN TMP棚卸.棚卸金額 IS NULL THEN 0 ELSE 1 END"
		xSql = xSql & " FROM ("
		xSql = xSql & "     SELECT 企業CD,店舗CD,年月日,SUM(棚卸金額) AS 棚卸金額"
		xSql = xSql & "     FROM G_棚卸F"
		xSql = xSql & "     WHERE 企業CD=" & aplngLoopKigyoCd
		xSql = xSql & "     GROUP BY 企業CD,店舗CD,年月日"
		xSql = xSql & ") AS TMP棚卸"
		xSql = xSql & ", "
		xSql = xSql & "(SELECT TMP仕入.企業CD,TMP仕入.店舗CD,TMP仕入.売上日,SUM(BASE.仕入金額) AS 仕入金額累計"
		xSql = xSql & " FROM SVA_店舗別日次予実表 AS TMP仕入"
		xSql = xSql & " LEFT JOIN SVA_店舗別日次予実表 AS BASE"
		xSql = xSql & " ON BASE.SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & " AND BASE.作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql & " AND BASE.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
		xSql = xSql & " AND BASE.企業CD = TMP仕入.企業CD"
		xSql = xSql & " AND BASE.店舗CD = TMP仕入.店舗CD"
		xSql = xSql & " AND BASE.売上日 >= '" & WK_apstrDateF & "'"
		xSql = xSql & " AND BASE.売上日 <= TMP仕入.売上日"
		xSql = xSql & " WHERE TMP仕入.SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & " AND TMP仕入.作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql & " AND TMP仕入.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
		xSql = xSql & " AND TMP仕入.企業CD=" & aplngLoopKigyoCd
		xSql = xSql & " GROUP BY TMP仕入.企業CD,TMP仕入.店舗CD,TMP仕入.売上日"
		xSql = xSql & ") AS TMP仕入"
		xSql = xSql & " WHERE TMP棚卸.企業CD = SVA_店舗別日次予実表.企業CD"
		xSql = xSql & " AND TMP棚卸.店舗CD = SVA_店舗別日次予実表.店舗CD"
		xSql = xSql & " AND TMP棚卸.年月日 = SVA_店舗別日次予実表.売上日"
		xSql = xSql & " AND TMP仕入.企業CD = SVA_店舗別日次予実表.企業CD"
		xSql = xSql & " AND TMP仕入.店舗CD = SVA_店舗別日次予実表.店舗CD"
		xSql = xSql & " AND TMP仕入.売上日 = SVA_店舗別日次予実表.売上日"
		xSql = xSql & " AND SVA_店舗別日次予実表.SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & " AND SVA_店舗別日次予実表.作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql & " AND SVA_店舗別日次予実表.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
		xSql = xSql & " AND SVA_店舗別日次予実表.企業CD = " & aplngLoopKigyoCd
		Call asOutputDebugModeSqlLogTxt("afInsertNichiji(crw.asp)-9", xSql)
		Call csSQLMonitorLog("crw.asp", "afInsertNichiji9", xSql, Nothing)
		'SQL実行
		objConn.EXECUTE xSql
		If err <> 0 Then
			'エラー
		    apintErrCd = 99
			Call csOutputLogTxt(err.number, "afInsertNichiji(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		End If
	End If


	afInsertNichiji = True
	
End Function


Function afInsertGetsuji()
'************************************************************************
'*	関数名			: Function afInsertGetsuji()
'*	機能概要		: 年間・月次予実表のﾜｰｸ登録処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.8.11 新規作成 by 神田
'*                  : Rev 15.4.16  [SVA_店舗別日次予実表]に[ｻｰﾊﾞｰ名]の項目追加  by 森川
'************************************************************************
'* SQL用変数 *
Dim xSql 		'SQL文
Dim xWhere 		'WHERE句
Dim xWhereYOS 	'WHERE句予実
Dim xWhereZEN 	'WHERE句前実
Dim xWhereJIN 	'WHERE句人員
Dim xWhereSIR 	'WHERE句仕入
Dim xWhereJIT 	'WHERE句実働

'* ﾃﾞｰﾀ取得用変数 *
Dim xIdx			'ﾙｰﾌﾟｶｳﾝﾀ
Dim xIndex 			'ﾙｰﾌﾟｶｳﾝﾀ
Dim xIndex2 		'ﾙｰﾌﾟｶｳﾝﾀ
Dim xTaisyoTen()
Dim xResult			'検索結果
Dim xCnt			'検索結果件数
Dim xUriDate  		'売上日
Dim xUriDate_Zen  	'前年売上日
Dim xSyuCd_WK 		'週CD
Dim xMonthCnt 		'対象期間が何月あるか
Dim xSyuCnt
Dim xSyuCntIdx
Dim xDateFm
Dim xDateTm
Dim xDateFm_Zen
Dim xDateTm_Zen
Dim xPrevYearF
Dim xPrevYearT

'* 勤怠・仕入ﾃﾞｰﾀ取得用(ﾙｰﾌﾟ用)変数 *
Dim xGatsudoArray()	'月度ﾃﾞｰﾀ(SVA_店舗別日次予実表)
Dim xGatsudoCnt		'月度ﾃﾞｰﾀ数
Dim xGatsudoFrom	'月度開始日
Dim xGatsudoTo		'月度終了日
Dim xGatsudo		'月度
Dim xGatsudoBefore	'前月度
Dim xSubWhereJIN 	'月度WHERE句人員
Dim xSubWhereSIR 	'月度WHERE句仕入
Dim xSubWhereJIT 	'月度WHERE句実働
Dim xTmpDate

'* 帳票表示設定用 *
Dim xJoinSql
Dim xItemKigyoCD_L
Dim xItemKigyoNM_L
Dim xItemKigyoDisp_R
Dim xItemTenpoNM

On Error Resume Next
    
    Call csMonitorLog("crw.asp", "afInsertGetsuji1")


	afInsertGetsuji = False

	'売上月度開始～終了、および前年売上月度開始～終了の算出
	Call csGetGetudo(apstrDateF, apstrKessanD, apintGetudoFlg, xDateFm)
	Call csGetGetudo(apstrDateT, apstrKessanD, apintGetudoFlg, xDateTm)
	Call csGetGetudo(apstrDateF_Zen, apstrKessanD, apintGetudoFlg, xDateFm_Zen)
	Call csGetGetudo(apstrDateT_Zen, apstrKessanD, apintGetudoFlg, xDateTm_Zen)
	If apblnDebugMode Then
		Call csOutputLogTxt(err.number, "afInsertGetsuji(crw.asp):" & err.Description & "【xDateFm】" & xDateFm & "【xDateTm】" & xDateTm & "【xDateFm_Zen】" & xDateFm_Zen & "【xDateTm_Zen】" & xDateTm_Zen, "Debug",SESSION("PROCID"))
	End If


	'------------------------------------------------------------------------
	'WHERE句作成
	'------------------------------------------------------------------------
	xWhere    = ""
	xWhere    = xWhere & " WHERE A_月別売上F.企業CD = " & aplngLoopKigyoCd
	xWhere    = xWhere & "   AND A_月別売上F.売上年月 >= '" & xDateFm & "'"
	xWhere    = xWhere & "   AND A_月別売上F.売上年月 <= '" & xDateTm & "'"
	xWhereZEN = ""
	xWhereZEN = xWhereZEN & " WHERE A_月別売上F.企業CD = " & aplngLoopKigyoCd
	xWhereZEN = xWhereZEN & "   AND A_月別売上F.売上年月 >= '" & xDateFm_Zen & "'"
	xWhereZEN = xWhereZEN & "   AND A_月別売上F.売上年月 <= '" & xDateTm_Zen & "'"
	xWhereYOS = ""
	xWhereYOS = xWhereYOS & " WHERE A_月別売上予算F.企業CD = " & aplngLoopKigyoCd
	xWhereYOS = xWhereYOS & "   AND A_月別売上予算F.売上年月 >= '" & xDateFm & "'"
	xWhereYOS = xWhereYOS & "   AND A_月別売上予算F.売上年月 <= '" & xDateTm & "'"
	'勤怠予定出力区分により作成
	If apintKintaiKbn = 1 Then
		xWhereJIN = ""
		xWhereJIN = xWhereJIN & " WHERE E_人員配置F.企業CD = " & aplngLoopKigyoCd
		Call csMonitorLog("crw.asp", "afInsertGetsuji2")
	Else
		xWhereJIN = ""
		xWhereJIN = xWhereJIN & " WHERE B_勤怠予定ﾃﾞｰﾀ.企業CD = " & aplngLoopKigyoCd
		Call csMonitorLog("crw.asp", "afInsertGetsuji3")
	End If
	xWhereSIR = ""
	xWhereSIR = xWhereSIR & " WHERE W_S_仕入伝票HF_集約参照_合算データ.作成日時　= '" & apstrCreateDate & "'"
	xWhereSIR = xWhereSIR & "   AND W_S_仕入伝票HF_集約参照_合算データ.AspitID = '" & CStr(Session("AspitId")) & "'"
	xWhereSIR = xWhereSIR & "   AND W_S_仕入伝票HF_集約参照_合算データ.企業CD = " & aplngLoopKigyoCd
	If Cint(agintKeihi) = 0 Then
		xWhereSIR = xWhereSIR & "   AND W_S_仕入伝票HF_集約参照_合算データ.経費区分 <> 1"
		Call csMonitorLog("crw.asp", "afInsertGetsuji4")
	End If
	xWhereJIT = ""
	xWhereJIT = xWhereJIT & " WHERE B_日別実働時間F.企業CD = " & aplngLoopKigyoCd
	'店舗条件設定
	If Cstr(Session("PROCID")) <> P_CON_HONBU Then
	'ｼﾞｰ・ｻﾞｰ・SVR
		xWhere    = xWhere    & "   AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR, A_月別売上F.企業CD) ,8) + RIGHT('000' + CONVERT(VARCHAR, A_月別売上F.店舗CD), 4)) IN ("
		xWhereZEN = xWhereZEN & "   AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR, A_月別売上F.企業CD) ,8) + RIGHT('000' + CONVERT(VARCHAR, A_月別売上F.店舗CD), 4)) IN ("
		xWhereYOS = xWhereYOS & "   AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR, A_月別売上予算F.企業CD) ,8) + RIGHT('000' + CONVERT(VARCHAR, A_月別売上予算F.店舗CD), 4)) IN ("
		If Cstr(apintKintaiKbn) = "1" Then
		    xWhereJIN = xWhereJIN & "   AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR, E_人員配置F.企業CD) ,8) + RIGHT('000' + CONVERT(VARCHAR, E_人員配置F.店舗CD), 4)) IN ("
		    Call csMonitorLog("crw.asp", "afInsertGetsuji5")
		Else
		    xWhereJIN = xWhereJIN & "   AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR, B_勤怠予定ﾃﾞｰﾀ.企業CD) ,8) + RIGHT('000' + CONVERT(VARCHAR, B_勤怠予定ﾃﾞｰﾀ.店舗CD), 4)) IN ("
		    Call csMonitorLog("crw.asp", "afInsertGetsuji6")
		End If
		xWhereSIR = xWhereSIR & "   AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR, W_S_仕入伝票HF_集約参照_合算データ.企業CD) ,8) + RIGHT('000' + CONVERT(VARCHAR, W_S_仕入伝票HF_集約参照_合算データ.店舗CD), 4)) IN ("
		xWhereJIT = xWhereJIT & "   AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR, B_日別実働時間F.企業CD) ,8) + RIGHT('000' + CONVERT(VARCHAR, B_日別実働時間F.店舗CD), 4)) IN ("
	Else
	'本部・店舗
		xWhere    = xWhere    & "   AND A_月別売上F.店舗CD IN ("
		xWhereZEN = xWhereZEN & "   AND A_月別売上F.店舗CD IN ("
		xWhereYOS = xWhereYOS & "   AND A_月別売上予算F.店舗CD IN ("
		If Cstr(apintKintaiKbn) = "1" Then
		    xWhereJIN = xWhereJIN & "   AND E_人員配置F.店舗CD IN ("
		    Call csMonitorLog("crw.asp", "afInsertGetsuji7")
		Else
		    xWhereJIN = xWhereJIN & "   AND B_勤怠予定ﾃﾞｰﾀ.店舗CD IN ("
		    Call csMonitorLog("crw.asp", "afInsertGetsuji8")
		End If
		xWhereSIR = xWhereSIR & "   AND W_S_仕入伝票HF_集約参照_合算データ.店舗CD IN ("
		xWhereJIT = xWhereJIT & "   AND B_日別実働時間F.店舗CD IN ("
	End If
	
	If apblnFlgTenpoNoSelect = True Then
	'店舗選択なし
		If Cstr(Trim(aplngSelKigyoCd)) = "0" Or Cstr(Session("PROCID")) = P_CON_HONBU Then
		'企業選択なし
			xWhere    = xWhere    & apstrAllTenpoData & ") "
			xWhereZEN = xWhereZEN & apstrAllTenpoData & ") "
			xWhereYOS = xWhereYOS & apstrAllTenpoData & ") "
			xWhereJIN = xWhereJIN & apstrAllTenpoData & ") "
			xWhereSIR = xWhereSIR & apstrAllTenpoData & ") "
			xWhereJIT = xWhereJIT & apstrAllTenpoData & ") "
			Call csMonitorLog("crw.asp", "afInsertGetsuji9")
		Else
		'企業選択あり かつ ｼﾞｰ・ｻﾞｰ・SVR時(企業CD + 店舗CDでapstrAllTenpoDataを作成しているとき)
			Dim xKigyoTenpoTbl
			Dim xTenpo
			Dim xKigyoIdx
			xKigyoTenpoTbl = Split(Replace(apstrAllTenpoData,"'",""),",")
			For xKigyoIdx = 0 To Ubound(xKigyoTenpoTbl)
				If Clng(aplngLoopKigyoCd) = Clng(Left(Trim(xKigyoTenpoTbl(xKigyoIdx)),8)) Then
					If xTenpo = "" Then
						xTenpo = "'" & xKigyoTenpoTbl(xKigyoIdx)
					Else
						xTenpo = xTenpo & "','" & xKigyoTenpoTbl(xKigyoIdx)
					End If
				End If
			Next
			xTenpo = xTenpo & "'"
			xWhere    = xWhere    & xTenpo & ") "
			xWhereZEN = xWhereZEN & xTenpo & ") "
			xWhereYOS = xWhereYOS & xTenpo & ") "
			xWhereJIN = xWhereJIN & xTenpo & ") "
			xWhereSIR = xWhereSIR & xTenpo & ") "
			xWhereJIT = xWhereJIT & xTenpo & ") "
			Call csMonitorLog("crw.asp", "afInsertGetsuji10")
		End If
	Else
		xWhere    = xWhere    & apstrSelTenpoCd & ") "
		xWhereZEN = xWhereZEN & apstrSelTenpoCd & ") "
		xWhereYOS = xWhereYOS & apstrSelTenpoCd & ") "
		xWhereJIN = xWhereJIN & apstrSelTenpoCd & ") "
		xWhereSIR = xWhereSIR & apstrSelTenpoCd & ") "
		xWhereJIT = xWhereJIT & apstrSelTenpoCd & ") "
		Call csMonitorLog("crw.asp", "afInsertGetsuji11")
	End If

	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(aplngLogonKigyoCd, apstrTenpoCd, apstrKigyoKbn, "WK_TBL", "企業CD", "店舗CD" _
						, xJoinSql, xItemKigyoCD_L, xItemKigyoNM_L, xItemKigyoDisp_R _
						, xItemTenpoNM, False) Then
		'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afInsertGetsuji(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",Session("PROCID"))
		Call asErrorHTML(SQL_NG)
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
	Dim xJissekiKigyoCd
	xJissekiKigyoCd = Replace(CStr(aplngLoopKigyoCd), " ", "")
	If Cstr(Session("PROCID")) = P_CON_SVR Then
		'SVR時は0をセットする
		xJissekiKigyoCd = 0
	End If

	'------------------------------------------------------
	' ワークテーブルの基盤データ(該当店舗の指定年度分)作成
	'------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT WK_TBL.企業CD,WK_TBL.店舗CD"
	xSql = xSql & "     , " & xItemTenpoNM   & " AS 店舗名称"
	xSql = xSql & "     , " & xItemKigyoCD_L & " AS 企業CDL"
	xSql = xSql & "     , " & xItemKigyoNM_L & " AS 企業名称L"
	xSql = xSql & "     , " & xItemKigyoDisp_R & " AS 企業名称R"
	xSql = xSql & " FROM ("
	xSql = xSql & "       SELECT u.企業CD,u.店舗CD"
	xSql = xSql & "         FROM ("
	xSql = xSql & "               SELECT a.企業CD , a.店舗CD"
	xSql = xSql & "                 FROM ("
	xSql = xSql & "                       SELECT A_月別売上F.企業CD , A_月別売上F.店舗CD AS 店舗CD"
	xSql = xSql & "                         FROM " & cfGetJissekiDataSubQuery("A_月別売上F",apstrDateF,apstrDateT, _
	                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
	                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
	xSql = xSql &                         xWhere
	xSql = xSql & "                        UNION"
	xSql = xSql & "                       SELECT A_月別売上予算F.企業CD , A_月別売上予算F.店舗CD"
	xSql = xSql & "                         FROM " & cfGetJissekiDataSubQuery("A_月別売上予算F",apstrDateF,apstrDateT, _
	                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
	                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
	xSql = xSql &                         xWhereYOS
	xSql = xSql & "                      ) AS a "
	xSql = xSql & "                GROUP BY a.企業CD,a.店舗CD "
	xSql = xSql & "                UNION"
	xSql = xSql & "               SELECT A_月別売上F.企業CD , A_月別売上F.店舗CD"
	xSql = xSql & "                         FROM " & cfGetJissekiDataSubQuery("A_月別売上F",apstrDateF_Zen,apstrDateT_Zen, _
	                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
	                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
	xSql = xSql &                 xWhereZEN
	xSql = xSql & "              ) AS u "
	xSql = xSql & "        GROUP BY u.企業CD,u.店舗CD"
	xSql = xSql & "      ) WK_TBL"
	xSql = xSql &  xJoinSql
	xSql = xSql & " ORDER BY WK_TBL.企業CD,WK_TBL.店舗CD"
	Call asOutputDebugModeSqlLogTxt("afInsertGetsuji(crw.asp)-1", xSql)
	Call csSQLMonitorLog("crw.asp", "afInsertGetsuji1", xSql, Nothing)
	'SQL実行
	xResult = cfMkArraySearchData(xSql,xCnt,xTaisyoTen,False)
	Select Case xResult
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afInsertGetsuji(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
		'ﾃﾞｰﾀ無し
			apintErrCd = 99
			afInsertGetsuji = True
			Exit Function
	End Select

	'この企業ではﾃﾞｰﾀ有り
	apblnKigyoDataExistFlg = True
	
	'件数分繰り返す 
	For xIdx = 0 To xCnt-1
		xIndex = 0		'対象期間の日のカウンタ
		xSyuCnt = 0		'何週目かのカウンタ
		xSyuCntIdx = 0	'一週間のカウンタ

		xMonthCnt = 12			'対象期間月数
		xSyuCd_WK = apstrSyuCd	'対象期間開始日の週CD(何週目か)

		'対象期間の月数分ループ(決算開始月～決算月までのデータ生成)
		Do While xIndex < xMonthCnt
			xUriDate = DateAdd("m",xIndex,apUriDateBase)
			'前年売上日

			'同日･･･当年の日付のちょうど1年前
			xUriDate_Zen = DateAdd("yyyy",-1,xUriDate)

			xSql = "INSERT INTO SVA_店舗別日次予実表 "
			xSql = xSql & "(SESSIONID"
			xSql = xSql & ",作成日時"
			xSql = xSql & ",ｻｰﾊﾞｰ名"
			xSql = xSql & ",企業CD"
			xSql = xSql & ",店舗CD"
			xSql = xSql & ",店舗名称"
			xSql = xSql & ",企業CDL"
			xSql = xSql & ",企業名称L"
			xSql = xSql & ",企業名称R"
			xSql = xSql & ",週計ﾌﾗｸﾞ"
			xSql = xSql & ",月計ﾌﾗｸﾞ"
			xSql = xSql & ",売上日"
			xSql = xSql & ",表示日付"
			xSql = xSql & ",週CD"
			xSql = xSql & ",週番号"
			xSql = xSql & ",曜日"
			xSql = xSql & ",天候"
			xSql = xSql & ",予算金額"
			xSql = xSql & ",実績金額"
			xSql = xSql & ",前年売上日"
			xSql = xSql & ",前年実績金額"
			xSql = xSql & ",予算社員労働時間"
			xSql = xSql & ",予算PA労働時間"
			xSql = xSql & ",実績社員労働時間"
			xSql = xSql & ",実績PA労働時間"
			xSql = xSql & ",仕入金額"
			xSql = xSql & ",実績客数"
			xSql = xSql & ",対象日"
			xSql = xSql & ",開始日"
			xSql = xSql & ",終了日"
			xSql = xSql & ",地区業態CD"
			xSql = xSql & ") VALUES ( "
			xSql = xSql & "'" & apstrSessionID  & "',"
			xSql = xSql & "'" & apstrCreateDate & "'"
			xSql = xSql & "     ,  '" & apstrServerName & "'"
			xSql = xSql & "     ,  " & xTaisyoTen(0, xIdx)
			xSql = xSql & "     ,  " & xTaisyoTen(1, xIdx)
			xSql = xSql & "     , '" & xTaisyoTen(2, xIdx) & "'"
			If xTaisyoTen(3, xIdx) <> "" Then
				xSql = xSql & "     ,  " & xTaisyoTen(3, xIdx)
				xSql = xSql & "     , '" & xTaisyoTen(4, xIdx) & "'"
			Else
				xSql = xSql & "     , NULL"
				xSql = xSql & "     , NULL"
			End If
			If xTaisyoTen(5, xIdx) <> "" Then
				xSql = xSql & "     ,  '" & xTaisyoTen(5, xIdx) & "'"
			Else
				xSql = xSql & "     , NULL"
			End If
			xSql = xSql & ",0,0,"					'週計ﾌﾗｸﾞ,月計ﾌﾗｸﾞ
			xSql = xSql & "'" & xUriDate & "',"		'売上日(売上月の月度開始日or月度終了日(月度フラグで決定))
			xSql = xSql & "'" & apstrTaisyo & "',"	'表示日付(対象月開始として代用)
			xSql = xSql & "'',"						'週CD
			xSql = xSql & "0,"						'週番号
			xSql = xSql & "'',"						'曜日
			xSql = xSql & "0,0,0,"					'天候,予算金額,実績金額
			xSql = xSql & "'"  & Right(xUriDate_Zen,5) & "',"		'前年売上日
			xSql = xSql & "0,0,0,0,0,0,0, " '前年実績金額,予算社員労働時間,予算PA労働時間,実績社員労働時間,実績PA労働時間,仕入金額,実績客数
			xSql = xSql & "'" & apstrHeader & "　" & Format(WK_apstrDateF,"YYYY年MM月DD日") & " ～ " & Format(WK_apstrDateT,"YYYY年MM月DD日") & "', "	'対象日：9999年99月度 9999年99月99日 ～ 9999年99月99日
			xSql = xSql & "'" & WK_apstrDateF & "','" & WK_apstrDateT & "'"		'開始日,終了日
			xSql = xSql & ",0"	'地区業態CDは0で登録 Rev 12.1.23
			xSql = xSql & ")"
			Call asOutputDebugModeSqlLogTxt("afInsertGetsuji(crw.asp)-2", xSql)
			Call csSQLMonitorLog("crw.asp", "afInsertGetsuji2_" & xIdx & "_" & xIndex, xSql, Nothing)
			'SQL実行
			objConn.EXECUTE xSql
			If err <> 0 Then
				'ｴﾗｰ
			    apintErrCd = 99
				Call csOutputLogTxt(err.number, "afInsertGetsuji(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				Exit Function
			End If

			'各カウンタのインクリメント
			xIndex = xIndex + 1
			xIndex2 = xIndex2 + 1
			xSyuCntIdx = xSyuCntIdx + 1
		Loop
	Next


	'------------------------------------------------------------------------
	' ワークテーブルの基盤データ(該当店舗の指定年度分)に予実データをUPDATE
	'------------------------------------------------------------------------
	xSql = "UPDATE SVA_店舗別日次予実表"
	xSql = xSql & "   SET 予算客数 = YOJ.予算客数, "
	xSql = xSql & "       予算金額 = YOJ.予算金額,"
	xSql = xSql & "       実績客数 = YOJ.実績客数,"
	xSql = xSql & "       実績金額 = YOJ.実績金額,"
	xSql = xSql & "       差異客数 = YOJ.実績客数 - YOJ.予算客数,"
	xSql = xSql & "       売上差異 = YOJ.実績金額 - YOJ.予算金額,"
	xSql = xSql & "       前年実績差異 = YOJ.実績金額"
	xSql = xSql & "  FROM SVA_店舗別日次予実表 AS WA"
	xSql = xSql & " INNER JOIN ("
	xSql = xSql & "             SELECT a.企業CD , a.店舗CD , M_店舗.店舗名称 , a.売上年月"
	xSql = xSql & "                  , SUM(a.予算客数) AS 予算客数"
	xSql = xSql & "                  , SUM(a.予算金額) AS 予算金額"
	xSql = xSql & "                  , SUM(a.実績客数) AS 実績客数"
	xSql = xSql & "                  , SUM(a.実績金額) AS 実績金額"
	xSql = xSql & "               FROM ("
	xSql = xSql & "                     SELECT A_月別売上F.企業CD , A_月別売上F.店舗CD AS 店舗CD, A_月別売上F.売上年月"
	xSql = xSql & "                          , 0 AS 予算客数 , 0 AS 予算金額"
	xSql = xSql & "                          , A_月別売上F.客数 AS 実績客数"
	Select Case Cstr(apintUriageKbn)
	Case "1"'純売上(税込)
	    xSql = xSql & "                      , A_月別売上F.純売上 + A_月別売上F.消費税 AS 実績金額"
	    Call csMonitorLog("crw.asp", "afInsertGetsuji12")
	Case "2"'純売上(税抜)
	    xSql = xSql & "                      , A_月別売上F.純売上 AS 実績金額"
	    Call csMonitorLog("crw.asp", "afInsertGetsuji13")
	Case "3"'総売上(税込)
	    xSql = xSql & "                      , A_月別売上F.総売上 + A_月別売上F.消費税 + A_月別売上F.値割引税 AS 実績金額"
	    Call csMonitorLog("crw.asp", "afInsertGetsuji14")
	Case "4"'総売上(税抜)
	    xSql = xSql & "                      , A_月別売上F.総売上 AS 実績金額"
	    Call csMonitorLog("crw.asp", "afInsertGetsuji15")
	End Select
	xSql = xSql & "                       FROM " & cfGetJissekiDataSubQuery("A_月別売上F",apstrDateF,apstrDateT, _
	                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
	                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
	xSql = xSql & "                      INNER JOIN M_店舗"
	xSql = xSql & "                         ON A_月別売上F.企業CD = M_店舗.企業CD"
	xSql = xSql & "                        AND A_月別売上F.店舗CD = M_店舗.店舗CD"
	xSql = xSql &                        xWhere
	xSql = xSql & "                      UNION"
	xSql = xSql & "                     SELECT A_月別売上予算F.企業CD , A_月別売上予算F.店舗CD, A_月別売上予算F.売上年月"
	xSql = xSql & "                          , A_月別売上予算F.客数 AS 予算客数, A_月別売上予算F.金額 AS 予算金額"
	xSql = xSql & "                          , 0 AS 実績客数, 0 AS 実績金額"
	xSql = xSql & "                       FROM " & cfGetJissekiDataSubQuery("A_月別売上予算F",apstrDateF,apstrDateT, _
	                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
	                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
	xSql = xSql & "                      INNER JOIN M_店舗"
	xSql = xSql & "                         ON A_月別売上予算F.企業CD = M_店舗.企業CD"
	xSql = xSql & "                        AND A_月別売上予算F.店舗CD = M_店舗.店舗CD"
	xSql = xSql &                        xWhereYOS
	xSql = xSql & "                    ) AS a "
	xSql = xSql & "               LEFT JOIN ("
	xSql = xSql & "                     SELECT A_月別売上F.*"
	xSql = xSql & "                       FROM " & cfGetJissekiDataSubQuery("A_月別売上F",apstrDateF,apstrDateT, _
	                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
	                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
	xSql = xSql & "                      INNER JOIN M_店舗"
	xSql = xSql & "                         ON A_月別売上F.企業CD = M_店舗.企業CD"
	xSql = xSql & "                        AND A_月別売上F.店舗CD = M_店舗.店舗CD"
	xSql = xSql & "                      WHERE A_月別売上F.企業CD = " & aplngLoopKigyoCd
	xSql = xSql & "                         ) AS A_月別売上F"
	xSql = xSql & "                 ON a.企業CD = A_月別売上F.企業CD"
	xSql = xSql & "                AND a.店舗CD = A_月別売上F.店舗CD"
	xSql = xSql & "                AND a.売上年月 = A_月別売上F.売上年月"
	xSql = xSql & "               ,M_店舗 " 
	xSql = xSql & "              WHERE M_店舗.企業CD = a.企業CD"
	xSql = xSql & "                AND M_店舗.店舗CD = a.店舗CD"
	xSql = xSql & "              GROUP BY a.企業CD,a.店舗CD,M_店舗.店舗名称,a.売上年月"
	xSql = xSql & "            ) AS YOJ"
	xSql = xSql & "    ON WA.企業CD = YOJ.企業CD"
	xSql = xSql & "   AND WA.店舗CD = YOJ.店舗CD"
	xSql = xSql & "   AND LEFT(WA.売上日,7) = YOJ.売上年月"
	xSql = xSql & " WHERE WA.SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND WA.作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "   AND WA.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
	xSql = xSql & "   AND WA.企業CD = " & aplngLoopKigyoCd
	Call asOutputDebugModeSqlLogTxt("afInsertGetsuji(crw.asp)-3", xSql)
	Call csSQLMonitorLog("crw.asp", "afInsertGetsuji3", xSql, Nothing)
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'ｴﾗｰ
		apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertGetsuji(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		Exit Function
	End If


	'------------------------------------------------------------------------
	' ワークテーブルの基盤データ(該当店舗の指定年月日数分)に前年データをUPDATE
	'------------------------------------------------------------------------
	xSql = "UPDATE SVA_店舗別日次予実表 "
	xSql = xSql & "   SET 前年実績金額 = ZEN.前年実績金額, "
	xSql = xSql & "       前年実績差異 = WA.前年実績差異 - ZEN.前年実績金額"
	xSql = xSql & "  FROM SVA_店舗別日次予実表 AS WA"
	xSql = xSql & " INNER JOIN ("
	xSql = xSql & "             SELECT A_月別売上F.企業CD , A_月別売上F.店舗CD , M_店舗.店舗名称, A_月別売上F.売上年月"
	Select Case Cstr(apintUriageKbn)
		Case "1"'純売上(税込)
	xSql = xSql & "                  , A_月別売上F.純売上 + A_月別売上F.消費税 AS 前年実績金額"
		Case "2"'純売上(税抜)
	xSql = xSql & "                  , A_月別売上F.純売上 AS 前年実績金額"
		Case "3"'総売上(税込)
	xSql = xSql & "                  , A_月別売上F.総売上 + A_月別売上F.消費税 + A_月別売上F.値割引税 AS 前年実績金額"
		Case "4"'総売上(税抜)
	xSql = xSql & "                  , A_月別売上F.総売上 AS 前年実績金額"
	End Select
	xSql = xSql & "               FROM " & cfGetJissekiDataSubQuery("A_月別売上F",apstrDateF_Zen,apstrDateT_Zen, _
	                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
	                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
	xSql = xSql & "              INNER JOIN M_店舗"
	xSql = xSql & "                 ON A_月別売上F.企業CD = M_店舗.企業CD"
	xSql = xSql & "                AND A_月別売上F.店舗CD = M_店舗.店舗CD"
	xSql = xSql &                xWhereZEN
	xSql = xSql & "            ) AS ZEN"
	xSql = xSql & "    ON WA.企業CD = ZEN.企業CD"
	xSql = xSql & "   AND WA.店舗CD = ZEN.店舗CD"
	xSql = xSql & "   AND LEFT(WA.前年売上日,2) = RIGHT(ZEN.売上年月,2)"
	xSql = xSql & " WHERE WA.SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND WA.作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "   AND WA.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
	xSql = xSql & "   AND WA.企業CD = " & aplngLoopKigyoCd
	Call asOutputDebugModeSqlLogTxt("afInsertGetsuji(crw.asp)-4", xSql)
	Call csSQLMonitorLog("crw.asp", "afInsertGetsuji4", xSql, Nothing)
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'ｴﾗｰ
		apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertGetsuji(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		Exit Function
	End If



	'************************************************************************
	'　人員ﾃﾞｰﾀ・実働ﾃﾞｰﾀ・仕入ﾃﾞｰﾀ　は月別のﾃﾞｰﾀを持っていないので
	'　ﾜｰｸに登録している月度ごとに登録する
	'************************************************************************

	'==============================
	' ﾜｰｸに登録している月度を取得
	'==============================
	xSql = ""
	xSql = xSql & "SELECT 売上日"
	xSql = xSql & "  FROM SVA_店舗別日次予実表"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "   AND ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
	xSql = xSql & "   AND 企業CD = " & aplngLoopKigyoCd
	xSql = xSql & " GROUP BY 売上日"
	Call asOutputDebugModeSqlLogTxt("afInsertGetsuji(crw.asp)-5", xSql)
	Call csSQLMonitorLog("crw.asp", "afInsertGetsuji5", xSql, Nothing)
	'SQL実行
	Select Case cfMkArraySearchData(xSql ,xGatsudoCnt ,xGatsudoArray ,False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afInsertGetsuji(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
		'ﾃﾞｰﾀ無し
			apintErrCd = 99
			afInsertGetsuji = True
			Exit Function
	End Select
	
	'------------------------------------------------------------------------
	' ワークテーブルの基盤データ(該当店舗の指定年月日数分)に前年末棚卸データをUPDATE
	'------------------------------------------------------------------------
	xTmpDate = Dateadd("m",-1,xGatsudoArray(0,0))
	xTmpDate = cfFormatDate(DatePart("yyyy",xTmpDate), DatePart("m",xTmpDate), DatePart("d",xTmpDate))
	Call csGetGetudo(xTmpDate, apstrKessanD, apintGetudoFlg, xGatsudo)
	Call csGetGetudoDate(xGatsudo ,apstrKessanD ,apintGetudoFlg ,xPrevYearF ,xPrevYearT)
	xSql = "UPDATE SVA_店舗別日次予実表 SET"
	xSql = xSql & " 前月末棚卸日 = TMP前月棚卸.年月日"
	xSql = xSql & ",前月末棚卸金額 = TMP前月棚卸.棚卸金額"
	xSql = xSql & " FROM ("
	xSql = xSql & "     SELECT 企業CD,店舗CD,年月日,棚卸金額"
	xSql = xSql & "     FROM ("
	xSql = xSql & "         SELECT 企業CD,店舗CD,年月日,SUM(棚卸金額) AS 棚卸金額,RANK() OVER (PARTITION BY 企業CD,店舗CD ORDER BY 年月日 DESC) AS REFINE_KEY"
	xSql = xSql & "         FROM G_棚卸F"
	xSql = xSql & "         WHERE 企業CD=" & aplngLoopKigyoCd
	xSql = xSql & "         AND 年月日 BETWEEN '" & xPrevYearF & "' AND '" & xPrevYearT & "'"
	xSql = xSql & "         GROUP BY 企業CD,店舗CD,年月日"
	xSql = xSql & "     ) AS TMP"
	xSql = xSql & "     WHERE TMP.REFINE_KEY = 1"
	xSql = xSql & ") AS TMP前月棚卸"
	xSql = xSql & " WHERE TMP前月棚卸.企業CD = SVA_店舗別日次予実表.企業CD"
	xSql = xSql & " AND TMP前月棚卸.店舗CD = SVA_店舗別日次予実表.店舗CD"
	xSql = xSql & " AND SVA_店舗別日次予実表.SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND SVA_店舗別日次予実表.作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & " AND SVA_店舗別日次予実表.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
	xSql = xSql & " AND SVA_店舗別日次予実表.企業CD = " & aplngLoopKigyoCd
	Call asOutputDebugModeSqlLogTxt("afInsertGetsuji(crw.asp)-6", xSql)
	Call csSQLMonitorLog("crw.asp", "afInsertGetsuji6", xSql, Nothing)
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertGetsuji(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		Exit Function
	End If

	
	'==============================
	' 月度ごとに登録をする
	'==============================
	For xIdx = 0 To Ubound(xGatsudoArray,2)
		'月度・月度開始日・月度終了日を取得
		Call csGetGetudo(xGatsudoArray(0,xIdx), apstrKessanD, apintGetudoFlg, xGatsudo)
		Call csGetGetudoDate(xGatsudo ,apstrKessanD ,apintGetudoFlg ,xGatsudoFrom ,xGatsudoTo)
		
		'仕入伝票データ集約プロシージャの事前実行
		If Not(afExecutePreProcedure_ShiireShuuyaku(xGatsudoFrom & xGatsudoTo)) Then
			Exit function
		End If

		If apblnDebugMode Then
			Call csOutputLogTxt(err.number, "afInsertGetsuji(crw.asp):" & err.Description _
				& "【xGatsudo】" & xGatsudo & "【xGatsudoFrom】" & xGatsudoFrom & "【xGatsudoTo】" & xGatsudoTo, "Debug",SESSION("PROCID"))
		End If

		'条件式に、開始日・終了日を追加
		If apintKintaiKbn = 1 Then
			xSubWhereJIN = ""
			xSubWhereJIN = xSubWhereJIN & "   AND E_人員配置F.年月日 >= '" & xGatsudoFrom & "'"
			xSubWhereJIN = xSubWhereJIN & "   AND E_人員配置F.年月日 <= '" & xGatsudoTo & "'"
			Call csMonitorLog("crw.asp", "afInsertGetsuji16")
		Else
			xSubWhereJIN = ""
			xSubWhereJIN = xSubWhereJIN & "   AND B_勤怠予定ﾃﾞｰﾀ.年月日 >= '" & xGatsudoFrom & "'"
			xSubWhereJIN = xSubWhereJIN & "   AND B_勤怠予定ﾃﾞｰﾀ.年月日 <= '" & xGatsudoTo & "'"
			Call csMonitorLog("crw.asp", "afInsertGetsuji17")
		End If
		
		xSubWhereSIR = ""
		xSubWhereSIR = xSubWhereSIR & "   AND W_S_仕入伝票HF_集約参照_合算データ.精算仕入日 >= '" & xGatsudoFrom  & "'"
		xSubWhereSIR = xSubWhereSIR & "   AND W_S_仕入伝票HF_集約参照_合算データ.精算仕入日 <= '" & xGatsudoTo  & "'"

		xSubWhereJIT = ""
		xSubWhereJIT = xSubWhereJIT & "   AND B_日別実働時間F.年月日 >= '" & xGatsudoFrom & "'"
		xSubWhereJIT = xSubWhereJIT & "   AND B_日別実働時間F.年月日 <= '" & xGatsudoTo & "'"

		'------------------------------------------------------------------------
		' ワークテーブルの基盤データ(該当店舗の指定年月日数分)に人員データをUPDATE
		'------------------------------------------------------------------------
		xSql = "UPDATE SVA_店舗別日次予実表"
		xSql = xSql & "   SET 予算社員労働時間 = JIN.社員労働時間,"
		xSql = xSql & "       予算PA労働時間 = JIN.PA労働時間,"
		xSql = xSql & "       予算労働時間日計 = JIN.日計"
		xSql = xSql & "  FROM SVA_店舗別日次予実表 AS WA"
		xSql = xSql & " INNER JOIN ("
		'勤怠予定出力区分により作成
		If apintKintaiKbn = 1 Then
			xSql = xSql & "       SELECT b.企業CD , b.店舗CD"
			xSql = xSql & "            , '" & xGatsudo & "' AS 集計年月"
			xSql = xSql & "            , SUM(b.社員労働時間) AS 社員労働時間"
			xSql = xSql & "            , SUM(b.PA労働時間) AS PA労働時間"
			xSql = xSql & "            , SUM(b.日計) AS 日計"
			xSql = xSql & "         FROM ("
			xSql = xSql & "               SELECT a.企業CD , a.店舗CD"
			xSql = xSql & "                    , SUM(a.社員労働時間) AS 社員労働時間"
			xSql = xSql & "                    , SUM(a.PA労働時間) AS PA労働時間"
			xSql = xSql & "                    , SUM(a.社員労働時間 + a.PA労働時間) AS 日計"
			xSql = xSql & "                 FROM ("
			xSql = xSql & "                       SELECT E_人員配置F.企業CD , E_人員配置F.店舗CD"
			xSql = xSql & "                            , SUM(E_人員配置F.労働時間) AS 社員労働時間"
			xSql = xSql & "                            , 0 AS PA労働時間"
			xSql = xSql & "                         FROM " & cfGetJissekiDataSubQuery("E_人員配置F",xGatsudoFrom,xGatsudoTo, _
			                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
			                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
			xSql = xSql & "                        INNER JOIN M_店舗"
			xSql = xSql & "                           ON E_人員配置F.企業CD = M_店舗.企業CD"
			xSql = xSql & "                          AND E_人員配置F.店舗CD = M_店舗.店舗CD"
			xSql = xSql & "                        INNER JOIN M_社員"
			xSql = xSql & "                           ON E_人員配置F.企業CD = M_社員.企業CD"
			xSql = xSql & "                          AND E_人員配置F.店舗CD = M_社員.店舗CD"
			xSql = xSql & "                          AND E_人員配置F.社員CD = M_社員.社員CD"
			xSql = xSql &                          xWhereJIN
			xSql = xSql &                          xSubWhereJIN
			xSql = xSql & "                          AND M_社員.社員区分 = 0"
			xSql = xSql & "                        GROUP BY E_人員配置F.企業CD,E_人員配置F.店舗CD"
			xSql = xSql & "                        UNION"
			xSql = xSql & "                       SELECT E_人員配置F.企業CD , E_人員配置F.店舗CD"
			xSql = xSql & "                            , 0 AS 社員労働時間"
			xSql = xSql & "                            , SUM(E_人員配置F.労働時間) AS PA労働時間"
			xSql = xSql & "                         FROM " & cfGetJissekiDataSubQuery("E_人員配置F",xGatsudoFrom,xGatsudoTo, _
			                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
			                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
			xSql = xSql & "                        INNER JOIN M_店舗"
			xSql = xSql & "                           ON E_人員配置F.企業CD = M_店舗.企業CD"
			xSql = xSql & "                          AND E_人員配置F.店舗CD = M_店舗.店舗CD"
			xSql = xSql & "                        INNER JOIN M_社員"
			xSql = xSql & "                           ON E_人員配置F.企業CD = M_社員.企業CD"
			xSql = xSql & "                          AND E_人員配置F.店舗CD = M_社員.店舗CD"
			xSql = xSql & "                          AND E_人員配置F.社員CD = M_社員.社員CD"
			xSql = xSql &                          xWhereJIN
			xSql = xSql &                          xSubWhereJIN
			xSql = xSql & "                          AND M_社員.社員区分 > 0"
			xSql = xSql & "                        GROUP BY E_人員配置F.企業CD,E_人員配置F.店舗CD"
			xSql = xSql & "                      ) AS a "
			xSql = xSql & "                GROUP BY a.企業CD,a.店舗CD"
			xSql = xSql & "              ) AS b "
			xSql = xSql & "        GROUP BY b.企業CD,b.店舗CD"
			Call csMonitorLog("crw.asp", "afInsertGetsuji18")
		Else
			xSql = xSql & "       SELECT 企業CD , 店舗CD"
			xSql = xSql & "            , '" & xGatsudo & "' AS 集計年月"
			xSql = xSql & "            , SUM(社員H) AS 社員労働時間"
			xSql = xSql & "            , SUM(PAH) AS PA労働時間"
			xSql = xSql & "            , SUM(社員H + PAH) AS 日計"
			xSql = xSql & "         FROM " & cfGetJissekiDataSubQuery("B_勤怠予定ﾃﾞｰﾀ",xGatsudoFrom,xGatsudoTo, _
			                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
			                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
			xSql = xSql &         xWhereJIN
			xSql = xSql &         xSubWhereJIN
			xSql = xSql & "         GROUP BY 企業CD , 店舗CD"
			Call csMonitorLog("crw.asp", "afInsertGetsuji19")
		End If
		xSql = xSql & "            ) AS JIN"
		xSql = xSql & "    ON WA.企業CD = JIN.企業CD"
		xSql = xSql & "   AND WA.店舗CD = JIN.店舗CD"
		xSql = xSql & "   AND LEFT(WA.売上日,7) = LEFT(JIN.集計年月,7)"
		xSql = xSql & " WHERE WA.SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND WA.作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql & "   AND WA.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
		xSql = xSql & "   AND WA.企業CD = " & aplngLoopKigyoCd
		Call asOutputDebugModeSqlLogTxt("afInsertGetsuji(crw.asp)-7", xSql)
		Call csSQLMonitorLog("crw.asp", "afInsertGetsuji7", xSql, Nothing)
		'SQL実行
		objConn.EXECUTE xSql
		If err <> 0 Then
			'ｴﾗｰ
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afInsertGetsuji(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		End If


		'------------------------------------------------------------------------
		' ワークテーブルの基盤データ(該当店舗の指定年月数分)に実働データをUPDATE
		'------------------------------------------------------------------------
		xSql = "UPDATE SVA_店舗別日次予実表 "
		xSql = xSql & "   SET 実績社員労働時間 = ABC.社員労働時間, "
		xSql = xSql & "       実績PA労働時間 = ABC.PA労働時間, "
		xSql = xSql & "       実績労働時間日計 = ABC.日計 "
		xSql = xSql & "  FROM SVA_店舗別日次予実表 AS WA"
		xSql = xSql & " INNER JOIN ("
		xSql = xSql & "       SELECT JIT.企業CD,JIT.店舗CD"
		xSql = xSql & "            , '" & xGatsudo & "' AS 集計年月"
		xSql = xSql & "            , SUM(JIT.社員労働時間) AS 社員労働時間"
		xSql = xSql & "            , SUM(JIT.PA労働時間) AS PA労働時間"
		xSql = xSql & "            , SUM(JIT.日計) AS 日計"
		xSql = xSql & "         FROM ("
		xSql = xSql & "               SELECT B_日別実働時間F.企業CD , B_日別実働時間F.店舗CD"
		xSql = xSql & "                    , SUM(B_日別実働時間F.社員実労H) AS 社員労働時間"
		xSql = xSql & "                    , SUM(B_日別実働時間F.PA実労H) AS PA労働時間"
		xSql = xSql & "                    , SUM(B_日別実働時間F.社員実労H + B_日別実働時間F.PA実労H) AS 日計"
		xSql = xSql & "                 FROM " & cfGetJissekiDataSubQuery("B_日別実働時間F",xGatsudoFrom,xGatsudoTo, _
		                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
		                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
		xSql = xSql & "                INNER JOIN M_店舗"
		xSql = xSql & "                   ON B_日別実働時間F.企業CD = M_店舗.企業CD"
		xSql = xSql & "                  AND B_日別実働時間F.店舗CD = M_店舗.店舗CD"
		xSql = xSql &                  xWhereJIT
		xSql = xSql &                  xSubWhereJIT
		xSql = xSql & "                GROUP BY B_日別実働時間F.企業CD,B_日別実働時間F.店舗CD"
		xSql = xSql & "              ) AS JIT"
		xSql = xSql & "        GROUP BY JIT.企業CD,JIT.店舗CD"
		xSql = xSql & "            ) AS ABC"
		xSql = xSql & "    ON WA.企業CD = ABC.企業CD"
		xSql = xSql & "   AND WA.店舗CD = ABC.店舗CD"
		xSql = xSql & "   AND LEFT(WA.売上日,7) = ABC.集計年月"
		xSql = xSql & " WHERE WA.SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND WA.作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql & "   AND WA.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
		xSql = xSql & "   AND WA.企業CD = " & aplngLoopKigyoCd
		Call asOutputDebugModeSqlLogTxt("afInsertGetsuji(crw.asp)-8", xSql)
		Call csSQLMonitorLog("crw.asp", "afInsertGetsuji8", xSql, Nothing)
		'SQL実行
		objConn.EXECUTE xSql
		If err <> 0 Then
			'ｴﾗｰ
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afInsertGetsuji(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		End If
		
		
		'------------------------------------------------------------------------
		' ワークテーブルの基盤データ(該当店舗の指定年月日数分)に仕入データをUPDATE
		'------------------------------------------------------------------------
		xSql = "UPDATE SVA_店舗別日次予実表 "
		xSql = xSql & "   SET 仕入金額 = ABC.店舗伝票合計金額 "
		xSql = xSql & "  FROM SVA_店舗別日次予実表 AS WA"
		xSql = xSql & " INNER JOIN ("
		xSql = xSql & "       SELECT SIR.企業CD , SIR.店舗CD"
		xSql = xSql & "            , '" & xGatsudo & "' AS 集計年月"
		If apintKingakuKbn = 0 Then
		'本部金額表示
			If Cstr(apintUriageKbn) = "1" Or Cstr(apintUriageKbn) = "3" Then
				'純売上(税込)・総売上(税込)を選択した場合【税込金額】
				xSql = xSql & "            , SUM(CASE WHEN SIR.伝票区分 = 1 THEN -1*(SIR.伝票合計金額 + SIR.伝票外税消費税金額)"
				xSql = xSql & "                                             ELSE (SIR.伝票合計金額 + SIR.伝票外税消費税金額)"
				xSql = xSql & "                  END) AS 店舗伝票合計金額"
				Call csMonitorLog("crw.asp", "afInsertGetsuji20")
			Else
				'純売上(税抜)・総売上(税抜)を選択した場合【税抜金額】
				xSql = xSql & "            , SUM(CASE WHEN SIR.伝票区分 = 1 THEN -1*SIR.伝票合計金額"
				xSql = xSql & "                                             ELSE SIR.伝票合計金額"
				xSql = xSql & "                  END) AS 店舗伝票合計金額"
				Call csMonitorLog("crw.asp", "afInsertGetsuji21")
			End If
		Else
		'店舗金額表示
			If Cstr(apintUriageKbn) = "1" Or Cstr(apintUriageKbn) = "3" Then
				'純売上(税込)・総売上(税込)を選択した場合【税込金額】
				xSql = xSql & "            , SUM(CASE WHEN SIR.伝票区分 = 1 THEN -1*(SIR.店舗伝票合計金額 + SIR.店舗伝票外税消費税金額)"
				xSql = xSql & "                                             ELSE (SIR.店舗伝票合計金額 + SIR.店舗伝票外税消費税金額)"
				xSql = xSql & "                  END) AS 店舗伝票合計金額"
				Call csMonitorLog("crw.asp", "afInsertGetsuji22")
			Else
				'純売上(税抜)・総売上(税抜)を選択した場合【税抜金額】
				xSql = xSql & "            , SUM(CASE WHEN SIR.伝票区分 = 1 THEN -1*SIR.店舗伝票合計金額"
				xSql = xSql & "                                             ELSE SIR.店舗伝票合計金額"
				xSql = xSql & "                  END) AS 店舗伝票合計金額"
				Call csMonitorLog("crw.asp", "afInsertGetsuji23")
			End If
		End If
		xSql = xSql & "         FROM (" 
		xSql = xSql & "               SELECT W_S_仕入伝票HF_集約参照_合算データ.企業CD , W_S_仕入伝票HF_集約参照_合算データ.店舗CD"
		xSql = xSql & "                    , W_S_仕入伝票HF_集約参照_合算データ.伝票区分"
		xSql = xSql & "                    , W_S_仕入伝票HF_集約参照_合算データ.店舗伝票合計金額"
		xSql = xSql & "                    , W_S_仕入伝票HF_集約参照_合算データ.伝票合計金額"
		xSql = xSql & "                    , W_S_仕入伝票HF_集約参照_合算データ.伝票外税消費税金額"
		xSql = xSql & "                    , W_S_仕入伝票HF_集約参照_合算データ.店舗伝票外税消費税金額"
		xSql = xSql & "                 FROM " & cfGetJissekiDataSubQuery("W_S_仕入伝票HF_集約参照_合算データ",xGatsudoFrom,xGatsudoTo, _
		                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
		                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
		xSql = xSql & "               , M_店舗"
		xSql = xSql &                 xWhereSIR
		xSql = xSql &                 xSubWhereSIR
		xSql = xSql & "                  AND M_店舗.企業CD = W_S_仕入伝票HF_集約参照_合算データ.企業CD"
		xSql = xSql & "                  AND M_店舗.店舗CD = W_S_仕入伝票HF_集約参照_合算データ.店舗CD"
		xSql = xSql & "              ) AS SIR"
		xSql = xSql & "        GROUP BY SIR.企業CD,SIR.店舗CD"
		xSql = xSql & "            ) AS ABC "
		xSql = xSql & "    ON WA.企業CD = ABC.企業CD"
		xSql = xSql & "   AND WA.店舗CD = ABC.店舗CD"
		xSql = xSql & "   AND LEFT(WA.売上日,7) = ABC.集計年月"
		xSql = xSql & " WHERE WA.SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND WA.作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql & "   AND WA.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
		xSql = xSql & "   AND WA.企業CD = " & aplngLoopKigyoCd
		Call asOutputDebugModeSqlLogTxt("afInsertGetsuji(crw.asp)-9", xSql)
		Call csSQLMonitorLog("crw.asp", "afInsertGetsuji9", xSql, Nothing)
		'SQL実行
		objConn.EXECUTE xSql
		If err <> 0 Then
			'ｴﾗｰ
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afInsertGetsuji(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		End If
		
		'------------------------------------------------------------------------
		' ワークテーブルの基盤データ(該当店舗の指定年月日数分)に棚卸データをUPDATE
		'------------------------------------------------------------------------
		xSql = "UPDATE SVA_店舗別日次予実表 SET"
		xSql = xSql & " 棚卸金額 = TMP棚卸.棚卸金額"
		If xIdx = 0 Then
			xSql = xSql & ",累計原価金額 = 前月末棚卸金額 + 仕入金額 - TMP棚卸.棚卸金額"
			Call csMonitorLog("crw.asp", "afInsertGetsuji24")
		Else
			xSql = xSql & ",累計原価金額 = 前月データ.棚卸金額 + 仕入金額 - TMP棚卸.棚卸金額"
			Call csMonitorLog("crw.asp", "afInsertGetsuji25")
		End If
		xSql = xSql & ",棚卸日ﾁｪｯｸ = CASE WHEN TMP棚卸.棚卸金額 IS NULL THEN 0 ELSE 1 END"
		xSql = xSql & " FROM ("
		xSql = xSql & "     SELECT 企業CD,店舗CD,年月日,棚卸金額"
		xSql = xSql & "     FROM ("
		xSql = xSql & "         SELECT 企業CD,店舗CD,年月日,SUM(棚卸金額) AS 棚卸金額,RANK() OVER (PARTITION BY 企業CD,店舗CD ORDER BY 年月日 DESC) AS REFINE_KEY"
		xSql = xSql & "         FROM G_棚卸F"
		xSql = xSql & "         WHERE 企業CD=" & aplngLoopKigyoCd
		xSql = xSql & "         AND 年月日 BETWEEN '" & xGatsudoFrom & "' AND '" & xGatsudoTo & "'"
		xSql = xSql & "         GROUP BY 企業CD,店舗CD,年月日"
		xSql = xSql & "     ) AS TMP"
		xSql = xSql & " WHERE TMP.REFINE_KEY = 1"
		xSql = xSql & ") AS TMP棚卸"
		If xIdx <> 0 Then
			xSql = xSql & ","
			xSql = xSql & "(SELECT 企業CD,店舗CD,棚卸金額"
			xSql = xSql & " FROM SVA_店舗別日次予実表"
			xSql = xSql & " WHERE SVA_店舗別日次予実表.SESSIONID = '" & apstrSessionID & "'"
			xSql = xSql & " AND SVA_店舗別日次予実表.作成日時 = '" & apstrCreateDate & "'"
			xSql = xSql & " AND SVA_店舗別日次予実表.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
			xSql = xSql & " AND LEFT(SVA_店舗別日次予実表.売上日,7) = '" & xGatsudoBefore & "'"
			xSql = xSql & ") AS 前月データ"
			Call csMonitorLog("crw.asp", "afInsertGetsuji26")
		End If
		xSql = xSql & " WHERE TMP棚卸.企業CD = SVA_店舗別日次予実表.企業CD"
		xSql = xSql & " AND TMP棚卸.店舗CD = SVA_店舗別日次予実表.店舗CD"
		If xIdx <> 0 Then
			xSql = xSql & " AND 前月データ.企業CD = SVA_店舗別日次予実表.企業CD"
			xSql = xSql & " AND 前月データ.店舗CD = SVA_店舗別日次予実表.店舗CD"
			Call csMonitorLog("crw.asp", "afInsertGetsuji27")
		End If
		xSql = xSql & " AND SVA_店舗別日次予実表.SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & " AND SVA_店舗別日次予実表.作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql & " AND SVA_店舗別日次予実表.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
		xSql = xSql & " AND SVA_店舗別日次予実表.企業CD = " & aplngLoopKigyoCd
		xSql = xSql & " AND LEFT(SVA_店舗別日次予実表.売上日,7) = '" & xGatsudo & "'"
		Call asOutputDebugModeSqlLogTxt("afInsertGetsuji(crw.asp)-10", xSql)
		Call csSQLMonitorLog("crw.asp", "afInsertGetsuji10", xSql, Nothing)
		'SQL実行
		objConn.EXECUTE xSql
		If err <> 0 Then
			'エラー
		    apintErrCd = 99
			Call csOutputLogTxt(err.number, "afInsertGetsuji(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		End If
		xGatsudoBefore = xGatsudo
	Next
	
	afInsertGetsuji = True
	
End Function


Function afInsertSumData()
'************************************************************************
'*	関数名			: Function afInsertSumData()
'*	機能概要		: 累計・週計・月計・比率・総合計ﾃﾞｰﾀ作成処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.8.11 新規作成 by 神田
'*  				: Rev 13.1.24  No.12_043 虎コーポレーション 出力種類のパターン追加 by 吉村
'*                  : Rev 15.4.16  [SVA_店舗別日次予実表]に[ｻｰﾊﾞｰ名]の項目追加  by 森川
'************************************************************************
Dim xSql

On Error Resume Next
    
    Call csMonitorLog("crw.asp", "afInsertSumData1")


	afInsertSumData = False
		

	'日次予実表
	If apintPrintType = 0 Or apintPrintType = 2 Then
		'週計データを登録
		xSql = "INSERT INTO SVA_店舗別日次予実表 "
		xSql = xSql & "(SESSIONID"
		xSql = xSql & ",作成日時"
		xSql = xSql & ",ｻｰﾊﾞｰ名"
		xSql = xSql & ",企業CD"
		xSql = xSql & ",店舗CD"
		xSql = xSql & ",店舗名称"
		xSql = xSql & ",企業CDL"
		xSql = xSql & ",企業名称L"
		xSql = xSql & ",企業名称R"
		xSql = xSql & ",週計ﾌﾗｸﾞ"
		xSql = xSql & ",月計ﾌﾗｸﾞ"
		xSql = xSql & ",売上日"
		xSql = xSql & ",表示日付"
		xSql = xSql & ",週番号"
		xSql = xSql & ",予算金額"
		xSql = xSql & ",実績金額"
		xSql = xSql & ",売上差異"
		xSql = xSql & ",前年実績金額"
		xSql = xSql & ",前年実績差異"
		xSql = xSql & ",予算社員労働時間"
		xSql = xSql & ",予算PA労働時間"
		xSql = xSql & ",予算労働時間日計"
		xSql = xSql & ",実績社員労働時間"
		xSql = xSql & ",実績PA労働時間"
		xSql = xSql & ",実績労働時間日計"
		xSql = xSql & ",仕入金額"
		xSql = xSql & ",予算客数"
		xSql = xSql & ",実績客数"
		xSql = xSql & ",差異客数"
		If apintPrintType = 2 Then
			xSql = xSql & ",棚卸金額"
			xSql = xSql & ",累計原価金額"
			xSql = xSql & ",棚卸日ﾁｪｯｸ"
			xSql = xSql & ",棚卸週ﾁｪｯｸ"
			xSql = xSql & ",前月末棚卸日"
			xSql = xSql & ",前月末棚卸金額"
			xSql = xSql & ",前週末棚卸金額"
			Call csMonitorLog("crw.asp", "afInsertSumData2")
		End If
		xSql = xSql & ",対象日"
		xSql = xSql & ",開始日"
		xSql = xSql & ",終了日"
		xSql = xSql & ",地区業態CD"
		xSql = xSql & ")"
		xSql = xSql & " "
		xSql = xSql & "SELECT"
		xSql = xSql & " SESSIONID"
		xSql = xSql & ",作成日時"
		xSql = xSql & ",ｻｰﾊﾞｰ名"
		xSql = xSql & ",SVA_店舗別日次予実表.企業CD"
		xSql = xSql & ",SVA_店舗別日次予実表.店舗CD"
		xSql = xSql & ",SVA_店舗別日次予実表.店舗名称"
		xSql = xSql & ",SVA_店舗別日次予実表.企業CDL"
		xSql = xSql & ",SVA_店舗別日次予実表.企業名称L"
		xSql = xSql & ",SVA_店舗別日次予実表.企業名称R"
		xSql = xSql & ",1 週計ﾌﾗｸﾞ"
		xSql = xSql & ",0 月計ﾌﾗｸﾞ"
		xSql = xSql & ",売上開始日"
		xSql = xSql & ",(SUBSTRING(売上開始日,6,2) + '月' + SUBSTRING(売上開始日,9,2) + '日～') 表示日付"
		xSql = xSql & ",SVA_店舗別日次予実表.週番号"
		xSql = xSql & ",SUM(予算金額) 予算金額"
		xSql = xSql & ",SUM(実績金額) 実績金額"
		xSql = xSql & ",SUM(実績金額)-SUM(予算金額) 売上差異"
		xSql = xSql & ",SUM(前年実績金額) 前年実績金額"
		xSql = xSql & ",SUM(実績金額)-SUM(前年実績金額) 前年実績差異"
		xSql = xSql & ",SUM(予算社員労働時間) 予算社員労働時間"
		xSql = xSql & ",SUM(予算PA労働時間) 予算PA労働時間"
		xSql = xSql & ",SUM(予算労働時間日計) 予算労働時間日計"
		xSql = xSql & ",SUM(実績社員労働時間) 実績社員労働時間"
		xSql = xSql & ",SUM(実績PA労働時間) 実績PA労働時間"
		xSql = xSql & ",SUM(実績労働時間日計) 実績労働時間日計"
		xSql = xSql & ",SUM(仕入金額) 仕入金額"
		xSql = xSql & ",SUM(予算客数) 予算客数"
		xSql = xSql & ",SUM(実績客数) 実績客数"
		xSql = xSql & ",SUM(実績客数)-SUM(予算客数) 差異客数"
		If apintPrintType = 2 Then
			xSql = xSql & ",週末棚卸金額 AS 棚卸金額"
			xSql = xSql & ",CASE WHEN (週末棚卸金額 IS NULL) OR (前週末棚卸.前週末棚卸金額 IS NULL)"
			xSql = xSql & " THEN NULL"
			xSql = xSql & " ELSE 前週末棚卸.前週末棚卸金額+SUM(仕入金額)-週末棚卸金額"
			xSql = xSql & " END AS 累計原価金額"
			xSql = xSql & ",CASE WHEN (週末棚卸金額 IS NULL) THEN 0 ELSE 1 END AS 棚卸日ﾁｪｯｸ"
			xSql = xSql & ",CASE WHEN (週末棚卸金額 IS NULL) OR (前週末棚卸.前週末棚卸金額 IS NULL) THEN 0 ELSE 1 END AS 棚卸週ﾁｪｯｸ"
			xSql = xSql & ",前月末棚卸日"
			xSql = xSql & ",前月末棚卸金額"
			xSql = xSql & ",前週末棚卸.前週末棚卸金額"
			Call csMonitorLog("crw.asp", "afInsertSumData3")
		End If
		xSql = xSql & ",対象日"
		xSql = xSql & ",開始日"
		xSql = xSql & ",終了日"
		xSql = xSql & ",0 AS 地区業態CD"	'地区業態CDは0で登録 Rev 12.1.23
		xSql = xSql & "   FROM SVA_店舗別日次予実表"
		xSql = xSql & "   LEFT JOIN ("
		xSql = xSql & "        SELECT 企業CD,店舗CD,週番号,MIN(売上日) 売上開始日"
		xSql = xSql & "          FROM SVA_店舗別日次予実表"
		xSql = xSql & "         WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "           AND 作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql & "           AND ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
		xSql = xSql & "         GROUP BY 企業CD,店舗CD,週番号"
		xSql = xSql & "             ) 売上開始日"
		xSql = xSql & "     ON SVA_店舗別日次予実表.企業CD = 売上開始日.企業CD"
		xSql = xSql & "    AND SVA_店舗別日次予実表.店舗CD = 売上開始日.店舗CD"
		xSql = xSql & "    AND SVA_店舗別日次予実表.週番号 = 売上開始日.週番号"
		If apintPrintType = 2 Then
			xSql = xSql & "   LEFT JOIN ("
			xSql = xSql & "        SELECT 企業CD,店舗CD,年月日,SUM(棚卸金額) AS 週末棚卸金額 FROM G_棚卸F GROUP BY 企業CD,店舗CD,年月日"
			xSql = xSql & "             ) 週末棚卸"
			xSql = xSql & "     ON 週末棚卸.企業CD = 売上開始日.企業CD"
			xSql = xSql & "    AND 週末棚卸.店舗CD = 売上開始日.店舗CD"
			xSql = xSql & "    AND 週末棚卸.年月日 = CONVERT(VARCHAR, DATEADD(dd, 6, 売上開始日.売上開始日), 111)"
			xSql = xSql & "   LEFT JOIN ("
			xSql = xSql & "        SELECT 企業CD,店舗CD,年月日,SUM(棚卸金額) AS 前週末棚卸金額 FROM G_棚卸F GROUP BY 企業CD,店舗CD,年月日"
			xSql = xSql & "             ) 前週末棚卸"
			xSql = xSql & "     ON 前週末棚卸.企業CD = 売上開始日.企業CD"
			xSql = xSql & "    AND 前週末棚卸.店舗CD = 売上開始日.店舗CD"
			xSql = xSql & "    AND 前週末棚卸.年月日 = CONVERT(VARCHAR, DATEADD(dd, -1, 売上開始日.売上開始日), 111)"
			Call csMonitorLog("crw.asp", "afInsertSumData4")
		End If
		xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "    AND 作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql & "    AND ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
		xSql = xSql & " GROUP BY"
		xSql = xSql & " SESSIONID"
		xSql = xSql & ",作成日時"
		xSql = xSql & ",ｻｰﾊﾞｰ名"
		xSql = xSql & ",SVA_店舗別日次予実表.企業CD"
		xSql = xSql & ",SVA_店舗別日次予実表.店舗CD"
		xSql = xSql & ",SVA_店舗別日次予実表.店舗名称"
		xSql = xSql & ",SVA_店舗別日次予実表.企業CDL"
		xSql = xSql & ",SVA_店舗別日次予実表.企業名称L"
		xSql = xSql & ",SVA_店舗別日次予実表.企業名称R"
		xSql = xSql & ",SVA_店舗別日次予実表.週番号"
		xSql = xSql & ",売上開始日"
		If apintPrintType = 2 Then
			xSql = xSql & ",週末棚卸金額"
			xSql = xSql & ",前週末棚卸.前週末棚卸金額"
			xSql = xSql & ",前月末棚卸日"
			xSql = xSql & ",前月末棚卸金額"
			Call csMonitorLog("crw.asp", "afInsertSumData5")
		End If
		xSql = xSql & ",対象日"
		xSql = xSql & ",開始日"
		xSql = xSql & ",終了日"
		Call asOutputDebugModeSqlLogTxt("afInsertSumData(crw.asp)-a1", xSql)
		Call csSQLMonitorLog("crw.asp", "afInsertSumData1", xSql, Nothing)
		'SQL実行
		objConn.EXECUTE xSql
		If err <> 0 Then
			'エラー
		    apintErrCd = 99
			Call csOutputLogTxt(err.number, "afInsertSumData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		End If
		
		'月計データを登録
		xSql = "INSERT INTO SVA_店舗別日次予実表"
		xSql = xSql & "(SESSIONID"
		xSql = xSql & ",作成日時"
		xSql = xSql & ",ｻｰﾊﾞｰ名"
		xSql = xSql & ",企業CD"
		xSql = xSql & ",店舗CD"
		xSql = xSql & ",SVA_店舗別日次予実表.店舗名称"
		xSql = xSql & ",SVA_店舗別日次予実表.企業CDL"
		xSql = xSql & ",SVA_店舗別日次予実表.企業名称L"
		xSql = xSql & ",SVA_店舗別日次予実表.企業名称R"
		xSql = xSql & ",週計ﾌﾗｸﾞ"
		xSql = xSql & ",月計ﾌﾗｸﾞ"
		xSql = xSql & ",売上日"
		xSql = xSql & ",表示日付"
		xSql = xSql & ",予算金額"
		xSql = xSql & ",実績金額"
		xSql = xSql & ",売上差異"
		xSql = xSql & ",前年実績金額"
		xSql = xSql & ",前年実績差異"
		xSql = xSql & ",予算社員労働時間"
		xSql = xSql & ",予算PA労働時間"
		xSql = xSql & ",予算労働時間日計"
		xSql = xSql & ",実績社員労働時間"
		xSql = xSql & ",実績PA労働時間"
		xSql = xSql & ",実績労働時間日計"
		xSql = xSql & ",仕入金額"
		xSql = xSql & ",予算客数"
		xSql = xSql & ",実績客数"
		xSql = xSql & ",差異客数"
		If apintPrintType = 2 Then
			xSql = xSql & ",棚卸金額"
			xSql = xSql & ",累計原価金額"
			xSql = xSql & ",棚卸日ﾁｪｯｸ"
			xSql = xSql & ",前月末棚卸日"
			xSql = xSql & ",前月末棚卸金額"
			Call csMonitorLog("crw.asp", "afInsertSumData6")
		End If
		xSql = xSql & ",対象日"
		xSql = xSql & ",開始日"
		xSql = xSql & ",終了日"
		xSql = xSql & ",地区業態CD"
		xSql = xSql & ")"
		xSql = xSql & " "
		xSql = xSql & "SELECT"
		xSql = xSql & " SVA_店舗別日次予実表.SESSIONID"
		xSql = xSql & ",SVA_店舗別日次予実表.作成日時"
		xSql = xSql & ",SVA_店舗別日次予実表.ｻｰﾊﾞｰ名"
		xSql = xSql & ",SVA_店舗別日次予実表.企業CD"
		xSql = xSql & ",SVA_店舗別日次予実表.店舗CD"
		xSql = xSql & ",SVA_店舗別日次予実表.店舗名称"
		xSql = xSql & ",SVA_店舗別日次予実表.企業CDL"
		xSql = xSql & ",SVA_店舗別日次予実表.企業名称L"
		xSql = xSql & ",SVA_店舗別日次予実表.企業名称R"
		xSql = xSql & ",0 週計ﾌﾗｸﾞ"
		xSql = xSql & ",1 月計ﾌﾗｸﾞ"
		xSql = xSql & ",'9999/99/99'"
		If apintKikanShiteiKbn = P_CON_KIKANSHITEI_GATSUDO Then
		    xSql = xSql & ",'月計'"
		    Call csMonitorLog("crw.asp", "afInsertSumData7")
		Else
		    xSql = xSql & ",'合計'"
		    Call csMonitorLog("crw.asp", "afInsertSumData8")
		End If
		xSql = xSql & ",SUM(予算金額) 予算金額"
		xSql = xSql & ",SUM(実績金額) 実績金額"
		xSql = xSql & ",SUM(実績金額)-SUM(予算金額) 売上差異"
		xSql = xSql & ",SUM(前年実績金額) 前年実績金額"
		xSql = xSql & ",SUM(実績金額)-SUM(前年実績金額) 前年実績差異"
		xSql = xSql & ",SUM(予算社員労働時間) 予算社員労働時間"
		xSql = xSql & ",SUM(予算PA労働時間) 予算PA労働時間"
		xSql = xSql & ",(SUM(予算社員労働時間) + SUM(予算PA労働時間)) 予算労働時間日計"
		xSql = xSql & ",SUM(実績社員労働時間) 実績社員労働時間"
		xSql = xSql & ",SUM(実績PA労働時間) 実績PA労働時間"
		xSql = xSql & ",(SUM(実績社員労働時間) + SUM(実績PA労働時間)) 実績労働時間日計"
		xSql = xSql & ",SUM(仕入金額) 仕入金額"
		xSql = xSql & ",SUM(予算客数) 予算客数"
		xSql = xSql & ",SUM(実績客数) 実績客数"
		xSql = xSql & ",SUM(実績客数)-SUM(予算客数) 差異客数"
		If apintPrintType = 2 Then
			xSql = xSql & ",月末棚卸金額 AS 棚卸金額"
			xSql = xSql & ",CASE WHEN (月末棚卸金額 IS NULL) OR (前月末棚卸金額 IS NULL)"
			xSql = xSql & " THEN NULL"
			xSql = xSql & " ELSE 前月末棚卸金額+SUM(仕入金額)-月末棚卸金額"
			xSql = xSql & " END AS 累計原価金額"
			xSql = xSql & ",CASE WHEN (月末棚卸金額 IS NULL) THEN 0 ELSE 1 END AS 棚卸日ﾁｪｯｸ"
			xSql = xSql & ",SVA_店舗別日次予実表.前月末棚卸日"
			xSql = xSql & ",SVA_店舗別日次予実表.前月末棚卸金額"
			Call csMonitorLog("crw.asp", "afInsertSumData9")
		End If
		xSql = xSql & ",SVA_店舗別日次予実表.対象日"
		xSql = xSql & ",SVA_店舗別日次予実表.開始日"
		xSql = xSql & ",SVA_店舗別日次予実表.終了日"
		xSql = xSql & ",0 AS 地区業態CD"	'地区業態CDは0で登録 Rev 12.1.23
		xSql = xSql & " FROM SVA_店舗別日次予実表"
		If apintPrintType = 2 Then
			xSql = xSql & " LEFT JOIN"
			xSql = xSql & "(SELECT 企業CD,店舗CD,棚卸金額 AS 月末棚卸金額"
			xSql = xSql & " FROM SVA_店舗別日次予実表 AS 月末棚卸"
			xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
			xSql = xSql & " AND 作成日時 = '" & apstrCreateDate & "'"
			xSql = xSql & " AND ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
			xSql = xSql & " AND 売上日 >= 開始日"
			xSql = xSql & " AND 売上日 <= 終了日"
			xSql = xSql & " AND 週計ﾌﾗｸﾞ = 0"
			xSql = xSql & " AND 月計ﾌﾗｸﾞ = 0"
			xSql = xSql & " AND 地区業態CD = 0"
			xSql = xSql & " AND 棚卸金額 IS NOT NULL"
			xSql = xSql & " AND NOT EXISTS"
			xSql = xSql & "(SELECT * FROM SVA_店舗別日次予実表 AS CHECKTBL"
			xSql = xSql & " WHERE CHECKTBL.SESSIONID = '" & apstrSessionID & "'"
			xSql = xSql & " AND CHECKTBL.作成日時 = '" & apstrCreateDate & "'"
			xSql = xSql & " AND CHECKTBL.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
			xSql = xSql & " AND CHECKTBL.企業CD = 月末棚卸.企業CD"
			xSql = xSql & " AND CHECKTBL.店舗CD = 月末棚卸.店舗CD"
			xSql = xSql & " AND CHECKTBL.売上日 > 月末棚卸.売上日"
			xSql = xSql & " AND CHECKTBL.売上日 >= 開始日"
			xSql = xSql & " AND CHECKTBL.売上日 <= 終了日"
			xSql = xSql & " AND CHECKTBL.週計ﾌﾗｸﾞ = 0"
			xSql = xSql & " AND CHECKTBL.月計ﾌﾗｸﾞ = 0"
			xSql = xSql & " AND CHECKTBL.地区業態CD = 0"
			xSql = xSql & " AND CHECKTBL.棚卸金額 IS NOT NULL"
			xSql = xSql & ")"
			xSql = xSql & ") AS 月末棚卸"
			xSql = xSql & "  ON 月末棚卸.企業CD = SVA_店舗別日次予実表.企業CD"
			xSql = xSql & " AND 月末棚卸.店舗CD = SVA_店舗別日次予実表.店舗CD"
			Call csMonitorLog("crw.asp", "afInsertSumData10")
		End If
		xSql = xSql & " WHERE SVA_店舗別日次予実表.SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND SVA_店舗別日次予実表.作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql & "   AND SVA_店舗別日次予実表.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
		xSql = xSql & "   AND SVA_店舗別日次予実表.週計ﾌﾗｸﾞ = 0"
		xSql = xSql & "   AND SVA_店舗別日次予実表.月計ﾌﾗｸﾞ = 0"
		xSql = xSql & "   AND SVA_店舗別日次予実表.売上日 >= SVA_店舗別日次予実表.開始日"
		xSql = xSql & "   AND SVA_店舗別日次予実表.売上日 <= SVA_店舗別日次予実表.終了日"
		xSql = xSql & " GROUP BY"
		xSql = xSql & " SVA_店舗別日次予実表.SESSIONID"
		xSql = xSql & ",SVA_店舗別日次予実表.作成日時"
		xSql = xSql & ",SVA_店舗別日次予実表.ｻｰﾊﾞｰ名"
		xSql = xSql & ",SVA_店舗別日次予実表.企業CD"
		xSql = xSql & ",SVA_店舗別日次予実表.店舗CD"
		xSql = xSql & ",SVA_店舗別日次予実表.店舗名称"
		xSql = xSql & ",SVA_店舗別日次予実表.企業CDL"
		xSql = xSql & ",SVA_店舗別日次予実表.企業名称L"
		xSql = xSql & ",SVA_店舗別日次予実表.企業名称R"
		If apintPrintType = 2 Then
			xSql = xSql & ",月末棚卸金額"
			xSql = xSql & ",SVA_店舗別日次予実表.前月末棚卸日"
			xSql = xSql & ",SVA_店舗別日次予実表.前月末棚卸金額"
			Call csMonitorLog("crw.asp", "afInsertSumData11")
		End If
		xSql = xSql & ",SVA_店舗別日次予実表.対象日"
		xSql = xSql & ",SVA_店舗別日次予実表.開始日"
		xSql = xSql & ",SVA_店舗別日次予実表.終了日"
		Call asOutputDebugModeSqlLogTxt("afInsertSumData(crw.asp)-a3", xSql)
		Call csSQLMonitorLog("crw.asp", "afInsertSumData2", xSql, Nothing)
		'SQL実行
		objConn.EXECUTE xSql
		If err <> 0 Then
			'エラー
		    apintErrCd = 99
			Call csOutputLogTxt(err.number, "afInsertSumData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		End If
		
		
		'累計データ(日分)を登録
		xSql = "UPDATE SVA_店舗別日次予実表 SET  "
		xSql = xSql & "  予算累計金額 = 計.予算累計金額"
		xSql = xSql & " ,実績累計金額 = 計.実績累計金額"
		xSql = xSql & " ,前年実績累計金額 = 計.前年実績累計金額"
		xSql = xSql & " ,予算労働時間累計 = 計.予算労働時間累計"
		xSql = xSql & " ,実績労働時間累計 = 計.実績労働時間累計"
		xSql = xSql & "  FROM SVA_店舗別日次予実表"
		xSql = xSql & "  LEFT JOIN ("
		xSql = xSql & "       SELECT SVA_店舗別日次予実表.企業CD,SVA_店舗別日次予実表.店舗CD,SVA_店舗別日次予実表.売上日"
		xSql = xSql & "             ,SUM(WK.予算金額) 予算累計金額"
		xSql = xSql & "             ,SUM(WK.実績金額) 実績累計金額"
		xSql = xSql & "             ,SUM(WK.前年実績金額) 前年実績累計金額"
		xSql = xSql & "             ,SUM(WK.予算労働時間日計) 予算労働時間累計"
		xSql = xSql & "             ,SUM(WK.実績労働時間日計) 実績労働時間累計"
		xSql = xSql & "             ,SUM(WK.予算人時売上高日計) 予算人時売上高累計"
		xSql = xSql & "             ,SUM(WK.実績人時売上高日計) 実績人時売上高累計"
		xSql = xSql & "         FROM ("
		xSql = xSql & "               SELECT * FROM SVA_店舗別日次予実表"
		xSql = xSql & "                WHERE SVA_店舗別日次予実表.売上日 >= SVA_店舗別日次予実表.開始日"
		xSql = xSql & "                  AND SVA_店舗別日次予実表.売上日 <= SVA_店舗別日次予実表.終了日"
		xSql = xSql & "              ) SVA_店舗別日次予実表"
		xSql = xSql & "        INNER JOIN ("
		xSql = xSql & "              SELECT * FROM SVA_店舗別日次予実表"
		xSql = xSql & "               WHERE SVA_店舗別日次予実表.売上日 >= SVA_店舗別日次予実表.開始日"
		xSql = xSql & "                 AND SVA_店舗別日次予実表.売上日 <= SVA_店舗別日次予実表.終了日"
		xSql = xSql & "                   ) WK"
		xSql = xSql & "           ON SVA_店舗別日次予実表.企業CD = WK.企業CD"
		xSql = xSql & "          AND SVA_店舗別日次予実表.店舗CD = WK.店舗CD"
		xSql = xSql & "          AND SVA_店舗別日次予実表.売上日 >= WK.売上日"
		xSql = xSql & "          AND SVA_店舗別日次予実表.SESSIONID = WK.SESSIONID"
		xSql = xSql & "          AND SVA_店舗別日次予実表.作成日時 = WK.作成日時"
		xSql = xSql & "          AND SVA_店舗別日次予実表.ｻｰﾊﾞｰ名 = WK.ｻｰﾊﾞｰ名"
		xSql = xSql & "          AND SVA_店舗別日次予実表.週計ﾌﾗｸﾞ=WK.週計ﾌﾗｸﾞ"
		xSql = xSql & "          AND SVA_店舗別日次予実表.月計ﾌﾗｸﾞ=WK.月計ﾌﾗｸﾞ"
		xSql = xSql & "        WHERE SVA_店舗別日次予実表.SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "          AND SVA_店舗別日次予実表.作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql & "          AND SVA_店舗別日次予実表.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
		xSql = xSql & "          AND SVA_店舗別日次予実表.週計ﾌﾗｸﾞ = 0"
		xSql = xSql & "          AND SVA_店舗別日次予実表.月計ﾌﾗｸﾞ = 0"
		xSql = xSql & "        GROUP BY SVA_店舗別日次予実表.企業CD"
		xSql = xSql & "                ,SVA_店舗別日次予実表.店舗CD"
		xSql = xSql & "                ,SVA_店舗別日次予実表.売上日"
		xSql = xSql & "            ) 計 "
		xSql = xSql & "    ON SVA_店舗別日次予実表.企業CD = 計.企業CD"
		xSql = xSql & "   AND SVA_店舗別日次予実表.店舗CD = 計.店舗CD"
		xSql = xSql & "   AND SVA_店舗別日次予実表.売上日 = 計.売上日"
		xSql = xSql & "   AND SVA_店舗別日次予実表.週計ﾌﾗｸﾞ = 0"
		xSql = xSql & "   AND SVA_店舗別日次予実表.月計ﾌﾗｸﾞ = 0"
		xSql = xSql & " WHERE SVA_店舗別日次予実表.SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND SVA_店舗別日次予実表.作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql & "   AND SVA_店舗別日次予実表.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
		xSql = xSql & "   AND SVA_店舗別日次予実表.売上日 >= SVA_店舗別日次予実表.開始日"
		xSql = xSql & "   AND SVA_店舗別日次予実表.売上日 <= SVA_店舗別日次予実表.終了日"
		Call asOutputDebugModeSqlLogTxt("afInsertSumData(crw.asp)-a4", xSql)
		Call csSQLMonitorLog("crw.asp", "afInsertSumData3", xSql, Nothing)
		'SQL実行
		objConn.EXECUTE xSql
		If err <> 0 Then
			'エラー
		    apintErrCd = 99
			Call csOutputLogTxt(err.number, "afInsertSumData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		End If
		
		
		'比率データを登録
		xSql = "UPDATE SVA_店舗別日次予実表 SET "
		xSql = xSql & " 売上予算比 = (CASE WHEN 予算金額 = 0 THEN 0 ELSE ROUND((実績金額 / 予算金額) * 100,1) END)"
		xSql = xSql & ",売上前年比 = (CASE WHEN 前年実績金額 = 0 THEN 0 ELSE ROUND((実績金額 / 前年実績金額) * 100,1) END)"
		xSql = xSql & ",時間差異 = 実績労働時間日計 - 予算労働時間日計"
		xSql = xSql & ",予算人時売上高日計 = (CASE WHEN ROUND(予算労働時間日計,1) = 0 THEN 0 ELSE ROUND(予算金額 / ROUND(予算労働時間日計,1),0) END)"
		xSql = xSql & ",予算人時売上高累計 = (CASE WHEN ROUND(予算労働時間累計,1) = 0 THEN 0 ELSE ROUND(予算累計金額 / ROUND(予算労働時間累計,1),0) END)"
		xSql = xSql & ",実績人時売上高日計 = (CASE WHEN ROUND(実績労働時間日計,1) = 0 THEN 0 ELSE ROUND(実績金額 / ROUND(実績労働時間日計,1),0) END)"
		xSql = xSql & ",実績人時売上高累計 = (CASE WHEN ROUND(実績労働時間累計,1) = 0 THEN 0 ELSE ROUND(実績累計金額 / ROUND(実績労働時間累計,1),0) END)"
		xSql = xSql & ",人時差異 = "
		xSql = xSql & "(CASE WHEN ROUND(実績労働時間日計,1) = 0"
		xSql = xSql & " THEN 0"
		xSql = xSql & " ELSE ROUND(実績金額 / ROUND(実績労働時間日計,1),0) END) - (CASE WHEN ROUND(予算労働時間日計,1) = 0 THEN 0 ELSE ROUND(予算金額 / ROUND(予算労働時間日計,1),0)"
		xSql = xSql & " END)"
		xSql = xSql & ",仕入率 = (CASE WHEN 実績金額 = 0 THEN 0 ELSE ROUND((仕入金額 / 実績金額) * 100,1) END)"
		xSql = xSql & ",予算客単価 = (CASE WHEN 予算客数 = 0 THEN 0 ELSE ROUND(予算金額 / 予算客数,0) END)"
		xSql = xSql & ",実績客単価 = (CASE WHEN 実績客数 = 0 THEN 0 ELSE ROUND(実績金額 / 実績客数,0) END)"
		xSql = xSql & ",差異客単価 = (CASE WHEN 実績客数 = 0 THEN 0 ELSE ROUND(実績金額 / 実績客数,0) END) - (CASE WHEN 予算客数 = 0 THEN 0 ELSE ROUND(予算金額 / 予算客数,0) END)"
		If apintPrintType = 2 Then
			xSql = xSql & ",累計原価率 ="
			xSql = xSql & " CASE WHEN 週計ﾌﾗｸﾞ = 1 OR 月計ﾌﾗｸﾞ = 1"
			xSql = xSql & " THEN (CASE WHEN 累計原価金額 IS NULL THEN NULL ELSE (CASE WHEN 実績金額 = 0 THEN 0 ELSE ROUND((累計原価金額 / 実績金額) * 100,1) END) END)"
			xSql = xSql & " ELSE (CASE WHEN 累計原価金額 IS NULL THEN NULL ELSE (CASE WHEN 実績累計金額 = 0 THEN 0 ELSE ROUND((累計原価金額 / 実績累計金額) * 100,1) END) END)"
			xSql = xSql & " END"
			Call csMonitorLog("crw.asp", "afInsertSumData12")
		End If
		xSql = xSql & " WHERE SVA_店舗別日次予実表.SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND SVA_店舗別日次予実表.作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql & "   AND SVA_店舗別日次予実表.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
		Call asOutputDebugModeSqlLogTxt("afInsertSumData(crw.asp)-a5", xSql)
		Call csSQLMonitorLog("crw.asp", "afInsertSumData4", xSql, Nothing)
		'SQL実行
		objConn.EXECUTE xSql
		If err <> 0 Then
			'エラー
		    apintErrCd = 99
			Call csOutputLogTxt(err.number, "afInsertSumData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		End If
		
		
		If apblnSummationFlg = True And apblnFlgOutputSum = True then
		'総合計出力可能で、出力区分が「総合計」or「店舗明細+総合計」を選択した場合
		    Call csMonitorLog("crw.asp", "afInsertSumData13")
			
			'総合計データを登録
			xSql = "INSERT INTO SVA_店舗別日次予実表 "
			xSql = xSql & "(SESSIONID"
			xSql = xSql & ",作成日時"
			xSql = xSql & ",ｻｰﾊﾞｰ名"
			xSql = xSql & ",企業CD"
			xSql = xSql & ",企業CDL"
			xSql = xSql & ",企業名称L"
			xSql = xSql & ",店舗CD"
			xSql = xSql & ",店舗名称"
			xSql = xSql & ",企業名称R"
			xSql = xSql & ",週計ﾌﾗｸﾞ"
			xSql = xSql & ",月計ﾌﾗｸﾞ"
			xSql = xSql & ",売上日"
			xSql = xSql & ",表示日付"
			xSql = xSql & ",週CD"
			xSql = xSql & ",週番号"
			xSql = xSql & ",曜日"
			xSql = xSql & ",天候"
			xSql = xSql & ",予算金額"
			xSql = xSql & ",予算累計金額"
			xSql = xSql & ",実績金額"
			xSql = xSql & ",実績累計金額"
			xSql = xSql & ",売上差異"
			xSql = xSql & ",前年売上日"
			xSql = xSql & ",前年実績金額"
			xSql = xSql & ",前年実績累計金額"
			xSql = xSql & ",前年実績差異"
			xSql = xSql & ",売上予算比"
			xSql = xSql & ",売上前年比"
			xSql = xSql & ",予算社員労働時間"
			xSql = xSql & ",予算PA労働時間"
			xSql = xSql & ",予算労働時間日計"
			xSql = xSql & ",予算労働時間累計"
			xSql = xSql & ",実績社員労働時間"
			xSql = xSql & ",実績PA労働時間"
			xSql = xSql & ",実績労働時間日計"
			xSql = xSql & ",実績労働時間累計"
			xSql = xSql & ",時間差異"
			xSql = xSql & ",予算人時売上高日計"
			xSql = xSql & ",予算人時売上高累計"
			xSql = xSql & ",実績人時売上高日計"
			xSql = xSql & ",実績人時売上高累計"
			xSql = xSql & ",人時差異"
			xSql = xSql & ",仕入金額"
			xSql = xSql & ",仕入率"
			xSql = xSql & ",予算客数"
			xSql = xSql & ",予算客単価"
			xSql = xSql & ",実績客数"
			xSql = xSql & ",実績客単価"
			xSql = xSql & ",差異客数"
			xSql = xSql & ",差異客単価"
			If apintPrintType = 2 Then
				xSql = xSql & ",棚卸金額"
				xSql = xSql & ",累計原価金額"
				xSql = xSql & ",累計原価率"
				xSql = xSql & ",棚卸日ﾁｪｯｸ"
				xSql = xSql & ",棚卸週ﾁｪｯｸ"
				xSql = xSql & ",前月末棚卸日"
				xSql = xSql & ",前月末棚卸金額"
				xSql = xSql & ",前週末棚卸金額"
				Call csMonitorLog("crw.asp", "afInsertSumData14")
			End If
			xSql = xSql & ",対象日"
			xSql = xSql & ",開始日"
			xSql = xSql & ",終了日 "
			xSql = xSql & ",地区業態CD "
			xSql = xSql & ",明細罫線ﾌﾗｸﾞ "
			xSql = xSql & ")"
			xSql = xSql & " "
			xSql = xSql & "SELECT"
			xSql = xSql & " '" & apstrSessionID & "'"
			xSql = xSql & ",'" & apstrCreateDate & "'"
			xSql = xSql & ",'" & apstrServerName & "'"
			xSql = xSql & ",99999999 AS 企業CD"
			xSql = xSql & ",企業CDL"
			xSql = xSql & ",企業名称L"
			xSql = xSql & ",99999 AS 店舗CD"
			xSql = xSql & ",'総 合 計' AS 店舗名称"
			xSql = xSql & ",'' AS 企業名称R"
			xSql = xSql & ",週計ﾌﾗｸﾞ"
			xSql = xSql & ",月計ﾌﾗｸﾞ"
			xSql = xSql & ",SVA_店舗別日次予実表.売上日"
			xSql = xSql & ",表示日付"
			xSql = xSql & ",0 AS 週CD"
			xSql = xSql & ",週番号"
			xSql = xSql & ",曜日"
			xSql = xSql & ",'0' AS 天候"
			xSql = xSql & ",SUM(予算金額) AS 予算金額"
			xSql = xSql & ",SUM(予算累計金額) AS 予算累計金額"
			xSql = xSql & ",SUM(実績金額) AS 実績金額"
			xSql = xSql & ",SUM(実績累計金額) AS 実績累計金額"
			xSql = xSql & ",SUM(実績金額)-SUM(予算金額) AS 売上差異"
			xSql = xSql & ",前年売上日"
			xSql = xSql & ",SUM(前年実績金額) AS 前年実績金額"
			xSql = xSql & ",SUM(前年実績累計金額) AS 前年実績累計金額"
			xSql = xSql & ",SUM(実績金額)-SUM(前年実績金額) AS 前年実績差異"
			xSql = xSql & ",(CASE WHEN SUM(予算金額) = 0 THEN 0 ELSE ROUND((SUM(実績金額) / SUM(予算金額)) * 100,1) END) AS 売上予算比"
			xSql = xSql & ",(CASE WHEN SUM(前年実績金額) = 0 THEN 0 ELSE ROUND((SUM(実績金額) / SUM(前年実績金額)) * 100,1) END) AS 売上前年比"
			xSql = xSql & ",SUM(予算社員労働時間) AS 予算社員労働時間"
			xSql = xSql & ",SUM(予算PA労働時間) AS 予算PA労働時間"
			xSql = xSql & ",SUM(予算労働時間日計) AS 予算労働時間日計"
			xSql = xSql & ",SUM(予算労働時間累計) AS 予算労働時間累計"
			xSql = xSql & ",SUM(実績社員労働時間) AS 実績社員労働時間"
			xSql = xSql & ",SUM(実績PA労働時間) AS 実績PA労働時間"
			xSql = xSql & ",SUM(実績労働時間日計) AS 実績労働時間日計"
			xSql = xSql & ",SUM(実績労働時間累計) AS 実績労働時間累計"
			xSql = xSql & ",(SUM(実績労働時間日計) - SUM(予算労働時間日計)) AS 時間差異"
			xSql = xSql & ",(CASE WHEN SUM(予算労働時間日計) = 0 THEN 0 ELSE SUM(予算金額) / SUM(予算労働時間日計) END) AS 予算人時売上高日計"
			xSql = xSql & ",(CASE WHEN SUM(予算労働時間累計) = 0 THEN 0 ELSE SUM(予算累計金額) / SUM(予算労働時間累計) END) AS 予算人時売上高累計"
			xSql = xSql & ",(CASE WHEN SUM(実績労働時間日計) = 0 THEN 0 ELSE SUM(実績金額) / SUM(実績労働時間日計) END) AS 実績人時売上高日計"
			xSql = xSql & ",(CASE WHEN SUM(実績労働時間累計) = 0 THEN 0 ELSE SUM(実績累計金額) / SUM(実績労働時間累計) END) AS 実績人時売上高累計"
			xSql = xSql & ",(CASE WHEN SUM(実績労働時間日計) = 0 THEN 0 ELSE SUM(実績金額) / SUM(実績労働時間日計) END)"
			xSql = xSql & " - (CASE WHEN SUM(予算労働時間日計) = 0 THEN 0 ELSE SUM(予算金額) / SUM(予算労働時間日計) END)"
			xSql = xSql & " AS 人時差異"
			xSql = xSql & ",SUM(仕入金額) AS 仕入金額"
			xSql = xSql & ",(CASE WHEN SUM(実績金額) = 0 THEN 0 ELSE ROUND(SUM(仕入金額) / SUM(実績金額) * 100,1) END) 仕入率"
			xSql = xSql & ",SUM(予算客数) AS 予算客数"
			xSql = xSql & ",(CASE WHEN SUM(予算客数) = 0 THEN 0 ELSE ROUND(SUM(予算金額) / SUM(予算客数),0) END) AS 予算客単価"
			xSql = xSql & ",SUM(実績客数) AS 実績客数"
			xSql = xSql & ",(CASE WHEN SUM(実績客数) = 0 THEN 0 ELSE ROUND(SUM(実績金額) / SUM(実績客数),0) END) AS 実績客単価"
			xSql = xSql & ",SUM(実績客数)-SUM(予算客数) AS 差異客数"
			xSql = xSql & ",(CASE WHEN SUM(実績客数) = 0 THEN 0 ELSE ROUND(SUM(実績金額) / SUM(実績客数),0) END)"
			xSql = xSql & " - (CASE WHEN SUM(予算客数) = 0 THEN 0 ELSE ROUND(SUM(予算金額) / SUM(予算客数),0) END) AS 差異客単価"
			If apintPrintType = 2 Then
				'棚卸金額…棚卸金額の有効な店舗がなければNULL
				xSql = xSql & ",CASE WHEN MAX(棚卸日ﾁｪｯｸ) = 0 THEN NULL ELSE SUM(ISNULL(棚卸金額, 0)) END AS 棚卸金額"
				'累計原価金額…棚卸金額の有効な店舗がなければNULL
				xSql = xSql & ",(CASE"
				xSql = xSql & " WHEN 月計ﾌﾗｸﾞ = 0 AND 週計ﾌﾗｸﾞ = 0"		'日
				xSql = xSql & " THEN (CASE WHEN (MAX(棚卸日ﾁｪｯｸ) = 0 OR SUM(前月末棚卸金額) IS NULL) THEN NULL ELSE SUM(ISNULL(累計原価金額, 0)) END)"
				xSql = xSql & " WHEN 月計ﾌﾗｸﾞ = 1 AND 週計ﾌﾗｸﾞ = 0"		'月計
				xSql = xSql & " THEN (CASE WHEN (MAX(棚卸日ﾁｪｯｸ) = 0 OR SUM(前月末棚卸金額) IS NULL) THEN NULL ELSE SUM(ISNULL(累計原価金額, 0)) END)"
				xSql = xSql & " WHEN 月計ﾌﾗｸﾞ = 0 AND 週計ﾌﾗｸﾞ = 1"		'週計
				xSql = xSql & " THEN (CASE WHEN (MAX(棚卸週ﾁｪｯｸ) = 0 OR SUM(前週末棚卸金額) IS NULL) THEN NULL ELSE SUM(ISNULL(累計原価金額, 0)) END)"
				xSql = xSql & " ELSE NULL"
				xSql = xSql & " END) AS 累計原価金額"
				'累計原価率…棚卸金額の有効な店舗がなければNULL
				xSql = xSql & ",(CASE"
				xSql = xSql & " WHEN 月計ﾌﾗｸﾞ = 0 AND 週計ﾌﾗｸﾞ = 0"		'日
				xSql = xSql & " THEN "
				xSql = xSql & "(CASE WHEN (MAX(棚卸日ﾁｪｯｸ) = 0 OR SUM(前月末棚卸金額) IS NULL)"
				xSql = xSql & " THEN NULL"
				xSql = xSql & " ELSE (CASE WHEN SUM(実績累計金額) = 0 THEN 0 ELSE ROUND((SUM(ISNULL(累計原価金額, 0)) / SUM(実績累計金額)) * 100,1) END)"
				xSql = xSql & " END)"
				xSql = xSql & " WHEN 月計ﾌﾗｸﾞ = 1 AND 週計ﾌﾗｸﾞ = 0"		'月計
				xSql = xSql & " THEN "
				xSql = xSql & "(CASE WHEN (MAX(棚卸日ﾁｪｯｸ) = 0 OR SUM(前月末棚卸金額) IS NULL)"
				xSql = xSql & " THEN NULL"
				xSql = xSql & " ELSE (CASE WHEN SUM(実績金額) = 0 THEN 0 ELSE ROUND((SUM(ISNULL(累計原価金額, 0)) / SUM(実績金額)) * 100,1) END)"
				xSql = xSql & " END)"
				xSql = xSql & " WHEN 月計ﾌﾗｸﾞ = 0 AND 週計ﾌﾗｸﾞ = 1"		'週計
				xSql = xSql & " THEN "
				xSql = xSql & "(CASE WHEN (MAX(棚卸週ﾁｪｯｸ) = 0 OR SUM(前週末棚卸金額) IS NULL)"
				xSql = xSql & " THEN NULL"
				xSql = xSql & " ELSE (CASE WHEN SUM(実績金額) = 0 THEN 0 ELSE ROUND((SUM(ISNULL(累計原価金額, 0)) / SUM(実績金額)) * 100,1) END)"
				xSql = xSql & " END)"
				xSql = xSql & " ELSE NULL"
				xSql = xSql & " END) AS 累計原価率"
				'棚卸日ﾁｪｯｸ…棚卸金額の無効な店舗が含まれるなら0、全店舗有効なら1
				xSql = xSql & ",CASE WHEN MIN(棚卸日ﾁｪｯｸ) = 0 THEN 0 ELSE 1 END AS 棚卸日ﾁｪｯｸ"
				'棚卸週ﾁｪｯｸ…前週棚卸金額or当週棚卸金額の無効な店舗が含まれるなら0、全店舗有効なら1
				xSql = xSql & ",CASE WHEN MIN(棚卸週ﾁｪｯｸ) = 0 THEN 0 ELSE 1 END AS 棚卸週ﾁｪｯｸ"
				'前月末棚卸日…全店舗で棚卸日統一ならその日、分かれていたらNULL
				xSql = xSql & ",CASE WHEN 前月末棚卸日数 = 1 THEN MAX(前月末棚卸日) ELSE NULL END AS 前月末棚卸日"
				'前月末棚卸金額…NULLが混在していたらNULL
				xSql = xSql & ",SUM(前月末棚卸金額) AS 前月末棚卸金額"
				'前週末棚卸金額…NULLが混在していたらNULL
				xSql = xSql & ",SUM(前週末棚卸金額) AS 前週末棚卸金額"
				Call csMonitorLog("crw.asp", "afInsertSumData15")
			End If
			xSql = xSql & ",対象日"
			xSql = xSql & ",開始日"
			xSql = xSql & ",終了日"
			xSql = xSql & ",0 AS 地区業態CD"	'地区業態CDは0で登録 Rev 12.1.23
			xSql = xSql & ",IsNull(WK_罫線判断用.明細罫線ﾌﾗｸﾞ, 0)"
			xSql = xSql & " FROM SVA_店舗別日次予実表"
			xSql = xSql & " LEFT JOIN ("
			xSql = xSql & "     SELECT 売上日,COUNT(前月末棚卸日) AS 前月末棚卸日数"
			xSql = xSql & "     FROM ("
			xSql = xSql & "         SELECT DISTINCT 売上日,前月末棚卸日"
			xSql = xSql & "         FROM SVA_店舗別日次予実表"
			xSql = xSql & "         WHERE SESSIONID = '" & apstrSessionID & "'"
			xSql = xSql & "         AND 作成日時 = '" & apstrCreateDate & "'"
			xSql = xSql & "         AND ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
			xSql = xSql & "         AND 店舗CD < 99999"
			xSql = xSql & "         AND ((売上日 >= 開始日 AND 売上日 <= 終了日) OR 週計ﾌﾗｸﾞ = 1 OR 月計ﾌﾗｸﾞ = 1)"
			xSql = xSql & "     ) AS TMP"
			xSql = xSql & "     GROUP BY 売上日"
			xSql = xSql & ") AS TMP"
			xSql = xSql & " ON TMP.売上日 = SVA_店舗別日次予実表.売上日"
			xSql = xSql & " LEFT JOIN ("
			xSql = xSql & "     SELECT"
			xSql = xSql & "         売上日"
			xSql = xSql & "        ,MAX(CASE WHEN 明細罫線ﾌﾗｸﾞ=1 THEN 1 ELSE 0 END) AS 明細罫線ﾌﾗｸﾞ"
			xSql = xSql & "     FROM SVA_店舗別日次予実表"
			xSql = xSql & "     WHERE SESSIONID = '" & apstrSessionID & "'"
			xSql = xSql & "     AND 作成日時 = '" & apstrCreateDate & "'"
			xSql = xSql & "     AND ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
			xSql = xSql & "     AND (売上日 >= 開始日 AND 売上日 <= 終了日)"
			xSql = xSql & "     GROUP BY"
			xSql = xSql & "         売上日"
			xSql = xSql & " ) AS WK_罫線判断用"
			xSql = xSql & " ON WK_罫線判断用.売上日 = SVA_店舗別日次予実表.売上日"
			xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
			xSql = xSql & " AND 作成日時 = '" & apstrCreateDate & "'"
			xSql = xSql & " AND ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
			xSql = xSql & " AND 店舗CD < 99999"
			xSql = xSql & " AND "
			xSql = xSql & "( ( SVA_店舗別日次予実表.売上日 >= SVA_店舗別日次予実表.開始日 AND SVA_店舗別日次予実表.売上日 <= SVA_店舗別日次予実表.終了日 )"
			xSql = xSql & " OR SVA_店舗別日次予実表.週計ﾌﾗｸﾞ = 1"
			xSql = xSql & " OR SVA_店舗別日次予実表.月計ﾌﾗｸﾞ = 1"
			xSql = xSql & ")"
			xSql = xSql & " GROUP BY"
			xSql = xSql & " 企業CDL"
			xSql = xSql & ",企業名称L "
			xSql = xSql & ",週計ﾌﾗｸﾞ"
			xSql = xSql & ",月計ﾌﾗｸﾞ"
			xSql = xSql & ",SVA_店舗別日次予実表.売上日"
			xSql = xSql & ",表示日付"
			xSql = xSql & ",週番号"
			xSql = xSql & ",曜日"
			xSql = xSql & ",前年売上日"
			If apintPrintType = 2 Then
				xSql = xSql & ",前月末棚卸日数"
				Call csMonitorLog("crw.asp", "afInsertSumData16")
			End If
			xSql = xSql & ",対象日"
			xSql = xSql & ",開始日"
			xSql = xSql & ",終了日"
			xSql = xSql & ",WK_罫線判断用.明細罫線ﾌﾗｸﾞ"
			Call asOutputDebugModeSqlLogTxt("afInsertSumData(crw.asp)-a6", xSql)
			Call csSQLMonitorLog("crw.asp", "afInsertSumData5", xSql, Nothing)
			'SQL実行
			objConn.EXECUTE xSql
			If err <> 0 Then
				'エラー
			    apintErrCd = 99
				Call csOutputLogTxt(err.number, "afInsertSumData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				Exit Function
			End If
			
		End If


		If Cstr(apintOutputRatioFlg) = "1" Then
			'昨日以前の累計で計算する
			xSql = " UPDATE SVA_店舗別日次予実表 SET"
			xSql = xSql & "   売上予算比 = (CASE WHEN TBL_昨日累計.予算金額 = 0 THEN 0 ELSE ROUND((TBL_昨日累計.実績金額 / TBL_昨日累計.予算金額) * 100,1) END)"
			xSql = xSql & " , 売上前年比 = (CASE WHEN TBL_昨日累計.前年実績金額 = 0 THEN 0 ELSE ROUND((TBL_昨日累計.実績金額 / TBL_昨日累計.前年実績金額) * 100,1) END)"
			xSql = xSql & "  FROM SVA_店舗別日次予実表"
			xSql = xSql & " INNER JOIN ("
			xSql = xSql & "       SELECT SESSIONID"
			xSql = xSql & "             ,作成日時"
			xSql = xSql & "             ,ｻｰﾊﾞｰ名"
			xSql = xSql & "             ,企業CD ,店舗CD"
			xSql = xSql & "             ,0 週計ﾌﾗｸﾞ ,1 月計ﾌﾗｸﾞ"
			xSql = xSql & "             ,'9999/99/99' AS 売上日"
			xSql = xSql & "             ,0 AS 週番号"
			xSql = xSql & "             ,SUM(予算金額) AS 予算金額"
			xSql = xSql & "             ,SUM(実績金額) AS 実績金額"
			xSql = xSql & "             ,SUM(前年実績金額) AS 前年実績金額"
			xSql = xSql & "         FROM SVA_店舗別日次予実表"
			xSql = xSql & "        WHERE SVA_店舗別日次予実表.SESSIONID = '" & apstrSessionID & "'"
			xSql = xSql & "          AND SVA_店舗別日次予実表.作成日時 = '" & apstrCreateDate & "'"
			xSql = xSql & "          AND SVA_店舗別日次予実表.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
			xSql = xSql & "          AND 週計ﾌﾗｸﾞ = 0"
			xSql = xSql & "          AND 月計ﾌﾗｸﾞ = 0"
			xSql = xSql & "          AND SVA_店舗別日次予実表.売上日 >= SVA_店舗別日次予実表.開始日"
			xSql = xSql & "          AND SVA_店舗別日次予実表.売上日 <= '" & DateAdd("d",-1,Left(cfSetDatetime(), 10)) & "'"
			xSql = xSql & "        GROUP BY SESSIONID ,作成日時, ｻｰﾊﾞｰ名 ,企業CD ,店舗CD ,週計ﾌﾗｸﾞ ,月計ﾌﾗｸﾞ"
			xSql = xSql & "        UNION"
			xSql = xSql & "       SELECT SESSIONID,作成日時,ｻｰﾊﾞｰ名"
			xSql = xSql & "             ,SVA_店舗別日次予実表.企業CD,SVA_店舗別日次予実表.店舗CD"
			xSql = xSql & "             ,1 週計ﾌﾗｸﾞ,0 月計ﾌﾗｸﾞ"
			xSql = xSql & "             ,売上開始日 AS 売上日"
			xSql = xSql & "             ,SVA_店舗別日次予実表.週番号"
			xSql = xSql & "             ,SUM(予算金額) AS 予算金額"
			xSql = xSql & "             ,SUM(実績金額) AS 実績金額"
			xSql = xSql & "             ,SUM(前年実績金額) AS 前年実績金額"
			xSql = xSql & "         FROM SVA_店舗別日次予実表 "
			xSql = xSql & "         LEFT JOIN ("
			xSql = xSql & "              SELECT 企業CD,店舗CD,週番号,MIN(売上日) 売上開始日"
			xSql = xSql & "                FROM SVA_店舗別日次予実表 "
			xSql = xSql & "               WHERE SESSIONID = '" & apstrSessionID & "'"	
			xSql = xSql & "                 AND 作成日時 = '" & apstrCreateDate & "'"
			xSql = xSql & "                 AND ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
			xSql = xSql & "               GROUP BY 企業CD,店舗CD,週番号"
			xSql = xSql & "                   ) 売上開始日"
			xSql = xSql & "           ON SVA_店舗別日次予実表.企業CD = 売上開始日.企業CD"
			xSql = xSql & "          AND SVA_店舗別日次予実表.店舗CD = 売上開始日.店舗CD"
			xSql = xSql & "          AND SVA_店舗別日次予実表.週番号 = 売上開始日.週番号"
			xSql = xSql & "        WHERE SESSIONID = '" & apstrSessionID & "'"
			xSql = xSql & "          AND 作成日時 = '" & apstrCreateDate & "'"
			xSql = xSql & "          AND ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
			xSql = xSql & "          AND 週計ﾌﾗｸﾞ = 0"
			xSql = xSql & "          AND 月計ﾌﾗｸﾞ = 0"
			xSql = xSql & "          AND SVA_店舗別日次予実表.売上日 <= '" & DateAdd("d",-1,Left(cfSetDatetime(), 10)) & "'"
			xSql = xSql & "        GROUP BY SESSIONID,作成日時,ｻｰﾊﾞｰ名,SVA_店舗別日次予実表.企業CD,SVA_店舗別日次予実表.店舗CD"
			xSql = xSql & "                ,SVA_店舗別日次予実表.週番号 "
			xSql = xSql & "                ,売上開始日"
			xSql = xSql & "             ) TBL_昨日累計"
			xSql = xSql & "    ON SVA_店舗別日次予実表.SESSIONID = TBL_昨日累計.SESSIONID"
			xSql = xSql & "   AND SVA_店舗別日次予実表.作成日時 = TBL_昨日累計.作成日時"
			xSql = xSql & "   AND SVA_店舗別日次予実表.ｻｰﾊﾞｰ名 = TBL_昨日累計.ｻｰﾊﾞｰ名"
			xSql = xSql & "   AND SVA_店舗別日次予実表.企業CD = TBL_昨日累計.企業CD"
			xSql = xSql & "   AND SVA_店舗別日次予実表.店舗CD = TBL_昨日累計.店舗CD"
			xSql = xSql & "   AND SVA_店舗別日次予実表.週計ﾌﾗｸﾞ = TBL_昨日累計.週計ﾌﾗｸﾞ"
			xSql = xSql & "   AND SVA_店舗別日次予実表.月計ﾌﾗｸﾞ = TBL_昨日累計.月計ﾌﾗｸﾞ"
			xSql = xSql & "   AND SVA_店舗別日次予実表.売上日 = TBL_昨日累計.売上日"
			xSql = xSql & "   AND SVA_店舗別日次予実表.週番号 = TBL_昨日累計.週番号"
			xSql = xSql & " WHERE SVA_店舗別日次予実表.SESSIONID = '" & apstrSessionID & "'"
			xSql = xSql & "   AND SVA_店舗別日次予実表.作成日時 = '" & apstrCreateDate & "'"
			xSql = xSql & "   AND SVA_店舗別日次予実表.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
			xSql = xSql & "   AND SVA_店舗別日次予実表.開始日 <= '" & Format(DateAdd("d",-1,Left(cfSetDatetime(), 10)),"yyyy/mm/dd") & "'"
			xSql = xSql & "   AND SVA_店舗別日次予実表.終了日 >= '" & Format(DateAdd("d",-1,Left(cfSetDatetime(), 10)),"yyyy/mm/dd") & "'"
			Call asOutputDebugModeSqlLogTxt("afInsertSumData(crw.asp)-a8", xSql)
			Call csSQLMonitorLog("crw.asp", "afInsertSumData6", xSql, Nothing)
			'SQL実行
			objConn.EXECUTE xSql
			If err <> 0 Then
				'エラー
			    apintErrCd = 99
				Call csOutputLogTxt(err.number, "afInsertSumData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				Exit Function
			End If
		End If
		
		If apintPrintType = 2 Then
			'棚卸日ﾒｯｾｰｼﾞﾌﾗｸﾞを更新
			xSql = "UPDATE SVA_店舗別日次予実表 SET"
			xSql = xSql & " 棚卸日ﾒｯｾｰｼﾞﾌﾗｸﾞ = TMP.棚卸日ﾒｯｾｰｼﾞﾌﾗｸﾞ"
			xSql = xSql & " FROM"
			xSql = xSql & "(SELECT SESSIONID,作成日時,ｻｰﾊﾞｰ名,企業CD,店舗CD,MAX(CASE WHEN 棚卸金額 IS NOT NULL AND 棚卸日ﾁｪｯｸ=0 THEN 1 ELSE 0 END) AS 棚卸日ﾒｯｾｰｼﾞﾌﾗｸﾞ"
			xSql = xSql & " FROM SVA_店舗別日次予実表"
			xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
			xSql = xSql & "   AND 作成日時 = '" & apstrCreateDate & "'"
			xSql = xSql & "   AND ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
			xSql = xSql & "   AND 店舗CD = 99999"
			xSql = xSql & "   AND 週計ﾌﾗｸﾞ = 0"
			xSql = xSql & "   AND 月計ﾌﾗｸﾞ = 0"
			xSql = xSql & " GROUP BY SESSIONID,作成日時,ｻｰﾊﾞｰ名,企業CD,店舗CD"
			xSql = xSql & ") AS TMP"
			xSql = xSql & " WHERE SVA_店舗別日次予実表.SESSIONID = TMP.SESSIONID"
			xSql = xSql & "   AND SVA_店舗別日次予実表.作成日時 = TMP.作成日時"
			xSql = xSql & "   AND SVA_店舗別日次予実表.ｻｰﾊﾞｰ名 = TMP.ｻｰﾊﾞｰ名"
			xSql = xSql & "   AND SVA_店舗別日次予実表.企業CD = TMP.企業CD"
			xSql = xSql & "   AND SVA_店舗別日次予実表.店舗CD = 99999"
			xSql = xSql & "   AND 週計ﾌﾗｸﾞ = 1"
			xSql = xSql & "   AND 月計ﾌﾗｸﾞ = 0"
			Call asOutputDebugModeSqlLogTxt("afInsertSumData(crw.asp)-a9", xSql)
			Call csSQLMonitorLog("crw.asp", "afInsertSumData7", xSql, Nothing)
			'SQL実行
			objConn.EXECUTE xSql
			If err <> 0 Then
				'エラー
			    apintErrCd = 99
				Call csOutputLogTxt(err.number, "afInsertSumData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				Exit Function
			End If
			
			'棚卸週ﾒｯｾｰｼﾞﾌﾗｸﾞを更新
			xSql = "UPDATE SVA_店舗別日次予実表 SET"
			xSql = xSql & " 棚卸週ﾒｯｾｰｼﾞﾌﾗｸﾞ = TMP.棚卸週ﾒｯｾｰｼﾞﾌﾗｸﾞ"
			xSql = xSql & " FROM"
			xSql = xSql & "(SELECT SESSIONID,作成日時,ｻｰﾊﾞｰ名,企業CD,店舗CD,(CASE WHEN MIN(棚卸週ﾁｪｯｸ) = 0 THEN 1 ELSE 0 END) AS 棚卸週ﾒｯｾｰｼﾞﾌﾗｸﾞ"
			xSql = xSql & " FROM SVA_店舗別日次予実表"
			xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
			xSql = xSql & "   AND 作成日時 = '" & apstrCreateDate & "'"
			xSql = xSql & "   AND ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
			xSql = xSql & "   AND 週計ﾌﾗｸﾞ = 1"
			xSql = xSql & "   AND 月計ﾌﾗｸﾞ = 0"
			xSql = xSql & " GROUP BY SESSIONID,作成日時,ｻｰﾊﾞｰ名,企業CD,店舗CD"
			xSql = xSql & ") AS TMP"
			xSql = xSql & " WHERE SVA_店舗別日次予実表.SESSIONID = TMP.SESSIONID"
			xSql = xSql & "   AND SVA_店舗別日次予実表.作成日時 = TMP.作成日時"
			xSql = xSql & "   AND SVA_店舗別日次予実表.ｻｰﾊﾞｰ名 = TMP.ｻｰﾊﾞｰ名"
			xSql = xSql & "   AND SVA_店舗別日次予実表.企業CD = TMP.企業CD"
			xSql = xSql & "   AND SVA_店舗別日次予実表.店舗CD = TMP.店舗CD"
			xSql = xSql & "   AND 週計ﾌﾗｸﾞ = 1"
			xSql = xSql & "   AND 月計ﾌﾗｸﾞ = 0"
			Call asOutputDebugModeSqlLogTxt("afInsertSumData(crw.asp)-a10", xSql)
			Call csSQLMonitorLog("crw.asp", "afInsertSumData8", xSql, Nothing)
			'SQL実行
			objConn.EXECUTE xSql
			If err <> 0 Then
				'エラー
			    apintErrCd = 99
				Call csOutputLogTxt(err.number, "afInsertSumData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				Exit Function
			End If
		End If

	'年間・月次予実表
	Else
		'累計データを更新
		xSql = "UPDATE SVA_店舗別日次予実表 SET  "
		xSql = xSql & "予算累計金額     = ABC.予算累計金額, "
		xSql = xSql & "実績累計金額     = ABC.実績累計金額, "
		xSql = xSql & "前年実績累計金額 = ABC.前年実績累計金額, "
		xSql = xSql & "予算労働時間累計 = ABC.予算労働時間累計, "
		xSql = xSql & "実績労働時間累計 = ABC.実績労働時間累計 "
		xSql = xSql & "FROM SVA_店舗別日次予実表 "
		xSql = xSql & "LEFT JOIN ("
		xSql = xSql & "     SELECT"
		xSql = xSql & "            計.企業CD"
		xSql = xSql & "           ,計.店舗CD"
		xSql = xSql & "           ,計.集計年月"
		xSql = xSql & "           ,SUM(計.予算累計金額) 予算累計金額"
		xSql = xSql & "           ,SUM(計.実績累計金額) 実績累計金額"
		xSql = xSql & "           ,SUM(計.前年実績累計金額) 前年実績累計金額"
		xSql = xSql & "           ,SUM(計.予算労働時間累計) 予算労働時間累計"
		xSql = xSql & "           ,SUM(計.実績労働時間累計) 実績労働時間累計"
		xSql = xSql & "           ,SUM(計.予算人時売上高累計) 予算人時売上高累計"
		xSql = xSql & "           ,SUM(計.実績人時売上高累計) 実績人時売上高累計"
		xSql = xSql & "       FROM ("
		xSql = xSql & "             SELECT SVA_店舗別日次予実表.企業CD"
		xSql = xSql & "                   ,SVA_店舗別日次予実表.店舗CD"
		xSql = xSql & "                   ,LEFT(SVA_店舗別日次予実表.売上日,7) AS 集計年月"
		xSql = xSql & "                   ,SUM(WK.予算金額) AS 予算累計金額"
		xSql = xSql & "                   ,SUM(WK.実績金額) AS 実績累計金額"
		xSql = xSql & "                   ,SUM(WK.前年実績金額) AS 前年実績累計金額"
		xSql = xSql & "                   ,SUM(WK.予算労働時間日計) AS 予算労働時間累計"
		xSql = xSql & "                   ,SUM(WK.実績労働時間日計) AS 実績労働時間累計"
		xSql = xSql & "                   ,SUM(WK.予算人時売上高日計) AS 予算人時売上高累計"
		xSql = xSql & "                   ,SUM(WK.実績人時売上高日計) AS 実績人時売上高累計"
		xSql = xSql & "               FROM (SELECT * FROM SVA_店舗別日次予実表"
		xSql = xSql & "			     WHERE SVA_店舗別日次予実表.売上日 >= SVA_店舗別日次予実表.開始日"
		xSql = xSql & "			       AND SVA_店舗別日次予実表.売上日 <= SVA_店舗別日次予実表.終了日"
		xSql = xSql & "		       ) SVA_店舗別日次予実表"
		xSql = xSql & "      INNER JOIN ("
		xSql = xSql & "                  SELECT *"
		xSql = xSql & "                    FROM SVA_店舗別日次予実表"
		xSql = xSql & "                   WHERE SVA_店舗別日次予実表.売上日 >= SVA_店舗別日次予実表.開始日"
		xSql = xSql & "                     AND SVA_店舗別日次予実表.売上日 <= SVA_店舗別日次予実表.終了日"
		xSql = xSql & "                 ) WK "
		xSql = xSql & "         ON  SVA_店舗別日次予実表.企業CD  = WK.企業CD"
		xSql = xSql & "        AND SVA_店舗別日次予実表.店舗CD  = WK.店舗CD"
		xSql = xSql & "        AND SVA_店舗別日次予実表.売上日 >= WK.売上日"
		xSql = xSql & "        AND SVA_店舗別日次予実表.SESSIONID = WK.SESSIONID"
		xSql = xSql & "        AND SVA_店舗別日次予実表.作成日時  = WK.作成日時"
		xSql = xSql & "        AND SVA_店舗別日次予実表.ｻｰﾊﾞｰ名   = WK.ｻｰﾊﾞｰ名"
		xSql = xSql & "        AND SVA_店舗別日次予実表.週計ﾌﾗｸﾞ  = WK.週計ﾌﾗｸﾞ"
		xSql = xSql & "        AND SVA_店舗別日次予実表.月計ﾌﾗｸﾞ  = WK.月計ﾌﾗｸﾞ"
		xSql = xSql & "      WHERE SVA_店舗別日次予実表.SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "        AND SVA_店舗別日次予実表.作成日時  = '" & apstrCreateDate & "'"
		xSql = xSql & "        AND SVA_店舗別日次予実表.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
		xSql = xSql & "        AND SVA_店舗別日次予実表.週計ﾌﾗｸﾞ  = 0 "
		xSql = xSql & "        AND SVA_店舗別日次予実表.月計ﾌﾗｸﾞ  = 0 "
		xSql = xSql & "      GROUP BY SVA_店舗別日次予実表.企業CD,SVA_店舗別日次予実表.店舗CD "
		xSql = xSql & "              ,SVA_店舗別日次予実表.売上日"
		xSql = xSql & "          ) 計 "
		xSql = xSql & " GROUP BY 計.企業CD,計.店舗CD,計.集計年月) AS ABC "
		xSql = xSql & "    ON  SVA_店舗別日次予実表.企業CD   = ABC.企業CD "
		xSql = xSql & "   AND SVA_店舗別日次予実表.店舗CD   = ABC.店舗CD "
		xSql = xSql & "   AND LEFT(SVA_店舗別日次予実表.売上日,7) = ABC.集計年月 "
		xSql = xSql & " WHERE SVA_店舗別日次予実表.SESSIONID = '" & apstrSessionID & "' "
		xSql = xSql & "   AND SVA_店舗別日次予実表.作成日時  = '" & apstrCreateDate & "' "
		xSql = xSql & "   AND SVA_店舗別日次予実表.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
		xSql = xSql & "   AND LEFT(SVA_店舗別日次予実表.売上日,7)   >= LEFT(SVA_店舗別日次予実表.開始日,7) "
		xSql = xSql & "   AND LEFT(SVA_店舗別日次予実表.売上日,7)   <= LEFT(SVA_店舗別日次予実表.終了日,7) "
		Call asOutputDebugModeSqlLogTxt("afInsertSumData(crw.asp)-b1", xSql)
		Call csSQLMonitorLog("crw.asp", "afInsertSumData9", xSql, Nothing)
		'SQL実行
		objConn.EXECUTE xSql
		If err <> 0 Then
			'エラー
		    apintErrCd = 99
			Call csOutputLogTxt(err.number, "afInsertSumData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		End If
		
		
		If apblnSummationFlg = True And apblnFlgOutputSum = True then
		'総合計出力可能で、出力区分が「総合計」or「店舗明細+総合計」を選択した場合
		
			'企業別合計データを登録
			xSql = "INSERT INTO SVA_店舗別日次予実表 "
			xSql = xSql & "(SESSIONID"
			xSql = xSql & ",作成日時"
			xSql = xSql & ",ｻｰﾊﾞｰ名"
			xSql = xSql & ",企業CD"
			xSql = xSql & ",店舗CD"
			xSql = xSql & ",店舗名称"
			xSql = xSql & ",企業CDL"
			xSql = xSql & ",企業名称L"
			xSql = xSql & ",企業名称R"
			xSql = xSql & ",売上日"
			xSql = xSql & ",表示日付"
			xSql = xSql & ",予算金額"
			xSql = xSql & ",予算累計金額"
			xSql = xSql & ",実績金額"
			xSql = xSql & ",実績累計金額"
			xSql = xSql & ",売上差異"
			xSql = xSql & ",前年売上日"
			xSql = xSql & ",前年実績金額"
			xSql = xSql & ",前年実績累計金額"
			xSql = xSql & ",前年実績差異"
			xSql = xSql & ",予算社員労働時間 "
			xSql = xSql & ",予算PA労働時間"
			xSql = xSql & ",予算労働時間日計"
			xSql = xSql & ",予算労働時間累計"
			xSql = xSql & ",実績社員労働時間"
			xSql = xSql & ",実績PA労働時間"
			xSql = xSql & ",実績労働時間日計"
			xSql = xSql & ",実績労働時間累計"
			xSql = xSql & ",時間差異"
			xSql = xSql & ",予算人時売上高日計"
			xSql = xSql & ",予算人時売上高累計"
			xSql = xSql & ",実績人時売上高日計"
			xSql = xSql & ",実績人時売上高累計"
			xSql = xSql & ",人時差異"
			xSql = xSql & ",仕入金額"
			xSql = xSql & ",予算客数"
			xSql = xSql & ",予算客単価"
			xSql = xSql & ",実績客数"
			xSql = xSql & ",実績客単価"
			xSql = xSql & ",差異客数"
			xSql = xSql & ",差異客単価"
			xSql = xSql & ",棚卸金額"
			xSql = xSql & ",累計原価金額"
			xSql = xSql & ",累計原価率"
			xSql = xSql & ",対象日"
			xSql = xSql & ",開始日"
			xSql = xSql & ",終了日"
			xSql = xSql & ",地区業態CD"
			xSql = xSql & ") "
			xSql = xSql & "SELECT " 
			xSql = xSql & "SESSIONID "									'SESSIONID
			xSql = xSql & ",作成日時 "									'作成日時
			xSql = xSql & ",ｻｰﾊﾞｰ名 "									'ｻｰﾊﾞｰ名
			xSql = xSql & ", 99999999"	 								'企業CD
			xSql = xSql & ",'99999'"									'店舗CD
			xSql = xSql & ",'企業合計'"									'店舗名
			xSql = xSql & ",SVA_店舗別日次予実表.企業CDL "				'企業CDL
			xSql = xSql & ",SVA_店舗別日次予実表.企業名称L "			'企業名称L
			xSql = xSql & ",'' AS 企業名称R "							'企業名称R
			xSql = xSql & ",SVA_店舗別日次予実表.売上日 "				'売上日
			xSql = xSql & ",'" & apstrTaisyo & "'"						'表示日付(対象月開始として代用)
			xSql = xSql & ",SUM(予算金額)         AS 予算金額 "			'予算金額
			xSql = xSql & ",SUM(予算累計金額)     AS 予算累計金額 "		'予算累計金額
			xSql = xSql & ",SUM(実績金額)         AS 実績金額 "			'実績金額
			xSql = xSql & ",SUM(実績累計金額)     AS 実績累計金額 "		'実績累計金額
			xSql = xSql & ",SUM(実績金額)-SUM(予算金額) AS 売上差異 "	'売上差異
			xSql = xSql & ",SVA_店舗別日次予実表.前年売上日"			'前年売上日
			xSql = xSql & ",SUM(前年実績金額)     AS 前年実績金額 "		'前年実績金額
			xSql = xSql & ",SUM(前年実績累計金額) AS 前年実績累計金額 "	'前年実績累計金額
			xSql = xSql & ",SUM(実績金額)-SUM(前年実績金額) AS 前年実績差異 "	'前年実績差異
			xSql = xSql & ",SUM(予算社員労働時間) AS 予算社員労働時間 "	'予算社員労働時間
			xSql = xSql & ",SUM(予算PA労働時間)   AS 予算PA労働時間 "	'予算PA労働時間
			xSql = xSql & ",SUM(予算労働時間日計) AS 予算労働時間日計 "	'予算労働時間日計
			xSql = xSql & ",SUM(予算労働時間累計) AS 予算労働時間累計 "	'予算労働時間累計
			xSql = xSql & ",SUM(実績社員労働時間) AS 実績社員労働時間 "	'実績社員労働時間
			xSql = xSql & ",SUM(実績PA労働時間)   AS 実績PA労働時間 "	'実績PA労働時間
			xSql = xSql & ",SUM(実績労働時間日計) AS 実績労働時間日計 "	'実績労働時間日計
			xSql = xSql & ",SUM(実績労働時間累計) AS 実績労働時間累計 "	'実績労働時間累計
			xSql = xSql & ",SUM(時間差異) AS 時間差異 "					'時間差異
			xSql = xSql & ",SUM(予算人時売上高日計) AS 予算人時売上高日計 "		'予算人時売上高日計
			xSql = xSql & ",SUM(予算人時売上高累計) AS 予算人時売上高累計 "		'予算人時売上高累計
			xSql = xSql & ",SUM(実績人時売上高日計) AS 実績人時売上高日計 "		'実績人時売上高日計
			xSql = xSql & ",SUM(実績人時売上高累計) AS 実績人時売上高累計 "		'実績人時売上高累計
			xSql = xSql & ",SUM(人時差異)   AS 人時差異 "				'人時差異
			xSql = xSql & ",SUM(仕入金額)   AS 仕入金額 "				'仕入金額
			xSql = xSql & ",SUM(予算客数)   AS 予算客数 "				'予算客数
			xSql = xSql & ",SUM(予算客単価) AS 予算客単価 "				'予算客単価
			xSql = xSql & ",SUM(実績客数)   AS 実績客数 "				'実績客数
			xSql = xSql & ",SUM(実績客単価) AS 実績客単価 "				'実績客単価
			xSql = xSql & ",SUM(実績客数)-SUM(予算客数) AS 差異客数 "	'差異客数
			xSql = xSql & ",SUM(実績客単価) - SUM(予算客単価) AS 差異客単価 "	'差異客単価
			'棚卸金額
			xSql = xSql & ",CASE WHEN MAX(棚卸日ﾁｪｯｸ) = 0 THEN NULL ELSE SUM(ISNULL(棚卸金額, 0)) END AS 棚卸金額"
			'累計原価金額
			xSql = xSql & ",CASE WHEN MAX(棚卸日ﾁｪｯｸ) = 0"
			xSql = xSql & " THEN NULL"
			xSql = xSql & " ELSE SUM(累計原価金額)"
			xSql = xSql & " END AS 累計原価金額"
			'累計原価率
			xSql = xSql & ",CASE WHEN MAX(棚卸日ﾁｪｯｸ) = 0"
			xSql = xSql & " THEN NULL"
			xSql = xSql & " ELSE"
			xSql = xSql & " (CASE WHEN SUM(実績金額) = 0"
			xSql = xSql & "  THEN 0"
			xSql = xSql & "  ELSE (ROUND((SUM(累計原価金額) / SUM(実績金額)) * 100,1))"
			xSql = xSql & "  END"
			xSql = xSql & " )"
			xSql = xSql & " END AS 累計原価率"
			xSql = xSql & ",対象日 "									'対象日
			xSql = xSql & ",開始日 "									'開始日	
			xSql = xSql & ",終了日 "									'終了日
			xSql = xSql & ",0 AS 地区業態CD "	'地区業態CDは0で登録 Rev 12.1.23
			xSql = xSql & " FROM SVA_店舗別日次予実表 "
			xSql = xSql & "WHERE SESSIONID = '" & apstrSessionID & "' "
			xSql = xSql & "  AND 作成日時 = '" & apstrCreateDate & "' "
			xSql = xSql & "  AND ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
			xSql = xSql & "GROUP BY "
			xSql = xSql & " SVA_店舗別日次予実表.SESSIONID "
			xSql = xSql & ",SVA_店舗別日次予実表.作成日時 "
			xSql = xSql & ",SVA_店舗別日次予実表.ｻｰﾊﾞｰ名 "
			xSql = xSql & ",SVA_店舗別日次予実表.企業CDL "
			xSql = xSql & ",SVA_店舗別日次予実表.企業名称L "
			xSql = xSql & ",SVA_店舗別日次予実表.売上日 "
			xSql = xSql & ",SVA_店舗別日次予実表.前年売上日 "
			xSql = xSql & ",SVA_店舗別日次予実表.対象日 "
			xSql = xSql & ",SVA_店舗別日次予実表.開始日 "
			xSql = xSql & ",SVA_店舗別日次予実表.終了日 "
			Call asOutputDebugModeSqlLogTxt("afInsertSumData(crw.asp)-b2", xSql)
			Call csSQLMonitorLog("crw.asp", "afInsertSumData10", xSql, Nothing)
			'SQL実行
			objConn.EXECUTE xSql
			If err <> 0 Then
				'エラー
			    apintErrCd = 99
				Call csOutputLogTxt(err.number, "afInsertSumData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				Exit Function
			End If
		End If

		'比率データを更新
		xSql = "UPDATE SVA_店舗別日次予実表 SET"
		xSql = xSql & "  売上予算比 = (CASE WHEN 予算金額 = 0 THEN 0 ELSE ROUND((実績金額 / 予算金額) * 100,1) END)"
		xSql = xSql & " ,売上前年比 = (CASE WHEN 前年実績金額 = 0 THEN 0 ELSE ROUND((実績金額 / 前年実績金額) * 100,1) END)"
		xSql = xSql & " ,時間差異 = 実績労働時間日計 - 予算労働時間日計"
		xSql = xSql & " ,予算人時売上高日計 = (CASE WHEN ROUND(予算労働時間日計,1) = 0 THEN 0 ELSE ROUND(予算金額     / ROUND(予算労働時間日計,1),0) END)"
		xSql = xSql & " ,予算人時売上高累計 = (CASE WHEN ROUND(予算労働時間累計,1) = 0 THEN 0 ELSE ROUND(予算累計金額 / ROUND(予算労働時間累計,1),0) END)"
		xSql = xSql & " ,実績人時売上高日計 = (CASE WHEN ROUND(実績労働時間日計,1) = 0 THEN 0 ELSE ROUND(実績金額     / ROUND(実績労働時間日計,1),0) END)"
		xSql = xSql & " ,実績人時売上高累計 = (CASE WHEN ROUND(実績労働時間累計,1) = 0 THEN 0 ELSE ROUND(実績累計金額 / ROUND(実績労働時間累計,1),0) END)"
		xSql = xSql & " ,人時差異 = (CASE WHEN ROUND(実績労働時間日計,1) = 0 THEN 0 ELSE ROUND(実績金額 / ROUND(実績労働時間日計,1),0) END) - (CASE WHEN ROUND(予算労働時間日計,1) = 0 THEN 0 ELSE ROUND(予算金額 / ROUND(予算労働時間日計,1),0) END)"
		xSql = xSql & " ,仕入率 = (CASE WHEN 実績金額 = 0 THEN 0 ELSE ROUND((仕入金額 / 実績金額) * 100,1) END)"
		xSql = xSql & " ,予算客単価 = (CASE WHEN 予算客数 = 0 THEN 0 ELSE ROUND(予算金額 / 予算客数,0) END)"
		xSql = xSql & " ,実績客単価 = (CASE WHEN 実績客数 = 0 THEN 0 ELSE ROUND(実績金額 / 実績客数,0) END)"
		xSql = xSql & " ,差異客単価 = (CASE WHEN 実績客数 = 0 THEN 0 ELSE ROUND(実績金額 / 実績客数,0) END) - (CASE WHEN 予算客数 = 0 THEN 0 ELSE ROUND(予算金額 / 予算客数,0) END)"
		xSql = xSql & " ,累計原価率 = (CASE WHEN 累計原価金額 IS NULL THEN NULL ELSE (CASE WHEN 実績金額 = 0 THEN 0 ELSE ROUND((累計原価金額 / 実績金額) * 100,1) END) END)"
		xSql = xSql & " WHERE SVA_店舗別日次予実表.SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND SVA_店舗別日次予実表.作成日時  = '" & apstrCreateDate & "'"
		xSql = xSql & "   AND SVA_店舗別日次予実表.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
		Call asOutputDebugModeSqlLogTxt("afInsertSumData(crw.asp)-b3", xSql)
		Call csSQLMonitorLog("crw.asp", "afInsertSumData11", xSql, Nothing)
		'SQL実行
		objConn.EXECUTE xSql
		If err <> 0 Then
			'エラー
		    apintErrCd = 99
			Call csOutputLogTxt(err.number, "afInsertSumData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		End If
		
		
		'昨日までで予算比(前年比)を算出
		If Cstr(apintOutputRatioFlg) = "1" Then
			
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
			Dim xJissekiKigyoCd
			xJissekiKigyoCd = Replace(CStr(aplngLoopKigyoCd), " ", "")
			If Cstr(Session("PROCID")) = P_CON_SVR Then
				'SVR時は0をセットする
				xJissekiKigyoCd = 0
			End If

			Dim xWhere
			Dim xWhereZEN
			Dim xWhereYOS
			Dim xYesterday
			Dim xYosanCalcGatsudo
			Dim xYosanCalcGatsudoF
			Dim xYosanCalcGatsudoT
			xYesterday = DateAdd("d",-1,Left(cfSetDatetime(), 10))
			Call csGetGetudo(xYesterday, apstrKessanD, apintGetudoFlg, xYosanCalcGatsudo)
			Call csGetGetudoDate(xYosanCalcGatsudo ,apstrKessanD ,apintGetudoFlg ,xYosanCalcGatsudoF ,xYosanCalcGatsudoT)
			'--- 条件を設定する -------------------------------------------------
			xWhere    = ""
			xWhere    = xWhere & " WHERE A_日別売上F.売上日 >= '" & xYosanCalcGatsudoF & "'"
			xWhere    = xWhere & "   AND A_日別売上F.売上日 <= '" & xYesterday & "'"
			xWhereZEN = ""
			xWhereZEN = xWhereZEN & " WHERE A_日別売上F.売上日 >= '" & DateAdd("yyyy",-1,xYosanCalcGatsudoF) & "'"
			xWhereZEN = xWhereZEN & "   AND A_日別売上F.売上日 <= '" & DateAdd("yyyy",-1,xYesterday) & "'"
			xWhereYOS = ""
			xWhereYOS = xWhereYOS & " WHERE A_日別売上予算F.売上日 >= '" & xYosanCalcGatsudoF & "'"
			xWhereYOS = xWhereYOS & "   AND A_日別売上予算F.売上日 <= '" & xYesterday & "'"

			'店舗条件設定
			If Cstr(Session("PROCID")) <> P_CON_HONBU Then
			'ｼﾞｰ・ｻﾞｰ・SVR
				xWhere    = xWhere    & "   AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR, A_日別売上F.企業CD) ,8) + RIGHT('000' + CONVERT(VARCHAR, A_日別売上F.店舗CD), 4)) IN ("
				xWhereZEN = xWhereZEN & "   AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR, A_日別売上F.企業CD) ,8) + RIGHT('000' + CONVERT(VARCHAR, A_日別売上F.店舗CD), 4)) IN ("
				xWhereYOS = xWhereYOS & "   AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR, A_日別売上予算F.企業CD) ,8) + RIGHT('000' + CONVERT(VARCHAR, A_日別売上予算F.店舗CD), 4)) IN ("
				Call csMonitorLog("crw.asp", "afInsertSumData17")
			Else
			'本部・店舗
				xWhere    = xWhere    & "   AND A_日別売上F.店舗CD IN ("
				xWhereZEN = xWhereZEN & "   AND A_日別売上F.店舗CD IN ("
				xWhereYOS = xWhereYOS & "   AND A_日別売上予算F.店舗CD IN ("
				Call csMonitorLog("crw.asp", "afInsertSumData18")
			End If

			If apblnFlgTenpoNoSelect = True Then
			'店舗選択なし
				xWhere    = xWhere    & apstrAllTenpoData & ") "
				xWhereZEN = xWhereZEN & apstrAllTenpoData & ") "
				xWhereYOS = xWhereYOS & apstrAllTenpoData & ") "
				Call csMonitorLog("crw.asp", "afInsertSumData19")
			Else
				xWhere    = xWhere    & apstrSelTenpoCd & ") "
				xWhereZEN = xWhereZEN & apstrSelTenpoCd & ") "
				xWhereYOS = xWhereYOS & apstrSelTenpoCd & ") "
				Call csMonitorLog("crw.asp", "afInsertSumData20")
			End If
			
			'--- 取得する範囲のｻﾌﾞｸｴﾘの作成 -------------------------------------------------
			Dim xSubQuery
												'* 実績ﾃﾞｰﾀ *
			xSubQuery = xSubQuery & "                     SELECT A_日別売上F.企業CD , A_日別売上F.店舗CD , WK_売上日.売上日"
			xSubQuery = xSubQuery & "                          , 0 AS 予算金額"
			Select Case Cstr(apintUriageKbn)
			Case "1"'純売上(税込)
			    xSubQuery = xSubQuery & "                      , A_日別売上F.純売上 + A_日別売上F.消費税 AS 実績金額"
			    Call csMonitorLog("crw.asp", "afInsertSumData21")
			Case "2"'純売上(税抜)
			    xSubQuery = xSubQuery & "                      , A_日別売上F.純売上 AS 実績金額"
			    Call csMonitorLog("crw.asp", "afInsertSumData22")
			Case "3"'総売上(税込)
			    xSubQuery = xSubQuery & "                      , A_日別売上F.総売上 + A_日別売上F.消費税 + A_日別売上F.値割引税 AS 実績金額"
			    Call csMonitorLog("crw.asp", "afInsertSumData23")
			Case "4"'総売上(税抜)
			    xSubQuery = xSubQuery & "                      , A_日別売上F.総売上 AS 実績金額"
			    Call csMonitorLog("crw.asp", "afInsertSumData24")
			End Select
			xSubQuery = xSubQuery & "                          , 0 AS 前年実績金額"
			xSubQuery = xSubQuery & "                       FROM " & cfGetJissekiDataSubQuery("A_日別売上F",apstrDateF,apstrDateT, _
			                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
			                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
			xSubQuery = xSubQuery & "                      INNER JOIN M_店舗"
			xSubQuery = xSubQuery & "                         ON A_日別売上F.企業CD = M_店舗.企業CD"
			xSubQuery = xSubQuery & "                        AND A_日別売上F.店舗CD = M_店舗.店舗CD"
			xSubQuery = xSubQuery & "                       LEFT JOIN ("
			xSubQuery = xSubQuery & "                            SELECT 企業CD,店舗CD,MAX(売上日) AS 売上日"
			xSubQuery = xSubQuery & "                              FROM SVA_店舗別日次予実表"
			xSubQuery = xSubQuery & "                             WHERE SESSIONID = '" & apstrSessionID & "'"
			xSubQuery = xSubQuery & "                               AND 作成日時 = '" & apstrCreateDate & "'"
			xSubQuery = xSubQuery & "                               AND ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
			xSubQuery = xSubQuery & "                               AND 売上日 <= '" & xYosanCalcGatsudoT & "'"
			xSubQuery = xSubQuery & "                             GROUP BY 企業CD,店舗CD"
			xSubQuery = xSubQuery & "                                 ) WK_売上日"
			xSubQuery = xSubQuery & "                         ON A_日別売上F.企業CD = WK_売上日.企業CD"
			xSubQuery = xSubQuery & "                        AND A_日別売上F.店舗CD = WK_売上日.店舗CD"
			xSubQuery = xSubQuery &                        xWhere
			xSubQuery = xSubQuery & "                      UNION ALL"
												'* 予算ﾃﾞｰﾀ *
			xSubQuery = xSubQuery & "                     SELECT A_日別売上予算F.企業CD , A_日別売上予算F.店舗CD"
			xSubQuery = xSubQuery & "                          , WK_売上日.売上日"
			xSubQuery = xSubQuery & "                          , A_日別売上予算F.金額 AS 予算金額"
			xSubQuery = xSubQuery & "                          , 0 AS 実績金額"
			xSubQuery = xSubQuery & "                          , 0 AS 前年実績金額"
			xSubQuery = xSubQuery & "                       FROM " & cfGetJissekiDataSubQuery("A_日別売上予算F",apstrDateF,apstrDateT, _
			                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
			                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
			xSubQuery = xSubQuery & "                      INNER JOIN M_店舗"
			xSubQuery = xSubQuery & "                         ON A_日別売上予算F.企業CD = M_店舗.企業CD"
			xSubQuery = xSubQuery & "                        AND A_日別売上予算F.店舗CD = M_店舗.店舗CD"
			xSubQuery = xSubQuery & "                       LEFT JOIN ("
			xSubQuery = xSubQuery & "                            SELECT 企業CD,店舗CD,MAX(売上日) AS 売上日"
			xSubQuery = xSubQuery & "                              FROM SVA_店舗別日次予実表"
			xSubQuery = xSubQuery & "                             WHERE SESSIONID = '" & apstrSessionID & "'"
			xSubQuery = xSubQuery & "                               AND 作成日時 = '" & apstrCreateDate & "'"
			xSubQuery = xSubQuery & "                               AND ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
			xSubQuery = xSubQuery & "                               AND 売上日 <= '" & xYosanCalcGatsudoT & "'"
			xSubQuery = xSubQuery & "                             GROUP BY 企業CD,店舗CD"
			xSubQuery = xSubQuery & "                                 ) WK_売上日"
			xSubQuery = xSubQuery & "                         ON A_日別売上予算F.企業CD = WK_売上日.企業CD"
			xSubQuery = xSubQuery & "                        AND A_日別売上予算F.店舗CD = WK_売上日.店舗CD"
			xSubQuery = xSubQuery &                        xWhereYOS
			xSubQuery = xSubQuery & "                      UNION ALL"
												'* 前年実績ﾃﾞｰﾀ *
			xSubQuery = xSubQuery & "                     SELECT A_日別売上F.企業CD , A_日別売上F.店舗CD"
			xSubQuery = xSubQuery & "                          , WK_売上日.売上日"
			xSubQuery = xSubQuery & "                          , 0 AS 予算金額"
			xSubQuery = xSubQuery & "                          , 0 AS 実績金額"
			Select Case Cstr(apintUriageKbn)
				Case "1"'純売上(税込)
			xSubQuery = xSubQuery & "                          , A_日別売上F.純売上 + A_日別売上F.消費税 AS 前年実績金額"
				Case "2"'純売上(税抜)
			xSubQuery = xSubQuery & "                          , A_日別売上F.純売上 AS 前年実績金額"
				Case "3"'総売上(税込)
			xSubQuery = xSubQuery & "                          , A_日別売上F.総売上 + A_日別売上F.消費税 + A_日別売上F.値割引税 AS 前年実績金額"
				Case "4"'総売上(税抜)
			xSubQuery = xSubQuery & "                          , A_日別売上F.総売上 AS 前年実績金額"
			End Select
			xSubQuery = xSubQuery & "                       FROM " & cfGetJissekiDataSubQuery("A_日別売上F",apstrDateF_Zen,apstrDateT_Zen, _
			                                                      apintFcMode,aplngLogonKigyoCd,apstrLogonUserId, _
			                                                      apintTenpoKbn,xJissekiKigyoCd,apstrSelTenpoIdx,"",False)
			xSubQuery = xSubQuery & "                     INNER JOIN M_店舗"
			xSubQuery = xSubQuery & "                        ON A_日別売上F.企業CD = M_店舗.企業CD"
			xSubQuery = xSubQuery & "                       AND A_日別売上F.店舗CD = M_店舗.店舗CD"
			xSubQuery = xSubQuery & "                      LEFT JOIN ("
			xSubQuery = xSubQuery & "                           SELECT 企業CD,店舗CD,MAX(売上日) AS 売上日"
			xSubQuery = xSubQuery & "                             FROM SVA_店舗別日次予実表"
			xSubQuery = xSubQuery & "                            WHERE SESSIONID = '" & apstrSessionID & "'"
			xSubQuery = xSubQuery & "                              AND 作成日時 = '" & apstrCreateDate & "'"
			xSubQuery = xSubQuery & "                              AND ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
			xSubQuery = xSubQuery & "                              AND 売上日 <= '" & xYosanCalcGatsudoT & "'"
			xSubQuery = xSubQuery & "                            GROUP BY 企業CD,店舗CD"
			xSubQuery = xSubQuery & "                                ) WK_売上日"
			xSubQuery = xSubQuery & "                        ON A_日別売上F.企業CD = WK_売上日.企業CD"
			xSubQuery = xSubQuery & "                       AND A_日別売上F.店舗CD = WK_売上日.店舗CD"
			xSubQuery = xSubQuery &                      xWhereZEN



			'--- ﾃﾞｰﾀのUPDATE処理 -------------------------------------------------
			xSql = "UPDATE SVA_店舗別日次予実表"
			xSql = xSql & "   SET 売上予算比 = (CASE WHEN YOJ.予算金額 = 0 THEN 0 ELSE ROUND((YOJ.実績金額 / YOJ.予算金額) * 100,1) END)"
			xSql = xSql & "     , 売上前年比 = (CASE WHEN YOJ.前年実績金額 = 0 THEN 0 ELSE ROUND((YOJ.実績金額 / YOJ.前年実績金額) * 100,1) END)"
			xSql = xSql & "  FROM SVA_店舗別日次予実表 AS WA"
			xSql = xSql & " INNER JOIN ("
									'* 各店舗ﾃﾞｰﾀ *
			xSql = xSql & "             SELECT a.企業CD , a.店舗CD , a.売上日"
			xSql = xSql & "                  , SUM(a.予算金額) AS 予算金額"
			xSql = xSql & "                  , SUM(a.実績金額) AS 実績金額"
			xSql = xSql & "                  , SUM(a.前年実績金額) AS 前年実績金額"
			xSql = xSql & "               FROM ("
			xSql = xSql &                       xSubQuery
			xSql = xSql & "                     ) AS a"
			xSql = xSql & "                LEFT JOIN ("
			xSql = xSql & "                     SELECT A_日別売上F.*"
			xSql = xSql & "                       FROM A_日別売上F"
			xSql = xSql & "                      INNER JOIN M_店舗"
			xSql = xSql & "                         ON A_日別売上F.企業CD = M_店舗.企業CD"
			xSql = xSql & "                        AND A_日別売上F.店舗CD = M_店舗.店舗CD"
			xSql = xSql & "                         ) AS A_日別売上F"
			xSql = xSql & "                 ON a.企業CD = A_日別売上F.企業CD"
			xSql = xSql & "                AND a.店舗CD = A_日別売上F.店舗CD"
			xSql = xSql & "                AND a.売上日 = A_日別売上F.売上日"
			xSql = xSql & "               ,M_店舗"
			xSql = xSql & "              WHERE M_店舗.企業CD = a.企業CD"
			xSql = xSql & "                AND M_店舗.店舗CD = a.店舗CD"
			xSql = xSql & "              GROUP BY a.企業CD , a.店舗CD , a.売上日"
									'* 総合計ﾃﾞｰﾀ *
			If apblnSummationFlg = True And apblnFlgOutputSum = True then
			xSql = xSql & "              UNION"
			xSql = xSql & "             SELECT 99999999 AS 企業CD , 99999 AS 店舗CD , a.売上日"
			xSql = xSql & "                  , SUM(a.予算金額) AS 予算金額"
			xSql = xSql & "                  , SUM(a.実績金額) AS 実績金額"
			xSql = xSql & "                  , SUM(a.前年実績金額) AS 前年実績金額"
			xSql = xSql & "               FROM ("
			xSql = xSql &                       xSubQuery
			xSql = xSql & "                     ) AS a"
			xSql = xSql & "                LEFT JOIN ("
			xSql = xSql & "                     SELECT A_日別売上F.*"
			xSql = xSql & "                       FROM A_日別売上F"
			xSql = xSql & "                      INNER JOIN M_店舗"
			xSql = xSql & "                         ON A_日別売上F.企業CD = M_店舗.企業CD"
			xSql = xSql & "                        AND A_日別売上F.店舗CD = M_店舗.店舗CD"
			xSql = xSql & "                         ) AS A_日別売上F"
			xSql = xSql & "                 ON a.企業CD = A_日別売上F.企業CD"
			xSql = xSql & "                AND a.店舗CD = A_日別売上F.店舗CD"
			xSql = xSql & "                AND a.売上日 = A_日別売上F.売上日"
			xSql = xSql & "               ,M_店舗"
			xSql = xSql & "              WHERE M_店舗.企業CD = a.企業CD"
			xSql = xSql & "                AND M_店舗.店舗CD = a.店舗CD"
			xSql = xSql & "              GROUP BY a.売上日"
			Call csMonitorLog("crw.asp", "afInsertSumData25")
			End If
			xSql = xSql & "            ) AS YOJ"
			xSql = xSql & "    ON WA.企業CD = YOJ.企業CD"
			xSql = xSql & "   AND WA.店舗CD = YOJ.店舗CD"
			xSql = xSql & "   AND WA.売上日 = YOJ.売上日"
			xSql = xSql & " WHERE WA.SESSIONID = '" & apstrSessionID & "'"
			xSql = xSql & "   AND WA.作成日時 = '" & apstrCreateDate & "'"
			xSql = xSql & "   AND WA.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
			xSql = xSql & "   AND WA.開始日 <= '" & Format(xYesterday,"yyyy/mm/dd") & "'"
			xSql = xSql & "   AND WA.終了日 >= '" & Format(xYesterday,"yyyy/mm/dd") & "'"
			Call asOutputDebugModeSqlLogTxt("afInsertSumData(crw.asp)-b4", xSql)
			Call csSQLMonitorLog("crw.asp", "afInsertSumData12", xSql, Nothing)
			'SQL実行
			objConn.EXECUTE xSql
			If err <> 0 Then
				'エラー
			    apintErrCd = 99
				Call csOutputLogTxt(err.number, "afInsertSumData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				Exit Function
			End If
		End If
		
	End If
	
	
	'正常終了
	afInsertSumData = True
	
End Function

Function afInsertSelectTenpo()
'************************************************************************
'*  関数名　　: Function afInsertSelectTenpo()
'*  版数　　　: 001
'*  機能概要　: W_バッチ連携抽出条件_選択店舗に選択店舗データを追加
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 21.5.24 新規作成 by 倉元
'************************************************************************
	Dim xCnt
	Dim xSql

	afInsertSelectTenpo = False

'エラー時も次のステップへ進む
On Error Resume Next
	
'事前削除
    xSql =""
    xSql = xSql & "DELETE "
    xSql = xSql & "FROM W_バッチ連携抽出条件_選択店舗 "
	xSql = xSql & " WHERE 作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "   AND AspitID  = '" & CStr(Session("AspitId")) & "'"

    objConn.Execute xSql

    If err <> 0 Then
	'エラー時、ログ出力
	    Call csOutputLogTxt(err.number, "afInsertSelectTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
	    Call asMakeErrorHtml()
	    Exit Function
    End If
	
    '登録実行
	xSql =""
	xSql = xSql & "INSERT INTO W_バッチ連携抽出条件_選択店舗 "
	xSql = xSql & "     ( 作成日時"
	xSql = xSql & "     , AspitID"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     ) "
	If CStr(SESSION("wk_ComType")) = CON_TENPO Then
		xSql = xSql & " VALUES ("
		xSql = xSql & "  '" & apstrCreateDate & "'"
		xSql = xSql & ", '" & CStr(Session("AspitId")) & "'"
		xSql = xSql & ", " & SESSION("wk_ComCD")
		xSql = xSql & ", " & SESSION("wk_BrcCD")
		xSql = xSql & " )"
	Else
		xSql = xSql & "SELECT '" & apstrCreateDate & "'"
		xSql = xSql & "     , '" & CStr(Session("AspitId")) & "'"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , 店舗CD"
		xSql = xSql & "  FROM (" & cfGetSelectedTenpoSubQuery(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", aplngSelKigyoCd, apstrSelTenpoIdx)
		xSql = xSql & "       ) TMP_店舗"
	End If

	objConn.Execute xSql, xCnt

	If err <> 0 Then
	'エラー時、ログ出力
		Call csOutputLogTxt(err.number, "afInsertSelectTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Call asMakeErrorHtml()
		Exit Function
	End If
	If xCnt = 0 Then
		Call asMakeErrorHtml()
		Exit Function
	End If

	afInsertSelectTenpo = True
End Function

Function afExecutePreProcedure_ShiireShuuyaku(Date)
'************************************************************************
'* 関数名     : Function afExecutePreProcedure_ShiireShuuyaku
'* 機能概要   : 事前プロシージャ実行（仕入伝票集約）
'* 引数       : 無し
'* 戻り値     : True:正常時、False:異常時
'* 備考       : 
'* 更新履歴   : Rev 21.5.24 新規作成 by 倉元
'************************************************************************
	Dim xCnt
	Dim xSql

	afExecutePreProcedure_ShiireShuuyaku = False
	
'On Error Resume Next

'プロシージャを実行
	xSql = ""
	xSql = xSql & "EXEC [dbo].[PS_仕入伝票_集約参照_合算データ作成] "
	xSql = xSql & " @CreateDateTime='" & apstrCreateDate & "'"
	xSql = xSql & ",@AspitId='" & CStr(Session("AspitId")) & "'"
    xSql = xSql & ",@JyokenDateKbn=1"
    If Date = "0" Then
	    xSql = xSql & ",@JyokenDate='" & apstrDateF & apstrDateT & "'"
	Else
	    xSql = xSql & ",@JyokenDate='" & Date & "'"
	End If
	xSql = xSql & ",@JyokenGetsudo=''"
	xSql = xSql & ",@TargetKbn=1"
	'クエリ実行
	objConn.execute xSql, xCnt
	'DBエラー発生時処理
	If err<>0 Then
		apstrMessage = MSG_ERR001
		apstrDetail = "afExecutePreProcedure_ShiireShuuyaku(crw.asp):" & err.Description & "【SQL】" & xSql
		Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
		Exit Function
	End If
	
	afExecutePreProcedure_ShiireShuuyaku = True
	
End Function

Function afGetMeisaiTenpoList()
'************************************************************************
'*	関数名			: Function afGetMeisaiTenpoList()
'*	機能概要		: 明細店舗ﾘｽﾄ用ﾃﾞｰﾀ取得
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.8.11 新規作成 by 神田
'*                  : Rev 15.4.16 [SVA_店舗別日次予実表]に[ｻｰﾊﾞｰ名]の項目追加  by 森川
'************************************************************************
Dim xSql
Dim xIdx
Dim xExistFlg

    Call csMonitorLog("crw.asp", "afGetMeisaiTenpoList1")

	afGetMeisaiTenpoList = False

	xSql = ""
	xSql = xSql & " SELECT RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 5) AS 店舗CD"
	xSql = xSql & "        ,CASE WHEN 店舗CD = 99999 THEN '★総合計★' ELSE 店舗名称 END AS 店舗名称"
	xSql = xSql & "        ,CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE 企業CD END AS SORT企業CD"
	xSql = xSql & "   FROM SVA_店舗別日次予実表"
	xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "    AND 作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "    AND ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
	If Cstr(apintSyuturyoku) = "1" Then
		'出力内容で「総合計」を選択した場合
		xSql = xSql & "    AND 店舗CD = 99999"
		Call csMonitorLog("crw.asp", "afInsertSumData2")
	ElseIf apblnFlgOutputSum = True Then
		'出力内容で「店舗明細+総合計」を選択した場合
		'　総合計ﾃﾞｰﾀをはずす
		xSql = xSql & "    AND 店舗CD <> 99999"
		Call csMonitorLog("crw.asp", "afInsertSumData3")
	End If
	xSql = xSql & "  GROUP BY 企業CD,店舗CD,店舗名称"
	'帳票と同じ順番で表示
	xSql = xSql & "  ORDER BY SORT企業CD"
	Call csSQLMonitorLog("crw.asp", "afGetMeisaiTenpoList", xSql, Nothing)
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
		aplngMeisaiTenpoCnt = aplngMeisaiTenpoCnt + 1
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


Function afGetMeisaiData()
'************************************************************************
'*	関数名			: Function afGetMeisaiData()
'*	機能概要		: 明細表示用ﾃﾞｰﾀ取得
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.8.11 新規作成 by 神田
'*  				: Rev 13.1.24  No.12_043 虎コーポレーション 出力種類のパターン追加 by 吉村
'*                  : Rev 15.4.16  対象期間の日付範囲指定を追加,[SVA_店舗別日次予実表]に[ｻｰﾊﾞｰ名]の項目追加  by 森川
'************************************************************************
Dim xSql
Dim xCnt

    Call csMonitorLog("crw.asp", "afGetMeisaiData1")

	afGetMeisaiData = False

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "  CASE WHEN (店舗CD = 99999 AND " & aplngSelKigyoCd & " = 0) THEN '' ELSE ISNULL(M_企業.企業略称,'') END AS 企業名称"
	xSql = xSql & " ,週計ﾌﾗｸﾞ"
	xSql = xSql & " ,月計ﾌﾗｸﾞ"
	xSql = xSql & " ,表示日付"
	xSql = xSql & " ,曜日"
	xSql = xSql & " ,天候"
	xSql = xSql & " ,ISNULL(予算金額,0) AS 予算金額"
	xSql = xSql & " ,ISNULL(予算累計金額,0) AS 予算累計金額"
	xSql = xSql & " ,ISNULL(実績金額,0) AS 実績金額"
	xSql = xSql & " ,ISNULL(実績累計金額,0) AS 実績累計金額"
	xSql = xSql & " ,ISNULL(前年実績金額,0) AS 前年実績金額"
	xSql = xSql & " ,ISNULL(前年実績累計金額,0) AS 前年実績累計金額"
	xSql = xSql & " ,ISNULL(売上予算比,0) AS 売上予算比"
	xSql = xSql & " ,ISNULL(売上前年比,0) AS 売上前年比"
	xSql = xSql & " ,ISNULL(予算社員労働時間,0) AS 予算社員労働時間"
	xSql = xSql & " ,ISNULL(予算PA労働時間,0) AS 予算PA労働時間"
	xSql = xSql & " ,ISNULL(予算労働時間日計,0) AS 予算労働時間日計"
	xSql = xSql & " ,ISNULL(予算労働時間累計,0) AS 予算労働時間累計"
	xSql = xSql & " ,ISNULL(実績社員労働時間,0) AS 実績社員労働時間"
	xSql = xSql & " ,ISNULL(実績PA労働時間,0) AS 実績PA労働時間"
	xSql = xSql & " ,ISNULL(実績労働時間日計,0) AS 実績労働時間日計"
	xSql = xSql & " ,ISNULL(実績労働時間累計,0) AS 実績労働時間累計"
	xSql = xSql & " ,ISNULL(時間差異,0) AS 時間差異"
	xSql = xSql & " ,ISNULL(予算人時売上高日計,0) AS 予算人時売上高日計"
	xSql = xSql & " ,ISNULL(予算人時売上高累計,0) AS 予算人時売上高累計"
	xSql = xSql & " ,ISNULL(実績人時売上高日計,0) AS 実績人時売上高日計"
	xSql = xSql & " ,ISNULL(実績人時売上高累計,0) AS 実績人時売上高累計"
	xSql = xSql & " ,ISNULL(人時差異,0) AS 人時差異"
	xSql = xSql & " ,ISNULL(仕入金額,0) AS 仕入金額"
	xSql = xSql & " ,ISNULL(仕入率,0) AS 仕入率"
	xSql = xSql & " ,ISNULL(実績客数,0) AS 実績客数"
	xSql = xSql & " ,ISNULL(実績客単価,0) AS 実績客単価"
	xSql = xSql & " ,売上日"
	xSql = xSql & " ,前年売上日"
	xSql = xSql & " ,対象日"
	xSql = xSql & " ,開始日"
	xSql = xSql & " ,終了日"
	If apintPrintType = 1 Or apintPrintType = 2 then
		xSql = xSql & " ,売上差異"
		xSql = xSql & " ,前年実績差異"
		xSql = xSql & " ,予算客数"
		xSql = xSql & " ,予算客単価"
		xSql = xSql & " ,差異客数"
		xSql = xSql & " ,差異客単価"
		xSql = xSql & " ,棚卸金額"
		xSql = xSql & " ,累計原価金額"
		xSql = xSql & " ,累計原価率"
		xSql = xSql & " ,前月末棚卸日"
		xSql = xSql & " ,前月末棚卸金額"
		xSql = xSql & " ,前週末棚卸金額"
		Call csMonitorLog("crw.asp", "afGetMeisaiData2")
	End If
	xSql = xSql & "   FROM SVA_店舗別日次予実表"
	xSql = xSql & "   LEFT JOIN M_企業"
	If aplngSelKigyoCd <> 0 Then
		xSql = xSql & "     ON M_企業.企業CD = " & aplngSelKigyoCd
		Call csMonitorLog("crw.asp", "afGetMeisaiData3")
	Else
		xSql = xSql & "     ON SVA_店舗別日次予実表.企業CD = M_企業.企業CD"
		Call csMonitorLog("crw.asp", "afGetMeisaiData4")
	End If
	xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "    AND 作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "    AND ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
	If Cstr(apintSyuturyoku) <> "1" Then
		'表示内容で「明細」「明細+総合計」を選択した場合
		xSql = xSql & "    AND SVA_店舗別日次予実表.企業CD = " & Clng(Left(apstrMeisaiTenpoCd,8))
		xSql = xSql & "    AND 店舗CD = " & Clng(Right(apstrMeisaiTenpoCd,5))
		Call csMonitorLog("crw.asp", "afGetMeisaiData5")
	Else
		'表示内容で「総合計」を選択した場合
		xSql = xSql & "    AND 店舗CD = 99999"
		Call csMonitorLog("crw.asp", "afGetMeisaiData6")
	End If
	
	If apintPrintType = 0 Or apintPrintType = 2 then
	    '日次予実表
		xSql = xSql & "   AND ((SVA_店舗別日次予実表.売上日 >= SVA_店舗別日次予実表.開始日 "
		xSql = xSql & "         AND   SVA_店舗別日次予実表.売上日 <= SVA_店舗別日次予実表.終了日) "
		xSql = xSql & "       OR SVA_店舗別日次予実表.週計ﾌﾗｸﾞ = 1  "
		xSql = xSql & "       OR SVA_店舗別日次予実表.月計ﾌﾗｸﾞ = 1 ) "
		xSql = xSql & " ORDER BY SVA_店舗別日次予実表.企業CD,店舗CD,週計ﾌﾗｸﾞ,月計ﾌﾗｸﾞ,売上日 "
		Call csMonitorLog("crw.asp", "afGetMeisaiData7")
	Else
	    '年間・月次予実表
		xSql = xSql & "   AND (LEFT(SVA_店舗別日次予実表.売上日,7) >= LEFT(SVA_店舗別日次予実表.開始日,7) "
		xSql = xSql & "   AND  LEFT(SVA_店舗別日次予実表.売上日,7) <= LEFT(SVA_店舗別日次予実表.終了日,7)) "
		xSql = xSql & " ORDER BY SVA_店舗別日次予実表.企業CD,店舗CD,売上日 "
		Call csMonitorLog("crw.asp", "afGetMeisaiData8")
	End If
	Call csSQLMonitorLog("crw.asp", "afGetMeisaiData", xSql, Nothing)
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


Sub asCreateHtml_Jouken()
'************************************************************************
'*	関数名			: Sub asCreateHtml_Jouken()
'*	機能概要		: 検索条件HTML作成
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.8.11 新規作成 by 神田
'*                  : Rev 15.4.16  対象期間の日付範囲指定を追加  by 森川
'************************************************************************
Dim xHyoujiJouken
Dim xShuukeiKubun
Dim xUriageKingaku
Dim xKigyoTitle

	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, apstrCreateDate)
	End If
	
	'ﾀｲﾄﾙ設定(表示条件)
	Select Case Cstr(apintUriageKbn)
		Case "1"
			xHyoujiJouken = "純売上(税込)"
		Case "2"
			xHyoujiJouken = "純売上(税抜)"
		Case "3"
			xHyoujiJouken = "総売上(税込)"
		Case "4"
			xHyoujiJouken = "総売上(税抜)"
	End Select
	
	'ﾀｲﾄﾙ設定(週計区分)
	Select Case Cstr(apintWeekKbn)
		Case "0"
			xShuukeiKubun = "週初日"
		Case "1"
			xShuukeiKubun = "月初"
	End Select
	
	'ﾀｲﾄﾙ設定(金額表示区分)
	Select Case Cstr(apintKingakuKbn)
		Case "0"
			xUriageKingaku = "本部仕入金額"
		Case "1"
			xUriageKingaku = "店舗仕入金額"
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

	If aplngMeisaiTenpoCnt > 1 Then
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
<%
	End If
%>

<!-- 検索条件 -->
<div class="divMeisaiFrame">
<table>
	<tr>
		<td width="100px" nowrap>対象日</td>
		<td>：&nbsp;&nbsp;</td>
		<td id="taishoubi"></td>
		<td width="40px">&nbsp;</td>
		<td width="80px" nowrap>表示条件</td>
		<td>：&nbsp;&nbsp;<%=xHyoujiJouken%></td>
	</tr>
	<tr>
		<td width="100px" nowrap>前年実績対象日</td>
		<td>：&nbsp;&nbsp;</td>
		<td id="taishoubi_past"></td>
		<%
			If apintPrintType = 0 Or apintPrintType = 2 Then
		%>
		<td width="40px">&nbsp;</td>
		<td width="80px" nowrap>週計区分</td>
		<td>：&nbsp;&nbsp;<%=xShuukeiKubun%></td>
		<%
			Else
				If cfTryCInt(Request("hidShowKinKubun"), 0) = 1 Then
		%>
		<td width="40px">&nbsp;</td>
		<td width="90px" nowrap>金額表示区分</td>
		<td>：&nbsp;&nbsp;<%=xUriageKingaku%></td>
		<%
				End If
			End If
		%>
	</tr>
	<%
		Select Case Cstr(Session("PROCID"))
		Case P_CON_SEE , P_CON_SOR
			'ｼﾞｰ・ｻﾞｰ
    %>
	<tr>
		<td width="100px"><%= xKigyoTitle %></td>
		<td>：&nbsp;&nbsp;</td>
		<td id="kigyoumei"></td>
		<%
			If (apintPrintType = 0 Or apintPrintType = 2) And cfTryCInt(Request("hidShowKinKubun"), 0) = 1 Then
		%>
		<td width="40px">&nbsp;</td>
		<td width="90px" nowrap>金額表示区分</td>
		<td>：&nbsp;&nbsp;<%=xUriageKingaku%></td>
		<%
			End If
		%>
	</tr>
	<tr>
		<td nowrap>店舗名</td>
		<td>：&nbsp;&nbsp;</td>
		<td colspan="3">
			<select id="selTenpo_meisai" class="sel_MeisaiTenpo">
			<%
				Call csMakeTblList(apstrMeisaiTenpoList, aplngMeisaiTenpoCnt, 0, 1, Null)
			%>
			</select>
		</td>
	</tr>
	<%
		Case Else
			If Cstr(Session("wk_ComType")) <> CON_TENPO Then
				'本部・SVR
	%>
	<tr>
		<td nowrap>店舗名</td>
		<td>：&nbsp;&nbsp;</td>
		<td>
			<select id="selTenpo_meisai" class="sel_MeisaiTenpo">
			<%
				Call csMakeTblList(apstrMeisaiTenpoList, aplngMeisaiTenpoCnt, 0, 1, Null)
			%>
			</select>
		</td>
		<%
				If (apintPrintType = 0 Or apintPrintType = 2) And cfTryCInt(Request("hidShowKinKubun"), 0) = 1 Then
		%>
		<td width="40px">&nbsp;</td>
		<td width="90px" nowrap>金額表示区分</td>
		<td>：&nbsp;&nbsp;<%=xUriageKingaku%></td>
		<%
				End If
		%>
	</tr>
	<%
			Else
				'店舗
				If (apintPrintType = 0 Or apintPrintType = 2) And cfTryCInt(Request("hidShowKinKubun"), 0) = 1 Then
	%>
	<tr>
		<td>&nbsp;</td>
		<td>&nbsp;</td>
		<td>&nbsp;</td>
		<td width="40px">&nbsp;</td>
		<td width="90px" nowrap>金額表示区分</td>
		<td>：&nbsp;&nbsp;<%=xUriageKingaku%></td>
	</tr>
	<%
				End If
	%>
	<input type="hidden" id="selTenpo_meisai" value="<%= cfZeroFmt(Clng(aplngLogonKigyoCd),8) & cfZeroFmt(Clng(apstrTenpoCd),5) %>">
	<%
		End If
	End Select
%>
</table>
</div>

<!-- PDF出力ﾎﾞﾀﾝ表示 -->
<br>
<table style="margin-bottom:10px;">
	<tr>
<%
	If aplngMeisaiTenpoCnt > 1 Then
		%>
		<td>
			<img src="<%=G_CON_IMG_BTN_ALLDATA_PDF%>" class="img_button" id="btnPDFAll" alt="全店舗PDF出力"/>
		</td>
		<td>
			<img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button" id="btnPDFSELECT" alt="選択店舗PDF出力"/>
		</td>
<%
	Else
%>
		<td>
			<img src="<%=G_CON_IMG_BTN_DATA_PDF%>" class="img_button" id="btnPDFSELECT" alt="PDF出力"/>
		</td>
<%
	End If
%>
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
            $("#divMeisaiForPDF").load("../tar280/crw.asp"
				, {
				processing		: <%= P_CON_PHASE_PDFALL %>
				,selKigyo       : <%= aplngSelKigyoCd %>
				,SessionID      : "<%= apstrSessionID %>"
				,CreateDate		: "<%= apstrCreateDate %>"
				,rdoPrintType   : <%= apintPrintType %>
				,rdoUriage      : <%= apintUriageKbn %>
				,rdoWeekKbn     : <%= apintWeekKbn %>
				,rdoShuturyoku  : <%= apintSyuturyoku %>
				,TaisyoYearFrom : "<%= apintYear %>"
				,TaisyoMonthFrom: "<%= apintMonth %>"
				,hidOutputRatioFlg : <%= apintOutputRatioFlg %>
				,rdoKingakuKbn  : <%= apintKingakuKbn %>
				,rdoKikan       : <%=apintKikanShiteiKbn %>
				,hidPage		: csGetCookie('hidPage')
				,hidDate		: csGetCookie('hidDate')
				,hidTime		: csGetCookie('hidTime')
				}
			, function(text, status) {
				asExecute_CallBack(text, status);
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
            $("#divMeisaiForPDF").load("../tar280/crw.asp"
				, {
				processing		: <%= P_CON_PHASE_PDFSELECT %>
				,selKigyo       : <%= aplngSelKigyoCd %>
				,selMeisaiTenpo : jTenpoCD
				,SessionID      : "<%= apstrSessionID %>"
				,CreateDate		: "<%= apstrCreateDate %>"
				,rdoPrintType   : <%= apintPrintType %>
				,rdoUriage      : <%= apintUriageKbn %>
				,rdoWeekKbn     : <%= apintWeekKbn %>
				,rdoShuturyoku  : <%= apintSyuturyoku %>
				,TaisyoYearFrom : "<%= apintYear %>"
				,TaisyoMonthFrom: "<%= apintMonth %>"
				,hidOutputRatioFlg : <%= apintOutputRatioFlg %>
				,rdoKingakuKbn  : <%= apintKingakuKbn %>
				,rdoKikan       : <%=apintKikanShiteiKbn %>
				,hidPage		: csGetCookie('hidPage')
				,hidDate		: csGetCookie('hidDate')
				,hidTime		: csGetCookie('hidTime')
				}
			, function(text, status) {
				asExecute_CallBack(text, status);
			})
        });
        
        //各ﾎﾞﾀﾝ押下時処理↑↑↑↑↑↑↑↑
    })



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
	$("#divMeisai_meisai").load("../tar280/crw.asp"
		, {
		processing      : <%= P_CON_PHASE_CHANGEPAGE %>
		,selKigyo       : <%= aplngSelKigyoCd %>
		,selMeisaiTenpo : jTenpoCD
		,SessionID      : "<%= apstrSessionID %>"
		,CreateDate		: "<%= apstrCreateDate %>"
		,rdoPrintType   : <%= apintPrintType %>
		,rdoUriage      : <%= apintUriageKbn %>
		,rdoWeekKbn     : <%= apintWeekKbn %>
		,rdoShuturyoku  : <%= apintSyuturyoku %>
		,TaisyoYearFrom : "<%= apintYear %>"
		,TaisyoMonthFrom: "<%= apintMonth %>"
		,hidOutputRatioFlg : <%= apintOutputRatioFlg %>
		,rdoKingakuKbn  : <%= apintKingakuKbn %>
		,rdoKikan       : <%=apintKikanShiteiKbn %>
		}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)){
	 		if (text.indexOf("<%= MSG_ERR018 %>") == -1){
	 		//明細表示
	 		    var xShowDetailBtnFlg = ($("#hidDispDetailFlg").val()=="1");
	            asShowCommandButton(xShowDetailBtnFlg);
	 			$("#btnPDFAll").show();
	 			$("#btnPDFSELECT").show();
	 			$("#taishoubi").css('width','');
	 		}else{
	 		//総合計無し
				asShowCommandButton(false);
	 			$("#btnPDFAll").show();
	 			$("#btnPDFSELECT").hide();
				$("#taishoubi").text('');
				$("#taishoubi_past").text('');
				$("#kigyoumei").text('');
				$("#taishoubi").css('width','250px');
	 		}
	 		asjControlButtondisplay();
		}
	})
}

</script>
<%
End Sub


Sub asMakeDrillDownJavaScript()
'************************************************************************
'*	関数名			: Sub asMakeDrillDownJavaScript()
'*	機能概要		: DrillDown用関数の作成
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.8.11 新規作成 by 神田
'*  				: Rev 13.1.24  No.12_043 虎コーポレーション 出力種類のパターン追加 by 吉村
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
var jRdoDateJyoken;
var jCheckBox;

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
	
	jRdoDateJyoken = <% = cfIIf(apintPrintType = 0 Or apintPrintType = 2, 2, 1) %>;
	jMonth = '<% = cfIIf(apintPrintType = 0 Or apintPrintType = 2, apintMonth, apstrKessanM) %>';
	jCheckBox = <% = cfIIf(apintOutputRatio = 1, "true", "false") %>;

	jBackFlg     = document.frmKensaku.hidBackflg.value;
    jCookieCount = document.frmKensaku.hidCookieCount.value;

	//検索条件
	kensakudata['KigyoCd']          = '<%= xKigyoCd %>'	//企業名
	kensakudata['TenpoCd']          = '<%= apstrSelTenpoIdx %>'	    //店舗名
	kensakudata['rdoPrintType']     = <%= apintPrintType %>		    //帳票種類(0:日次予実表(パターン1) , 2:日次予実表(パターン2) , 1:年間・月次予実表)
	kensakudata['rdoDateJyoken']    = jRdoDateJyoken			    //出力種類(年度月度日ラジオ)
	kensakudata['chkYosanZennenHi'] = jCheckBox;				    //出力種類(ﾁｪｯｸﾎﾞｯｸｽ)
	kensakudata['rdoWeekKbn']       =  <%= apintWeekKbn %>		    //週計区分(0:週初日 , 1:月初)
	kensakudata['rdoDayWeek']       = '<%= apintZennenTaihiKbn %>'	//前年対比(同日・同曜日)
	kensakudata['selFromYear']      = '<%= apintYear %>'		    //対象期間(年)
	kensakudata['selFromMonth']     = jMonth					    //対象期間(月)
	kensakudata['selFromDay']       = '01'						    //対象期間(日)
	kensakudata['selToYear']        = '<%= apintYear %>'
    kensakudata['selToMonth']       = jMonth
    kensakudata['selToDay']         = '01'
    kensakudata['rdoDateKikan']     = '1'						//表示期間単日範囲ラジオ(1：単日指定で固定)
	kensakudata['rdoUriage']        = '<%= apintUriageKbn %>'	//表示条件(総売・純売)
	kensakudata['rdoShuturyoku']    = '<%= apintSyuturyoku %>'	//出力内容
	kensakudata['rdoKingakuKbn']    =  <%= apintKingakuKbn %>	//金額表示区分(0:本部仕入金額 , 1:店舗仕入金額)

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


Sub asCreateHtml_NichijiMeisai(ByVal vPattern)
'************************************************************************
'*	関数名			: Sub asCreateHtml_NichijiMeisai()
'*	機能概要		: 明細画面のHTML作成(日次予実表)
'*	引数			: ByVal vPattern：1:パターン1、2:パターン2
'*	備考			:
'*	更新履歴		: Rev 11.8.11 新規作成 by 神田
'*  				: Rev 13.1.24  No.12_043 虎コーポレーション 出力種類のパターン追加 by 吉村
'*                  : Rev 15.4.16  対象期間の日付範囲指定を追加  by 森川
'************************************************************************
Dim xIdx
Dim xIndex
Dim xTaishoubi
Dim xTaishoubiPast
Dim xKeiName
Dim xDate
Dim xSpan   '※日付範囲指定時の前年対象期間算出用
Dim xWeekFlg
%>
<br>
<!-- 明細 -->
<table class="tbl_radius tbl_shadow tbl_center tableMeisai" width="1130px" style="margin:5px;">

<%	'ﾃｰﾌﾞﾙ横幅の設定
	Call asSetTableWidth(vPattern, 0, 0)
%>
	<tbody>
<%For xIdx = 0 To Ubound(apstrMeisaiData,2)
	xWeekFlg = CStr(Trim(apstrMeisaiData(P_CON_WA_WEEK_FLG,xIdx)))
	If Cstr(Trim(apstrMeisaiData(P_CON_WA_MONTH_FLG,xIdx))) <> "1" Then%>
		<tr>
		<%If xWeekFlg <> "1" Then%>
			<td class="cell_center" width="25px" nowrap><%= Cint(apstrMeisaiData(P_CON_WA_DISP_DATE,xIdx)) %></td>								<%'売上日%>
			<td class="cell_center" width="25px" nowrap><%= WeekDayName(apstrMeisaiData(P_CON_WA_WEEK_DAY,xIdx) , True) %></td>					<%'曜日%>
			<td class="cell_center" width="25px" nowrap><%= afSetWeather(Trim(apstrMeisaiData(P_CON_WA_WEATHER,xIdx))) %></td>					<%'天候%>
		<%Else%>
			<td class="cell_center" width="75px" nowrap style="padding:0px;"><%= apstrMeisaiData(P_CON_WA_DISP_DATE,xIdx) %></td>				<%'売上日%>
		<%End If%>
		<!-- 売上高管理 -->
			<!-- 予算 -->
			<td class="cell_right" width="90px" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_KIN,xIdx),0,-1,0,-1) %></td>				<%'予算金額%>
			<td class="cell_right" width="90px" nowrap><%= afFormatRuikei(apstrMeisaiData(P_CON_WA_YOSAN_RUI_KIN,xIdx), 0, xWeekFlg) %></td>	<%'予算累計金額%>
			<!-- 実績 -->
			<td class="cell_right" width="90px" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_KIN,xIdx),0,-1,0,-1) %></td>			<%'実績金額%>
			<td class="cell_right" width="90px" nowrap><%= afFormatRuikei(apstrMeisaiData(P_CON_WA_JISSEKI_RUI_KIN,xIdx), 0, xWeekFlg) %></td>	<%'実績累計金額%>
			<% If vPattern = 2 Then %>
			<!-- 売上差異 -->
			<td class="cell_right" width="90px" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_SAI_KIN,xIdx),0,-1,0,-1) %></td>				<%'売上差異%>
			<% End If %>
			<!-- 前年実績 -->
			<td class="cell_right" width="90px" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_KIN,xIdx),0,-1,0,-1) %></td>				<%'前年実績金額%>
			<td class="cell_right" width="90px" nowrap><%= afFormatRuikei(apstrMeisaiData(P_CON_WA_PAST_RUI_KIN,xIdx), 0, xWeekFlg) %></td>		<%'前年実績累計金額%>
			<% If vPattern = 2 Then %>
			<!-- 前年実績差異 -->
			<td class="cell_right" width="90px" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_SAI_KIN,xIdx),0,-1,0,-1) %></td>			<%'前年実績差異%>
			<% End If %>
			<!-- 比 -->
			<td class="cell_right" width="70px" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_HI,xIdx),1,-1,0,-1) %></td>				<%'売上予算比%>
			<td class="cell_right" width="70px" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_HI,xIdx),1,-1,0,-1) %></td>				<%'売上前年比%>
		<!-- 労働時間管理 -->
			<!-- 予算 -->
			<td class="cell_right" width="70px" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_TIME,xIdx),1,-1,0,-1) %></td>			<%'予算社員労働時間%>
			<td class="cell_right" width="70px" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_PA_TIME,xIdx),1,-1,0,-1) %></td>			<%'予算PA労働時間%>
			<td class="cell_right" width="70px" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_TIME_KEI,xIdx),1,-1,0,-1) %></td>		<%'予算労働時間日計%>
			<td class="cell_right" width="70px" nowrap><%= afFormatRuikei(apstrMeisaiData(P_CON_WA_YOSAN_TIME_RUI,xIdx), 1, xWeekFlg) %></td>	<%'予算労働時間累計%>
			<!-- 実績 -->
			<td class="cell_right" width="70px" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_TIME,xIdx),1,-1,0,-1) %></td>			<%'実績社員労働時間%>
			<td class="cell_right" width="70px" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_PA_TIME,xIdx),1,-1,0,-1) %></td>		<%'実績PA労働時間%>
			<td class="cell_right" width="70px" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_TIME_KEI,xIdx),1,-1,0,-1) %></td>		<%'実績労働時間日計%>
			<td class="cell_right" width="70px" nowrap><%= afFormatRuikei(apstrMeisaiData(P_CON_WA_JISSEKI_TIME_RUI,xIdx), 1, xWeekFlg) %></td>	<%'実績労働時間累計%>
			<!-- 差異 -->
			<td class="cell_right" width="70px" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_TIME_SAI,xIdx),1,-1,0,-1) %></td>				<%'時間差異%>
		<!-- 人時売上高管理 -->
			<!-- 予算 -->
			<td class="cell_right" width="70px" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_URI_KEI,xIdx),0,-1,0,-1) %></td>			<%'予算人時売上高日計%>
			<td class="cell_right" width="70px" nowrap><%= afFormatRuikei(apstrMeisaiData(P_CON_WA_YOSAN_URI_RUI,xIdx), 0, xWeekFlg) %></td>	<%'予算人時売上高累計%>
			<!-- 実績 -->
			<td class="cell_right" width="70px" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_URI_KEI,xIdx),0,-1,0,-1) %></td>		<%'実績人時売上高日計%>
			<td class="cell_right" width="70px" nowrap><%= afFormatRuikei(apstrMeisaiData(P_CON_WA_JISSEKI_URI_RUI,xIdx), 0, xWeekFlg) %></td>	<%'実績人時売上高累計%>
			<!-- 差異 -->
			<td class="cell_right" width="70px" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_JINJI_SAI,xIdx),0,-1,0,-1) %></td>				<%'人時差異%>
		<!-- 仕入管理 -->
			<td class="cell_right" width="70px" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_SHIIRE_KIN,xIdx),0,-1,0,-1) %></td>			<%'仕入金額%>
			<td class="cell_right" width="90px" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_SHIIRE_RITU,xIdx),1,-1,0,-1) %></td>			<%'仕入率%>
		<!-- 客数客単価 -->
			<% If vPattern = 2 Then %>
			<!-- 予算 -->
			<td class="cell_right" width="90px" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_KYAKU,xIdx),0,-1,0,-1) %></td>			<%'予算客数%>
			<td class="cell_right" width="90px" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_KYAKU_TANKA,xIdx),0,-1,0,-1) %></td>		<%'予算客単価%>
			<% End If %>
			<!-- 実績 -->
			<td class="cell_right" width="70px" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_KYAKU,xIdx),0,-1,0,-1) %></td>			<%'実績客数%>
			<td class="cell_right" width="70px" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_KYAKU_TANKA,xIdx),0,-1,0,-1) %></td>	<%'実績客単価%>
			<% If vPattern = 2 Then %>
			<!-- 差異 -->
			<td class="cell_right" width="90px" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_SAI_KYAKU,xIdx),0,-1,0,-1) %></td>				<%'差異客数%>
			<td class="cell_right" width="90px" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_SAI_KYAKU_TANKA,xIdx),0,-1,0,-1) %></td>		<%'差異客単価%>
		<!-- 棚卸管理 -->
			<td class="cell_right" width="90px" nowrap><%= afFormatNumber(apstrMeisaiData(P_CON_WA_TANA_KIN,xIdx),0) %></td>					<%'棚卸金額%>
			<td class="cell_right" width="90px" nowrap><%= afFormatNumber(apstrMeisaiData(P_CON_WA_GENKA_KIN,xIdx),0) %></td>					<%'累計原価金額%>
			<td class="cell_right" width="90px" nowrap><%= afFormatNumber(apstrMeisaiData(P_CON_WA_GENKA_RITU,xIdx),1) %></td>					<%'累計原価率%>
			<% End If %>
		</tr>
<%	Else%>
	</tbody>
	<tfoot>
		<tr>
			<td class="cell_header cell_center" colspan="3" nowrap><%= apstrMeisaiData(P_CON_WA_DISP_DATE,xIdx) %></td>							<%'売上日%>
		<!-- 売上高管理 -->
			<!-- 予算 -->
			<td class="sub_cell_field cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_KIN,xIdx),0,-1,0,-1) %></td>			<%'予算金額%>
			<td class="sub_cell_field cell_right" nowrap>&nbsp;</td>																			<%'予算累計金額%>
			<!-- 実績 -->
			<td class="sub_cell_field cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_KIN,xIdx),0,-1,0,-1) %></td>			<%'実績金額%>
			<td class="sub_cell_field cell_right" nowrap>&nbsp;</td>																			<%'実績累計金額%>
			<% If vPattern = 2 Then %>
			<!-- 売上差異 -->
			<td class="sub_cell_field cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_SAI_KIN,xIdx),0,-1,0,-1) %></td>				<%'売上差異%>
			<% End If %>
			<!-- 前年実績 -->
			<td class="sub_cell_field cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_KIN,xIdx),0,-1,0,-1) %></td>			<%'前年実績金額%>
			<td class="sub_cell_field cell_right" nowrap>&nbsp;</td>																			<%'前年実績累計金額%>
			<% If vPattern = 2 Then %>
			<!-- 前年実績差異 -->
			<td class="sub_cell_field cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_SAI_KIN,xIdx),0,-1,0,-1) %></td>		<%'前年実績差異%>
			<% End If %>
			<!-- 比 -->
			<td class="sub_cell_field cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_HI,xIdx),1,-1,0,-1) %></td>			<%'売上予算比%>
			<td class="sub_cell_field cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_HI,xIdx),1,-1,0,-1) %></td>				<%'売上前年比%>
		<!-- 労働時間管理 -->
			<!-- 予算 -->
			<td class="sub_cell_field cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_TIME,xIdx),1,-1,0,-1) %></td>			<%'予算社員労働時間%>
			<td class="sub_cell_field cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_PA_TIME,xIdx),1,-1,0,-1) %></td>		<%'予算PA労働時間%>
			<td class="sub_cell_field cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_TIME_KEI,xIdx),1,-1,0,-1) %></td>		<%'予算労働時間日計%>
			<td class="sub_cell_field cell_right" nowrap>&nbsp;</td>																			<%'予算労働時間累計%>
			<!-- 実績 -->
			<td class="sub_cell_field cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_TIME,xIdx),1,-1,0,-1) %></td>		<%'実績社員労働時間%>
			<td class="sub_cell_field cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_PA_TIME,xIdx),1,-1,0,-1) %></td>		<%'実績PA労働時間%>
			<td class="sub_cell_field cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_TIME_KEI,xIdx),1,-1,0,-1) %></td>	<%'実績労働時間日計%>
			<td class="sub_cell_field cell_right" nowrap>&nbsp;</td>																			<%'実績労働時間累計%>
			<!-- 差異 -->
			<td class="sub_cell_field cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_TIME_SAI,xIdx),1,-1,0,-1) %></td>			<%'時間差異%>
		<!-- 人時売上高管理 -->
			<!-- 予算 -->
			<td class="sub_cell_field cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_URI_KEI,xIdx),0,-1,0,-1) %></td>		<%'予算人時売上高日計%>
			<td class="sub_cell_field cell_right" nowrap>&nbsp;</td>																			<%'予算人時売上高累計%>
			<!-- 実績 -->
			<td class="sub_cell_field cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_URI_KEI,xIdx),0,-1,0,-1) %></td>		<%'実績人時売上高日計%>
			<td class="sub_cell_field cell_right" nowrap>&nbsp;</td>																			<%'実績人時売上高累計%>
			<!-- 差異 -->
			<td class="sub_cell_field cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_JINJI_SAI,xIdx),0,-1,0,-1) %></td>			<%'人時差異%>
		<!-- 仕入管理 -->
			<td class="sub_cell_field cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_SHIIRE_KIN,xIdx),0,-1,0,-1) %></td>			<%'仕入金額%>
			<td class="sub_cell_field cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_SHIIRE_RITU,xIdx),1,-1,0,-1) %></td>			<%'仕入率%>
		<!-- 客数客単価 -->
			<% If vPattern = 2 Then %>
			<!-- 予算 -->
			<td class="sub_cell_field cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_KYAKU,xIdx),0,-1,0,-1) %></td>			<%'予算客数%>
			<td class="sub_cell_field cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_KYAKU_TANKA,xIdx),0,-1,0,-1) %></td>	<%'予算客単価%>
			<% End If %>
			<!-- 実績 -->
			<td class="sub_cell_field cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_KYAKU,xIdx),0,-1,0,-1) %></td>		<%'実績客数%>
			<td class="sub_cell_field cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_KYAKU_TANKA,xIdx),0,-1,0,-1) %></td>	<%'実績客単価%>
			<% If vPattern = 2 Then %>
			<!-- 差異 -->
			<td class="sub_cell_field cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_SAI_KYAKU,xIdx),0,-1,0,-1) %></td>			<%'差異客数%>
			<td class="sub_cell_field cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_SAI_KYAKU_TANKA,xIdx),0,-1,0,-1) %></td>		<%'差異客単価%>
		<!-- 棚卸管理 -->
			<td class="sub_cell_field cell_right" nowrap><%= afFormatNumber(apstrMeisaiData(P_CON_WA_TANA_KIN,xIdx),0) %></td>					<%'棚卸金額%>
			<td class="sub_cell_field cell_right" nowrap><%= afFormatNumber(apstrMeisaiData(P_CON_WA_GENKA_KIN,xIdx),0) %></td>					<%'累計原価金額%>
			<td class="sub_cell_field cell_right" nowrap><%= afFormatNumber(apstrMeisaiData(P_CON_WA_GENKA_RITU,xIdx),1) %></td>				<%'累計原価率%>
			<% End If %>
		</tr>
	</tfoot>
</table>
<label>注）経費科目は仕入実績には含まれません</label>
<br>
<br>

<label>＊売上週計＊</label>
<table class="tbl_radius tbl_shadow tbl_border tbl_center tableSubMeisai" width="1130px">

<%	'ﾃｰﾌﾞﾙ横幅の設定
	Call asSetTableWidth(vPattern, 1, xIdx+1)%>
	<thead>
	</thead>
	<tbody>
	
<%	End If
  Next%>
	</tbody>
	<tfoot>
	</tfoot>
</table>
<%If Cstr(apintOutputRatioFlg) = "1" And _
     CDate(apstrMeisaiData(P_CON_WA_START_DATE,0)) <= CDate(DateAdd("d",-1,Left(cfSetDatetime(), 10))) And _
     CDate(DateAdd("d",-1,Left(cfSetDatetime(), 10))) <= CDate(apstrMeisaiData(P_CON_WA_END_DATE,0)) Then%>
<br>
	<label>※<%= Left(DateAdd("d",-1,Left(cfSetDatetime(), 10)),4) %>年
	<%= Mid(DateAdd("d",-1,Left(cfSetDatetime(), 10)),6,2) %>月
	<%= Right(DateAdd("d",-1,Left(cfSetDatetime(), 10)),2) %>日以前の累計で予算比・前年比を算出しています</label>
<%End If%>

<%	'対象日のｾｯﾄ
	xTaishoubi = ""
	xTaishoubi = apstrMeisaiData(P_CON_WA_TAISHO_KIKAN,0)
	
	xTaishoubiPast = ""
	If apintKikanShiteiKbn = P_CON_KIKANSHITEI_GATSUDO Then
	    xTaishoubiPast = xTaishoubiPast & CStr(Clng(apintYear)-1) & "年" & CStr(apintMonth) & "月度　"
	Else
	    xTaishoubiPast = ""
	End If
	xTaishoubiPast = xTaishoubiPast & Left(apstrMeisaiData(P_CON_WA_URIAGE_DATE,0),4)-1 & "年"
	xTaishoubiPast = xTaishoubiPast & Left(apstrMeisaiData(P_CON_WA_URIAGE_PAST_DATE,0),2) & "月"
	xTaishoubiPast = xTaishoubiPast & Right(apstrMeisaiData(P_CON_WA_URIAGE_PAST_DATE,0),2) & "日"
	If apintKikanShiteiKbn = P_CON_KIKANSHITEI_GATSUDO Then
	'月度指定時→一ヶ月の終わり日を算出
	    xDate = Left(apstrMeisaiData(P_CON_WA_URIAGE_DATE,0),4)-1 & "/" & apstrMeisaiData(P_CON_WA_URIAGE_PAST_DATE,0)
	    xDate = DateAdd("m", 1, xDate)
	    xDate = DateAdd("d", -1, xDate)
	Else
	'日付範囲指定時→前年の終了日を算出
	    xDate = Left(apstrMeisaiData(P_CON_WA_URIAGE_DATE,0),4)-1 & "/" & apstrMeisaiData(P_CON_WA_URIAGE_PAST_DATE,0)
	    xSpan = cfTryCInt(Datediff("d", apstrMeisaiData(P_CON_WA_START_DATE,0), apstrMeisaiData(P_CON_WA_END_DATE,0)),0)
	    xDate = DateAdd("d", xSpan, xDate)
	End If
	xTaishoubiPast = xTaishoubiPast & " ～ "
	xTaishoubiPast = xTaishoubiPast & DatePart("yyyy",xDate) & "年"
	xTaishoubiPast = xTaishoubiPast & Right("0" & DatePart("m",xDate),2) & "月"
	xTaishoubiPast = xTaishoubiPast & Right("0" & DatePart("d",xDate),2) & "日"
%>

<script Language="JavaScript">
<!--
    $(function () {
        //明細に交互に色を付ける
		$('.tableMeisai tbody tr:even td').addClass("cell_field_odd");
		$('.tableMeisai tbody tr:odd td').addClass("cell_field_even");

		$('.tableSubMeisai tbody tr:even td').addClass("cell_field_odd");
		$('.tableSubMeisai tbody tr:odd td').addClass("cell_field_even");
		
		$("#taishoubi").text('<%=xTaishoubi%>');
		$("#taishoubi_past").text('<%=xTaishoubiPast%>');
		$("#kigyoumei").text('<%=apstrMeisaiData(P_CON_WA_KIGYO_NAME,0)%>');

		//ｽｸﾛｰﾙされないﾊﾞｸﾞ対応
		$("#divMeisai_meisai").hide();
		$("#divMeisai_meisai").show();
	})

//-->
</script>
<%
End Sub


Sub asSetTableWidth(ByVal vPattern, ByVal vFlg, ByVal vIdx)
'************************************************************************
'*	関数名			: Sub asSetTableWidth
'*	機能概要		: ﾃｰﾌﾞﾙの横幅設定HTML書き出し
'*	引数			: ByVal vPattern：1:パターン1、2:パターン2
'*					: ByVal vFlg : 0:日計　1:週計
'*					: ByVal vIdx : 前棚卸金額取得用のインデックス
'*	備考			:
'*	更新履歴		: Rev 11.8.11 新規作成 by 神田
'************************************************************************
%>
<%If Cstr(vFlg) = "0" Then%>
	<col width="25px" nowrap /><%'売上日%>
	<col width="25px" nowrap /><%'曜日%>
	<col width="25px" nowrap /><%'天候%>
<%Else%>
	<col width="75px" nowrap /><%'週計%>
<%End If%>
<!-- 売上高管理 -->
	<!-- 予算 -->
	<col width="90px" nowrap /><%'予算金額%>
	<col width="90px" nowrap /><%'予算累計金額%>
	<!-- 実績 -->
	<col width="90px" nowrap /><%'実績金額%>
	<col width="90px" nowrap /><%'実績累計金額%>
	<% If vPattern = 2 Then %>
	<!-- 売上差異 -->
	<col width="90px" nowrap /><%'売上差異%>
	<% End If %>
	<!-- 前年実績 -->
	<col width="90px" nowrap /><%'前年実績金額%>
	<col width="90px" nowrap /><%'前年実績累計金額%>
	<% If vPattern = 2 Then %>
	<!-- 前年実績差異 -->
	<col width="90px" nowrap /><%'前年実績差異%>
	<% End If %>
	<!-- 比 -->
	<col width="70px" nowrap /><%'売上予算比%>
	<col width="70px" nowrap /><%'売上前年比%>
<!-- 労働時間管理 -->
	<!-- 予算 -->
	<col width="70px" nowrap /><%'予算社員労働時間%>
	<col width="70px" nowrap /><%'予算PA労働時間%>
	<col width="70px" nowrap /><%'予算労働時間日計%>
	<col width="70px" nowrap /><%'予算労働時間累計%>
	<!-- 実績 -->
	<col width="70px" nowrap /><%'実績社員労働時間%>
	<col width="70px" nowrap /><%'実績PA労働時間%>
	<col width="70px" nowrap /><%'実績労働時間日計%>
	<col width="70px" nowrap /><%'実績労働時間累計%>
	<!-- 差異 -->
	<col width="70px" nowrap /><%'時間差異%>
<!-- 人時売上高管理 -->
	<!-- 予算 -->
	<col width="70px" nowrap /><%'予算人時売上高日計%>
	<col width="70px" nowrap /><%'予算人時売上高累計%>
	<!-- 実績 -->
	<col width="70px" nowrap /><%'実績人時売上高日計%>
	<col width="70px" nowrap /><%'実績人時売上高累計%>
	<!-- 差異 -->
	<col width="70px" nowrap /><%'人時差異%>
<!-- 仕入管理 -->
	<col width="70px" nowrap /><%'仕入金額%>
	<col width="90px" nowrap /><%'仕入率%>
<!-- 客数客単価 -->
	<% If vPattern = 2 Then %>
	<!-- 予算 -->
	<col width="70px" nowrap /><%'予算客数%>
	<col width="70px" nowrap /><%'予算客単価%>
	<% End If %>
	<!-- 実績 -->
	<col width="70px" nowrap /><%'実績客数%>
	<col width="70px" nowrap /><%'実績客単価%>
	<% If vPattern = 2 Then %>
	<!-- 差異 -->
	<col width="70px" nowrap /><%'差異客数%>
	<col width="70px" nowrap /><%'差異客単価%>
<!-- 棚卸管理 -->
	<col width="70px" nowrap /><%'棚卸金額%>
	<col width="70px" nowrap /><%'累計原価金額%>
	<col width="90px" nowrap /><%'累計原価率%>
	<% End If %>
<%
	Select Case vPattern
	Case 1 'パターン1
%>
	<thead>
		<tr>
		<%If Cstr(vFlg) = "0" Then%>
			<td class="cell_header cell_center" nowrap rowspan="4">日</td>
			<td class="cell_header cell_center" nowrap rowspan="4">曜<br>日</td>
			<td class="cell_header cell_center" nowrap rowspan="4">天<br>候</td>
		<%Else%>
			<td class="cell_header cell_center" nowrap rowspan="4">週計</td>
		<%End If%>
			<td class="cell_header cell_center" nowrap colspan="8">売上高管理</td>
			<td class="cell_header cell_center" nowrap colspan="9">労働時間管理</td>
			<td class="cell_header cell_center" nowrap colspan="5">人時売上高管理</td>
			<td class="cell_header cell_center" nowrap colspan="2">仕入管理</td>
			<td class="cell_header cell_center" nowrap colspan="2">客数客単価</td>
		</tr>
		<tr>
		<!-- 売上高管理 -->
			<td class="cell_header cell_center" nowrap colspan="2" rowspan="2">予算</td>
			<td class="cell_header cell_center" nowrap colspan="2" rowspan="2">実績</td>
			<td class="cell_header cell_center" nowrap colspan="2" rowspan="2">前年実績</td>
			<td class="cell_header cell_center" nowrap rowspan="3">予算比</td>
			<td class="cell_header cell_center" nowrap rowspan="3">前年比</td>
		<!-- 労働時間管理 -->
			<td class="cell_header cell_center" nowrap colspan="4">予算</td>
			<td class="cell_header cell_center" nowrap colspan="4">実績</td>
			<td class="cell_header cell_center" nowrap rowspan="3">時間差異</td>
		<!-- 人時売上高管理 -->
			<td class="cell_header cell_center" nowrap colspan="2">予算</td>
			<td class="cell_header cell_center" nowrap colspan="2">実績</td>
			<td class="cell_header cell_center" nowrap rowspan="3">人時差異</td>
		<!-- 仕入れ管理 -->
			<td class="cell_header cell_center" nowrap rowspan="3">仕入金額</td>
			<td class="cell_header cell_center" nowrap rowspan="3">率</td>
		<!-- 客数客単価 -->
			<td class="cell_header cell_center" nowrap rowspan="3">客数</td>
			<td class="cell_header cell_center" nowrap rowspan="3">客単価</td>
		</tr>
		<tr>
			<td class="cell_header cell_center" nowrap rowspan="2">社員</td>
			<td class="cell_header cell_center" nowrap rowspan="2">PA</td>
			<td class="cell_header cell_center" nowrap colspan="2">労働時間H</td>
			<td class="cell_header cell_center" nowrap rowspan="2">社員</td>
			<td class="cell_header cell_center" nowrap rowspan="2">PA</td>
			<td class="cell_header cell_center" nowrap colspan="2">労働時間H</td>
			<td class="cell_header cell_center" nowrap colspan="2">人時売上高</td>
			<td class="cell_header cell_center" nowrap colspan="2">人時売上高</td>
		</tr>
		<tr>
		<!-- 売上高管理 -->
			<!-- 予算 -->
			<td class="cell_header cell_center" nowrap>売上</td>
			<td class="cell_header cell_center" nowrap>累計</td>
			<!-- 実績 -->
			<td class="cell_header cell_center" nowrap>売上</td>
			<td class="cell_header cell_center" nowrap>累計</td>
			<!-- 前年実績 -->
			<td class="cell_header cell_center" nowrap>売上</td>
			<td class="cell_header cell_center" nowrap>累計</td>
		<!-- 労働時間管理 -->
		  <!-- 予算 -->
			<!-- 労働時間 -->
			<td class="cell_header cell_center" nowrap>日計</td>
			<td class="cell_header cell_center" nowrap>累計</td>
		  <!-- 実績 -->
			<!-- 労働時間 -->
			<td class="cell_header cell_center" nowrap>日計</td>
			<td class="cell_header cell_center" nowrap>累計</td>
		<!-- 人時売上高管理 -->
		  <!-- 予算 -->
			<!-- 人時売上高 -->
			<td class="cell_header cell_center" nowrap>日計</td>
			<td class="cell_header cell_center" nowrap>累計</td>
		  <!-- 実績 -->
			<!-- 人時売上高 -->
			<td class="cell_header cell_center" nowrap>日計</td>
			<td class="cell_header cell_center" nowrap>累計</td>
		</tr>
	</thead>
<%
	Case 2 'パターン2
		Dim xLblTanaKingaku
		If vFlg = 0 Then
			xLblTanaKingaku = "棚卸金額<br>()は前月末<br>"
			If IsNull(apstrMeisaiData(P_CON_WA_ZENGETSU_TANA_KIN, vIdx)) Or apstrMeisaiData(P_CON_WA_ZENGETSU_TANA_KIN, vIdx) = "" Then
				xLblTanaKingaku = xLblTanaKingaku & "(**********)"
			Else
				xLblTanaKingaku = xLblTanaKingaku & "(" & FormatNumber(apstrMeisaiData(P_CON_WA_ZENGETSU_TANA_KIN, vIdx),0,-1,0,-1) & ")"
			End If
		Else
			xLblTanaKingaku = "棚卸金額<br>()は前週末<br>"
			If IsNull(apstrMeisaiData(P_CON_WA_ZENSHU_TANA_KIN, vIdx)) Or apstrMeisaiData(P_CON_WA_ZENSHU_TANA_KIN, vIdx) = "" Then
				xLblTanaKingaku = xLblTanaKingaku & "(**********)"
			Else
				xLblTanaKingaku = xLblTanaKingaku & "(" & FormatNumber(apstrMeisaiData(P_CON_WA_ZENSHU_TANA_KIN, vIdx),0,-1,0,-1) & ")"
			End If
		End If
%>
	<thead>
		<tr>
		<%If Cstr(vFlg) = "0" Then%>
			<td class="cell_header cell_center" nowrap rowspan="4">日</td>
			<td class="cell_header cell_center" nowrap rowspan="4">曜<br>日</td>
			<td class="cell_header cell_center" nowrap rowspan="4">天<br>候</td>
		<%Else%>
			<td class="cell_header cell_center" nowrap rowspan="4">週計</td>
		<%End If%>
			<td class="cell_header cell_center" nowrap colspan="10">売上高管理</td>
			<td class="cell_header cell_center" nowrap colspan="9">労働時間管理</td>
			<td class="cell_header cell_center" nowrap colspan="5">人時売上高管理</td>
			<td class="cell_header cell_center" nowrap colspan="2">仕入管理</td>
			<td class="cell_header cell_center" nowrap colspan="6">客数客単価</td>
			<td class="cell_header cell_center" nowrap colspan="3">棚卸管理</td>
		</tr>
		<tr>
		<!-- 売上高管理 -->
			<td class="cell_header cell_center" nowrap colspan="2" rowspan="2">予算</td>
			<td class="cell_header cell_center" nowrap colspan="2" rowspan="2">実績</td>
			<td class="cell_header cell_center" nowrap rowspan="3">売上差異</td>
			<td class="cell_header cell_center" nowrap colspan="2" rowspan="2">前年実績</td>
			<td class="cell_header cell_center" nowrap rowspan="3">前年実績差異</td>
			<td class="cell_header cell_center" nowrap rowspan="3">予算比</td>
			<td class="cell_header cell_center" nowrap rowspan="3">前年比</td>
		<!-- 労働時間管理 -->
			<td class="cell_header cell_center" nowrap colspan="4">予算</td>
			<td class="cell_header cell_center" nowrap colspan="4">実績</td>
			<td class="cell_header cell_center" nowrap rowspan="3">時間差異</td>
		<!-- 人時売上高管理 -->
			<td class="cell_header cell_center" nowrap colspan="2">予算</td>
			<td class="cell_header cell_center" nowrap colspan="2">実績</td>
			<td class="cell_header cell_center" nowrap rowspan="3">人時差異</td>
		<!-- 仕入れ管理 -->
			<td class="cell_header cell_center" nowrap rowspan="3">仕入金額</td>
			<td class="cell_header cell_center" nowrap rowspan="3">率</td>
		<!-- 客数客単価 -->
			<td class="cell_header cell_center" nowrap colspan="2" rowspan="2">予算</td>
			<td class="cell_header cell_center" nowrap colspan="2" rowspan="2">実績</td>
			<td class="cell_header cell_center" nowrap colspan="2" rowspan="2">差異</td>
		<!-- 人時売上高管理 -->
			<td class="cell_header cell_center" nowrap rowspan="3"><% = xLblTanaKingaku %></td>
			<td class="cell_header cell_center" nowrap rowspan="3">累計原価金額</td>
			<td class="cell_header cell_center" nowrap rowspan="3">累計原価率</td>
		</tr>
		<tr>
			<td class="cell_header cell_center" nowrap rowspan="2">社員</td>
			<td class="cell_header cell_center" nowrap rowspan="2">PA</td>
			<td class="cell_header cell_center" nowrap colspan="2">労働時間H</td>
			<td class="cell_header cell_center" nowrap rowspan="2">社員</td>
			<td class="cell_header cell_center" nowrap rowspan="2">PA</td>
			<td class="cell_header cell_center" nowrap colspan="2">労働時間H</td>
			<td class="cell_header cell_center" nowrap colspan="2">人時売上高</td>
			<td class="cell_header cell_center" nowrap colspan="2">人時売上高</td>
		</tr>
		<tr>
		<!-- 売上高管理 -->
			<!-- 予算 -->
			<td class="cell_header cell_center" nowrap>売上</td>
			<td class="cell_header cell_center" nowrap>累計</td>
			<!-- 実績 -->
			<td class="cell_header cell_center" nowrap>売上</td>
			<td class="cell_header cell_center" nowrap>累計</td>
			<!-- 前年実績 -->
			<td class="cell_header cell_center" nowrap>売上</td>
			<td class="cell_header cell_center" nowrap>累計</td>
		<!-- 労働時間管理 -->
		  <!-- 予算 -->
			<!-- 労働時間 -->
			<td class="cell_header cell_center" nowrap>日計</td>
			<td class="cell_header cell_center" nowrap>累計</td>
		  <!-- 実績 -->
			<!-- 労働時間 -->
			<td class="cell_header cell_center" nowrap>日計</td>
			<td class="cell_header cell_center" nowrap>累計</td>
		<!-- 人時売上高管理 -->
		  <!-- 予算 -->
			<!-- 人時売上高 -->
			<td class="cell_header cell_center" nowrap>日計</td>
			<td class="cell_header cell_center" nowrap>累計</td>
		  <!-- 実績 -->
			<!-- 人時売上高 -->
			<td class="cell_header cell_center" nowrap>日計</td>
			<td class="cell_header cell_center" nowrap>累計</td>
		<!-- 客数客単価 -->
		    <!-- 予算 -->
			<td class="cell_header cell_center" nowrap>客数</td>
			<td class="cell_header cell_center" nowrap>客単価</td>
		    <!-- 実績 -->
			<td class="cell_header cell_center" nowrap>客数</td>
			<td class="cell_header cell_center" nowrap>客単価</td>
		    <!-- 差異 -->
			<td class="cell_header cell_center" nowrap>客数</td>
			<td class="cell_header cell_center" nowrap>客単価</td>
		</tr>
	</thead>
<%
	End Select
End Sub


Function afSetWeather(vWeatherCd)
'************************************************************************
'*	関数名			: Function afSetWeather()
'*	機能概要		: 天候名を取得
'*	引数			: vWeatherCd : 天候番号
'*	戻り値			: 天候名
'*	備考			:
'*	更新履歴		: Rev 11.8.11 新規作成 by 神田
'************************************************************************
Dim xWeatherName

	Select Case Cstr(vWeatherCd)
		Case "0"
			xWeatherName = "&nbsp;"
		Case "1"
			xWeatherName = "晴"
		Case "2"
			xWeatherName = "曇"
		Case "3"
			xWeatherName = "雨"
		Case "4"
			xWeatherName = "雪"
		Case Else
			xWeatherName = "他"
	End Select

	afSetWeather = xWeatherName

End Function


Function afFormatNumber(vValue,vKeta)
'************************************************************************
'*	関数名			: Function afFormatNumber()
'*	機能概要		: 数値のフォーマット処理
'*	引数			: vValue : 値
'*					: vKeta  : 小数部桁数
'*	戻り値			: フォーマット後文字列
'*	備考			:
'*	更新履歴		: Rev 13.1.24  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
	If IsNull(vValue) Or vValue = "" Then
		afFormatNumber = "&nbsp;"
	Else
		afFormatNumber = FormatNumber(vValue,vKeta,-1,0,-1)
	End If
End Function


Function afFormatRuikei(vValue,vKeta,vFlg)
'************************************************************************
'*	関数名			: Function afFormatRuikei()
'*	機能概要		: 累計のﾌｫｰﾏｯﾄ処理
'*	引数			: vValue : 累計値
'*					: vKeta  : 小数部桁数
'*					: vFlg   : 週計ﾌﾗｸﾞ
'*	戻り値			: 累計値
'*	備考			:
'*	更新履歴		: Rev 13.1.24  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
	afFormatRuikei = afSetRuikei(FormatNumber(vValue,vKeta,-1,0,-1), vFlg)
End Function


Function afSetRuikei(vValue,vFlg)
'************************************************************************
'*	関数名			: Function afSetRuikei()
'*	機能概要		: 累計のﾌｫｰﾏｯﾄ設定(数値かNullか)
'*	引数			: vValue : 累計値
'*					: vFlg   : 週計ﾌﾗｸﾞ
'*	戻り値			: 累計値
'*	備考			:
'*	更新履歴		: Rev 11.8.11 新規作成 by 神田
'************************************************************************
Dim xReturnValue

	If Cstr(vFlg) = "1" Then
		'週計
		xReturnValue = "&nbsp;"
	Else
		xReturnValue = vValue
	End If

	afSetRuikei = xReturnValue

End Function


Sub asCreateHtml_GetsujiMeisai()
'************************************************************************
'*	関数名			: Sub asCreateHtml_GetsujiMeisai()
'*	機能概要		: 明細画面のHTML作成(年間・月次予実表)
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.8.11 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xTaishoubi
Dim xTaishoubiPast
Dim xNengetuBack
Dim xDate
%>
<!-- 明細 -->
<table class="tbl_radius tbl_shadow tbl_center">
<tr>
	<td class="cell_nopadding">
	<table class="tableTitle" width="290px">
	
	<col width="115px" nowrap>
	<col width="65px" nowrap>
	<col width="80px" nowrap>
	<col width="40px" nowrap>
	
		<tr>
			<td class="cell_header cell_left" colspan="4">&nbsp;</td>
		</tr>
	<!-- 売上高管理 -->
		<tr style="vertical-align:top;">
			<td class="cell_header cell_left" nowrap rowspan="10">売上高管理</td>
			<td class="cell_header cell_left" nowrap rowspan="2">予算</td>
			<td class="cell_header cell_left" nowrap colspan="2">売上</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap colspan="2">累計</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap rowspan="2">実績</td>
			<td class="cell_header cell_left" nowrap colspan="2">売上</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap colspan="2">累計</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap colspan="3">売上差異</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap rowspan="2">前年実績</td>
			<td class="cell_header cell_left" nowrap colspan="2">売上</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap colspan="2">累計</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap colspan="3">前年実績差異</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap colspan="3">予算比</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap colspan="3">前年比</td>
		</tr>
	<!-- 労働時間管理 -->
		<tr>
			<td class="cell_header cell_left" nowrap rowspan="9">労働時間管理</td>
			<td class="cell_header cell_left" nowrap rowspan="4">予算</td>
			<td class="cell_header cell_left" nowrap colspan="2">社員</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap colspan="2">PA</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap rowspan="2">労働時間H</td>
			<td class="cell_header cell_left" nowrap>月計</td>
		</tr>
			<td class="cell_header cell_left" nowrap>累計</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap rowspan="4">実績</td>
			<td class="cell_header cell_left" nowrap colspan="2">社員</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap colspan="2">PA</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap rowspan="2">労働時間H</td>
			<td class="cell_header cell_left" nowrap>月計</td>
		</tr>
			<td class="cell_header cell_left" nowrap>累計</td>
		</tr>
		</tr>
			<td class="cell_header cell_left" nowrap colspan="3">時間差異</td>
		</tr>
	<!-- 人時売上高管理 -->
		<tr>
			<td class="cell_header cell_left" nowrap rowspan="5">人時売上高管理</td>
			<td class="cell_header cell_left" nowrap rowspan="2">予算</td>
			<td class="cell_header cell_left" nowrap rowspan="2">人時売上高</td>
			<td class="cell_header cell_left" nowrap>月計</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap>累計</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap rowspan="2">実績</td>
			<td class="cell_header cell_left" nowrap rowspan="2">人時売上高</td>
			<td class="cell_header cell_left" nowrap>月計</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap>累計</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap colspan="3">人時差異</td>
		</tr>
	<!-- 仕入管理 -->
		<tr>
			<td class="cell_header cell_left" nowrap rowspan="2">仕入管理</td>
			<td class="cell_header cell_left" nowrap colspan="3">仕入金額</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap colspan="3">率</td>
		</tr>
	<!-- 客数客単価 -->
		<tr>
			<td class="cell_header cell_left" nowrap rowspan="6">客数客単価</td>
			<td class="cell_header cell_left" nowrap rowspan="2">予算</td>
			<td class="cell_header cell_left" nowrap colspan="2">客数</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap colspan="2">客単価</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap rowspan="2">実績</td>
			<td class="cell_header cell_left" nowrap colspan="2">客数</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap colspan="2">客単価</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap rowspan="2">差異</td>
			<td class="cell_header cell_left" nowrap colspan="2">客数</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap colspan="2">客単価</td>
		</tr>
	<!-- 棚卸管理 -->
		<tr>
			<td class="cell_header cell_left" nowrap rowspan="3">棚卸管理</td>
			<td class="cell_header cell_left" nowrap colspan="3">棚卸金額</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap colspan="3">原価金額</td>
		</tr>
		<tr>
			<td class="cell_header cell_left" nowrap colspan="3">原価率</td>
		</tr>
	</table>
	</td>
	<td class="cell_nopadding">
	<table class="tableMeisai" width="1080px">
	<%For xIdx = 1 To 12%>
	<col width="90px" nowrap>
	<%Next%>
	<thead>
	<!-- 年月ﾍｯﾀﾞｰ -->
			<td class="cell_header cell_center"><%= Clng(apstrMeisaiData(P_CON_WA_DISP_DATE , 0)) %>月</td>
		<%xNengetuBack = apstrMeisaiData(P_CON_WA_DISP_DATE , 0)
		For xIdx = 1 To Ubound(apstrMeisaiData,2)
			If Clng(xNengetuBack) = 12 Then
				xNengetuBack = 1
			Else
				xNengetuBack = xNengetuBack + 1
			End If%>
			<td class="cell_header cell_center"><%= Clng(xNengetuBack) %>月</td>
		<%Next%>
	</thead>
	<tbody>
<!-- 売上高管理 -->
	<!-- 予算 -->
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'予算金額%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_KIN,xIdx),0,-1,0,-1) %></td>
		<%Next%>
		</tr>
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'予算累計金額%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_RUI_KIN,xIdx),0,-1,0,-1) %></td>
		<%Next%>
		</tr>
	<!-- 実績 -->
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'実績金額%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_KIN,xIdx),0,-1,0,-1) %></td>
		<%Next%>
		</tr>
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'実績累計金額%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_RUI_KIN,xIdx),0,-1,0,-1) %></td>
		<%Next%>
		</tr>
	<!-- 売上差異 -->
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'売上差異%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_SAI_KIN,xIdx),0,-1,0,-1) %></td>
		<%Next%>
		</tr>
	<!-- 前年実績 -->
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'前年実績金額%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_KIN,xIdx),0,-1,0,-1) %></td>
		<%Next%>
		</tr>
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'前年実績累計金額%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_RUI_KIN,xIdx),0,-1,0,-1) %></td>
		<%Next%>
		</tr>
	<!-- 前年実績差異 -->
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'前年実績差異%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_SAI_KIN,xIdx),0,-1,0,-1) %></td>
		<%Next%>
		</tr>
	<!-- 比 -->
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'売上予算比%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_HI,xIdx),1,-1,0,-1) %></td>
		<%Next%>
		</tr>
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'売上前年比%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_PAST_HI,xIdx),1,-1,0,-1) %></td>
		<%Next%>
		</tr>
<!-- 労働時間管理 -->
	<!-- 予算 -->
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'予算社員労働時間%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_TIME,xIdx),1,-1,0,-1) %></td>
		<%Next%>
		</tr>
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'予算PA労働時間%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_PA_TIME,xIdx),1,-1,0,-1) %></td>
		<%Next%>
		</tr>
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'予算労働時間日計%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_TIME_KEI,xIdx),1,-1,0,-1) %></td>
		<%Next%>
		</tr>
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'予算労働時間累計%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_TIME_RUI,xIdx),1,-1,0,-1) %></td>
		<%Next%>
		</tr>
	<!-- 実績 -->
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'実績社員労働時間%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_TIME,xIdx),1,-1,0,-1) %></td>
		<%Next%>
		</tr>
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'実績PA労働時間%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_PA_TIME,xIdx),1,-1,0,-1) %></td>
		<%Next%>
		</tr>
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'実績労働時間日計%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_TIME_KEI,xIdx),1,-1,0,-1) %></td>
		<%Next%>
		</tr>
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'実績労働時間累計%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_TIME_RUI,xIdx),1,-1,0,-1) %></td>
		<%Next%>
		</tr>
	<!-- 時間差異 -->
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'時間差異%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_TIME_SAI,xIdx),1,-1,0,-1) %></td>
		<%Next%>
		</tr>
<!-- 人時売上高管理 -->
	<!-- 予算 -->
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'予算人時売上高日計%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_URI_KEI,xIdx),0,-1,0,-1) %></td>
		<%Next%>
		</tr>
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'予算人時売上高累計%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_URI_RUI,xIdx),0,-1,0,-1) %></td>
		<%Next%>
		</tr>
	<!-- 実績 -->
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'実績人時売上高日計%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_URI_KEI,xIdx),0,-1,0,-1) %></td>
		<%Next%>
		</tr>
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'実績人時売上高累計%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_URI_RUI,xIdx),0,-1,0,-1) %></td>
		<%Next%>
		</tr>
	<!-- 差異 -->
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'人時差異%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_JINJI_SAI,xIdx),0,-1,0,-1) %></td>
		<%Next%>
		</tr>
<!-- 仕入管理 -->
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'仕入金額%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_SHIIRE_KIN,xIdx),0,-1,0,-1) %></td>
		<%Next%>
		</tr>
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'仕入率%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_SHIIRE_RITU,xIdx),1,-1,0,-1) %></td>
		<%Next%>
		</tr>
<!-- 客数客単価 -->
	<!-- 予算 -->
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'予算客数%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_KYAKU,xIdx),0,-1,0,-1) %></td>
		<%Next%>
		</tr>
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'予算客単価%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_YOSAN_KYAKU_TANKA,xIdx),0,-1,0,-1) %></td>
		<%Next%>
		</tr>
	<!-- 実績 -->
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'実績客数%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_KYAKU,xIdx),0,-1,0,-1) %></td>
		<%Next%>
		</tr>
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'実績客単価%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_JISSEKI_KYAKU_TANKA,xIdx),0,-1,0,-1) %></td>
		<%Next%>
		</tr>
	<!-- 差異 -->
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'差異客数%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_SAI_KYAKU,xIdx),0,-1,0,-1) %></td>
		<%Next%>
		</tr>
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'差異客単価%>
			<td class="cell_right" nowrap><%= FormatNumber(apstrMeisaiData(P_CON_WA_SAI_KYAKU_TANKA,xIdx),0,-1,0,-1) %></td>
		<%Next%>
		</tr>
<!-- 棚卸管理 -->
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'棚卸金額%>
			<td class="cell_right" nowrap><%= afFormatNumber(apstrMeisaiData(P_CON_WA_TANA_KIN,xIdx),0) %></td>
		<%Next%>
		</tr>
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'累計原価金額%>
			<td class="cell_right" nowrap><%= afFormatNumber(apstrMeisaiData(P_CON_WA_GENKA_KIN,xIdx),0) %></td>
		<%Next%>
		</tr>
		<tr>
		<%For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
			<%'累計原価率%>
			<td class="cell_right" nowrap><%= afFormatNumber(apstrMeisaiData(P_CON_WA_GENKA_RITU,xIdx),1) %></td>
		<%Next%>
		</tr>
	</tbody>
	</table>
	</td>
</tr>
</table>

	<label>注）経費科目は仕入実績には含まれません</label>
<%If Cstr(apintOutputRatioFlg) = "1" And _
     CDate(apstrMeisaiData(P_CON_WA_START_DATE,0)) <= CDate(DateAdd("d",-1,Left(cfSetDatetime(), 10))) And _
     CDate(DateAdd("d",-1,Left(cfSetDatetime(), 10))) <= CDate(apstrMeisaiData(P_CON_WA_END_DATE,0)) Then%>
<br>
	<label>※<%= Left(DateAdd("d",-1,Left(cfSetDatetime(), 10)),4) %>年
	<%= Mid(DateAdd("d",-1,Left(cfSetDatetime(), 10)),6,2) %>月
	<%= Right(DateAdd("d",-1,Left(cfSetDatetime(), 10)),2) %>日以前の累計で予算比・前年比を算出しています</label>
<%End If%>

<%	'対象日のｾｯﾄ
	xTaishoubi = ""
	xTaishoubi = xTaishoubi & CStr(apintYear) & "年度　　"
	xTaishoubi = xTaishoubi & Left(apstrMeisaiData(P_CON_WA_URIAGE_DATE,0),4) & "年"
	xTaishoubi = xTaishoubi & Mid(apstrMeisaiData(P_CON_WA_URIAGE_DATE,0),6,2) & "月"
	xTaishoubi = xTaishoubi & Right(apstrMeisaiData(P_CON_WA_URIAGE_DATE,0),2) & "日"
	'一ヶ月の終わり日を算出
	xDate = DateAdd("m", 1, apstrMeisaiData(P_CON_WA_URIAGE_DATE,Ubound(apstrMeisaiData,2)))
	xDate = DateAdd("d", -1, xDate)
	xTaishoubi = xTaishoubi & " ～ "
	xTaishoubi = xTaishoubi & DatePart("yyyy",xDate) & "年"
	xTaishoubi = xTaishoubi & Right("0" & DatePart("m",xDate),2) & "月"
	xTaishoubi = xTaishoubi & Right("0" & DatePart("d",xDate),2) & "日"
	xTaishoubiPast = ""
	xTaishoubiPast = xTaishoubiPast & CStr(Clng(apintYear)-1) & "年度　　"
	xTaishoubiPast = xTaishoubiPast & Left(apstrMeisaiData(P_CON_WA_URIAGE_DATE,0),4)-1 & "年"
	xTaishoubiPast = xTaishoubiPast & Left(apstrMeisaiData(P_CON_WA_URIAGE_PAST_DATE,0),2) & "月"
	xTaishoubiPast = xTaishoubiPast & Right(apstrMeisaiData(P_CON_WA_URIAGE_PAST_DATE,0),2) & "日"
	'一ヶ月の終わり日を算出
	xDate = Left(apstrMeisaiData(P_CON_WA_URIAGE_DATE,Ubound(apstrMeisaiData,2)),4)-1 & "/" & apstrMeisaiData(P_CON_WA_URIAGE_PAST_DATE,Ubound(apstrMeisaiData,2))
	xDate = DateAdd("m", 1, xDate)
	xDate = DateAdd("d", -1, xDate)
	xTaishoubiPast = xTaishoubiPast & " ～ "
	xTaishoubiPast = xTaishoubiPast & DatePart("yyyy",xDate) & "年"
	xTaishoubiPast = xTaishoubiPast & Right("0" & DatePart("m",xDate),2) & "月"
	xTaishoubiPast = xTaishoubiPast & Right("0" & DatePart("d",xDate),2) & "日"
%>

<script Language="JavaScript">
<!--
	$(function () {

		$('.tableTitle tbody tr td').css("padding-top","3px");
		$('.tableTitle tbody tr td').css("vertical-align","top");

		//明細に交互に色を付ける
		$('.tableMeisai tbody tr:even td').addClass("cell_field_odd");
		$('.tableMeisai tbody tr:odd td').addClass("cell_field_even");
		
		$("#taishoubi").text('<%=xTaishoubi%>');
		$("#taishoubi_past").text('<%=xTaishoubiPast%>');
		$("#kigyoumei").text('<%=apstrMeisaiData(P_CON_WA_KIGYO_NAME,0)%>');
	})

//-->
</script>
<%
End Sub


Function afOpenReport()
'************************************************************************
'*	関数名			: Function afOpenReport()
'*	機能概要		: 帳票表示
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.8.11 新規作成 by 神田
'*  				: Rev 13.1.24  No.12_043 虎コーポレーション 出力種類のパターン追加 by 吉村
'*                  : Rev 15.4.16  [SVA_店舗別日次予実表]に[ｻｰﾊﾞｰ名]の項目追加  by 森川
'************************************************************************
Dim xSql
Dim xobjSvf		'帳票エンジン
Dim xOutputText
Dim xSize
	
On Error Resume Next

    Call csMonitorLog("crw.asp", "afOpenReport1")
	
	afOpenReport = False
	
	'帳票データ抽出用SQL
	xSql = "SELECT *, "
	xSql = xSql & " RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー"
	xSql = xSql & ",CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE 企業CD END AS SORT企業CD"
	'年間・月次予実表
	xSql = xSql & "  FROM SVA_店舗別日次予実表 "
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "' "
	xSql = xSql & "   AND 作成日時 = '" & apstrCreateDate & "' "
	xSql = xSql & "   AND ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"

	If Cstr(apstrPhase) = P_CON_PHASE_PDFSELECT Then
		'選択ﾃﾞｰﾀ出力ﾎﾞﾀﾝ押下時
		xSql = xSql & "    AND 企業CD = " & Clng(Left(apstrMeisaiTenpoCd,8))
		xSql = xSql & "    AND 店舗CD = " & Clng(Right(apstrMeisaiTenpoCd,5))
		Call csMonitorLog("crw.asp", "afOpenReport2")
	ElseIf Cstr(apintSyuturyoku) = "1" Then
		'表示内容で「総合計」を選択した場合
		xSql = xSql & "    AND 店舗CD = 99999"
		Call csMonitorLog("crw.asp", "afOpenReport3")
	End If

	
	If apintPrintType = 0 Or apintPrintType = 2 then
	    '日次予実表
		xSql = xSql & "   AND ((SVA_店舗別日次予実表.売上日 >= SVA_店舗別日次予実表.開始日 "
		xSql = xSql & "         AND   SVA_店舗別日次予実表.売上日 <= SVA_店舗別日次予実表.終了日) "
		xSql = xSql & "       OR SVA_店舗別日次予実表.週計ﾌﾗｸﾞ = 1  "
		xSql = xSql & "       OR SVA_店舗別日次予実表.月計ﾌﾗｸﾞ = 1 ) "
		xSql = xSql & " ORDER BY SORT企業CD,企業CD,店舗CD,週計ﾌﾗｸﾞ,月計ﾌﾗｸﾞ,売上日 "
	    Call csMonitorLog("crw.asp", "afOpenReport4")
	Else
	    '年間・月次予実表
		xSql = xSql & "   AND (LEFT(SVA_店舗別日次予実表.売上日,7) >= LEFT(SVA_店舗別日次予実表.開始日,7) "
		xSql = xSql & "   AND  LEFT(SVA_店舗別日次予実表.売上日,7) <= LEFT(SVA_店舗別日次予実表.終了日,7)) "
		xSql = xSql & " ORDER BY SORT企業CD,企業CD,店舗CD,売上日 "
		Call csMonitorLog("crw.asp", "afOpenReport5")
	End If
	Call asOutputDebugModeSqlLogTxt("afOpenReport(crw.asp)", xSql)
	Call csSQLMonitorLog("crw.asp", "afOpenReport", xSql, Nothing)
	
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
	Select Case apintPrintType
	Case 0
		'日次予実表(パターン1)
		xobjSvf.pLayoutFileName = "tar280.xml"
		xSize = "A4"
	Case 2
		'日次予実表(パターン2)
		xobjSvf.pLayoutFileName = "tar280_3.xml"
		xSize = "A3"
	Case Else
		'年間・月次予実表
		xobjSvf.pLayoutFileName = "tar280_2.xml"
		xSize = "A4"
	End Select
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")

	'直接設定
	Select Case Cstr(apintUriageKbn)
		Case "1"
			xobjSvf.AddItemAssign "表示金額", "(純売上(税込)表示)"
		Case "2"
			xobjSvf.AddItemAssign "表示金額", "(純売上(税抜)表示)"
		Case "3"
			xobjSvf.AddItemAssign "表示金額", "(総売上(税込)表示)"
		Case "4"
			xobjSvf.AddItemAssign "表示金額", "(総売上(税抜)表示)"
	End Select
	xOutputText = ""
	If Cstr(apintOutputRatioFlg) = "1" Then
		xOutputText = xOutputText & "※"
		xOutputText = xOutputText & Left(DateAdd("d",-1,Left(cfSetDatetime(), 10)),4) & "年"
		xOutputText = xOutputText & Mid(DateAdd("d",-1,Left(cfSetDatetime(), 10)),6,2) & "月"
		xOutputText = xOutputText & Right(DateAdd("d",-1,Left(cfSetDatetime(), 10)),2) & "日"
		xOutputText = xOutputText & "以前の累計で予算比・前年比を算出しています"
	Else
		xOutputText = "　"
	End If
	xobjSvf.AddItemAssign "出力種類", xOutputText
	xobjSvf.AddItemAssign "出力種類ﾌﾗｸﾞ", Cstr(apintOutputRatioFlg)

	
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
			SubPdfWin = window.open('../tar280/pop_pdf.asp?hidPdfName=<%=fName%>&hidType=1&hidSize=<%=xSize%>','',jOption)
			
		//-->
		</script>
<%
	Else
		Call SendRunReportError()
	End If
	
	Call csMonitorLog("crw.asp", "END" & vbCrLf)
	
	Call CloseAndCleanup()
	
	afOpenReport = True

End Function
%>

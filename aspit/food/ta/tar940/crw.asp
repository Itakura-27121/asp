<!-- crw.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->

<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/ta/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/multidevice.asp"-->
<!--#INCLUDE FILE="default_const.asp"-->
<% Response.Buffer = TRUE
'************************************************************************
'* ファイル名   : crw.asp
'* 機能概要     : レポート表示
'* 備考         : 
'* 更新履歴     : Rev 12.4.3   新勤怠管理3次フェーズ対応 by 池松
'*              : Rev 12.10.12 B_日別実働時間F→VB_日別実働時間_月給加算 by 吉村
'*              : Rev 12.10.15 休暇の日割り月給人件費対応 by 吉村
'*              : Rev 14.10.21 includeファイルの変更  by 末永
'*              : Rev 15.1.5   返品伝票の金額が原価実績で加算されているバグ修正 by 鈴木
'*              : Rev 16.12.15 No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'*              : Rev 18.8.21  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'*              : Rev 21.4.12  No.209 売上管理　FL管理表の機能追加（s-1086） by 松尾
'*              : Rev 21.5.26  No.175 FC機能の強化  by 倉元
'************************************************************************

Response.Charset = "Shift_JIS"

'************************************************************************
' ■変数宣言 
'************************************************************************
Dim apstrSessionID		'SESSIONID
Dim	apstrSysDate		'システム日付
Dim apstrServerName     'サーバー名
Dim apstrKigyoCd		'企業CD
Dim apstrTenpoCd		'店舗CD
Dim apstrKigyoKbn		'企業区分
Dim apstrPGID			'ﾌﾟﾛｸﾞﾗﾑID
Dim apintFcKbn			'FC区分
Dim apstrSvrUserId		'ﾛｸﾞｲﾝﾕｰｻﾞID
Dim apintTenpoKbn		'店舗区分【1:本部 / 0:店舗】

'検索条件
Dim apstrSelKigyo		'選択企業(ﾏﾙﾁｾﾚｸﾄより)
Dim apstrSelTenpo		'選択店舗(ﾏﾙﾁｾﾚｸﾄより)
Dim apstrTaisyoGatsudo  '対象期間月度(YYYY/MM)
Dim apstrTaisyoF		'対象期間(FROM)
Dim apstrTaisyoT		'対象期間(TO)
Dim apstrKikanF			'予測期間(FROM)
Dim apstrKikanT			'予測期間(TO)
Dim apintEstimateKind	'予測期間【0:予測期間より…/1:日別売上予測入力】
Dim aplngIncludeHolidaySale  '検索条件 - (1:祝日の売上を予測期間に含める / 0:含めない)

'企業ごと設定項目
Dim apstrKigyoData()    'M_企業より取得したﾃﾞｰﾀ配列
Dim apstrKessanM		'決算月
Dim apstrKessanD		'決算日
Dim apintNendoFlg		'年度フラグ
Dim apintGetudoFlg		'月度フラグ
Dim apstrWkKigyoCd		'ループ時、処理対象企業

'明細出力用検索条件
Dim apMeisaiKigyoCd		'企業CD(明細絞込み)
Dim apMeisaiTenpoCd		'店舗CD(明細絞込み)
Dim apstrSelectTenpoCd	'明細での選択店舗のCD(企業CD+明細CD)
Dim apstrKiten			'基点日
Dim apintWkCreate		'Wk作成ﾌﾗｸﾞ
Dim apstrSelectSysDate	'Wk作成日
Dim apintAddTenpo       '検索条件追加【0:店舗CDを追加しない/1:店舗CDを追加する】
Dim apstrLaborCostThreshold	'人件費率閾値
Dim apstrCostThreshold		'原価率閾値
Dim aplngOutputType	    '出力形式
Dim aplngPersonalCostRateCalculateMethod    '総人件費率計算方法

Dim apMeisaiData()	'明細表示用ﾃﾞｰﾀ
Dim apstrSelTenpoData() '明細ｾﾚｸﾄﾎﾞｯｸｽ用ﾃﾞｰﾀ

'明細表示項目
Dim apstrHeaderTaisyo	'ﾍｯﾀﾞ文言(対象日付)
Dim apstrHeaderEstimate	'ﾍｯﾀﾞ文言(予測期間)

'ポータルの設定値
Dim aplngHolidaysYoubiKubun                    '祝日売上分析曜日区分
Dim aplngBHolidaysYoubiKubun                   '祝前日売上分析曜日区分
Dim aplngHolidaysAndBHolidaysYoubiKubun        '祝日かつ祝前日売上分析曜日区分

'判定用フラグ
Dim apintEditFlg		'検索結果表示方法【1:検索 / 2:プレビュー】
Dim apintLogInsFlg		'操作履歴ﾛｸﾞ出力判定ﾌﾗｸﾞ【0:ﾛｸﾞ出力なし / 1:ログ出力あり】
Dim apintBackFlg		'シフトからの戻り遷移フラグ

Dim apblnMoveTEF06XFlg  'シフト入力への遷移可能フラグ

'************************************************************************
' ■定数定義
'************************************************************************

'明細取得カラム数

Const P_CON_COL_SUMFLG                              = 10  '月計ﾌﾗｸﾞ
Const P_CON_COL_TAISYOBI                            = 11  '対象日(ﾍｯﾀﾞ文言)

Const P_CON_COL_URI_DATE                            = 13  '売上日
Const P_CON_COL_DATE                                = 14  '表示日付
Const P_CON_COL_YOUBI                               = 15  '曜日
Const P_CON_COL_YOSAN_URI                           = 16  '売上予算
Const P_CON_COL_JISSEKI_URI                         = 17  '売上実績
Const P_CON_COL_YOSOKU_URI                          = 18  '売上予測
Const P_CON_COL_TASSEIRITSU_URI                     = 19  '売上達成率
Const P_CON_COL_YOSOKU_SAI_URI                      = 20  '売上予測差異

Const P_CON_COL_YOSAN_JIN                           = 23  '人件費予算
Const P_CON_COL_JISSEKI_JIN                         = 24  '総人件費実績
Const P_CON_COL_YOSAN_RITSU_JIN                     = 25  '総人件費率予算
Const P_CON_COL_JISSEKI_RITSU_JIN                   = 26  '総人件費率実績
Const P_CON_COL_YOSOKU_RITSU_JIN                    = 27  '総人件費率予測
Const P_CON_COL_JISSEKI_PA                          = 28  'PA人件費実績
Const P_CON_COL_YOSAN_RITSU_PA                      = 29  'PA人件費率予算
Const P_CON_COL_JISSEKI_RITSU_PA                    = 30  'PA人件費率実績
Const P_CON_COL_YOSOKU_RITSU_PA                     = 31  'PA人件費率予測

Const P_CON_COL_JISSEKI_SF                          = 34  'ｼﾌﾄ人件費
Const P_CON_COL_YOSAN_RITSU_SF                      = 35  'ｼﾌﾄ人件費率予算
Const P_CON_COL_JISSEKI_RITSU_SF                    = 36  'ｼﾌﾄ人件費率実績
Const P_CON_COL_YOSOKU_RITSU_SF                     = 37  'ｼﾌﾄ人件費率予測
Const P_CON_COL_JISSEKI_PA_SF                       = 38  'PAｼﾌﾄ人件費
Const P_CON_COL_YOSAN_RITSU_PA_SF                   = 39  'PAｼﾌﾄ人件費率予算
Const P_CON_COL_JISSEKI_RITSU_PA_SF                 = 40  'PAｼﾌﾄ人件費率実績
Const P_CON_COL_YOSOKU_RITSU_PA_SF                  = 41  'PAｼﾌﾄ人件費率予測

Const P_CON_COL_YOSOKU_WORK_TIME                    = 42  '予測労働時間
Const P_CON_COL_YOSAN_WORK_TIME                     = 43  '予算労働時間

Const P_CON_COL_WORK_TIME                           = 44  '実労働時間

Const P_CON_COL_SHIFT_TIME                          = 45  'シフト時間
Const P_CON_COL_YOSOKU_DIFFERENCE                   = 46  '予測差
Const P_CON_COL_YOJITSU_DIFFERENCE                  = 47  '予実差

Const P_CON_COL_NINJI_URI                           = 48  '人時売上
Const P_CON_COL_YOSAN_GEN                           = 49  '原価予算
Const P_CON_COL_JISSEKI_GEN                         = 50  '原価実績
Const P_CON_COL_GENKA_RITSU                         = 51  '原価率

Const P_CON_COL_JIN_HIRITSU_M                       = 54  '総人件費率閾値
Const P_CON_COL_JIN_HIRITSU_M_PA                    = 55  'PA人件費率閾値
Const P_CON_COL_GEN_HIRITSU_M                       = 56  '原価率閾値
Const P_CON_COL_YOSAN_URI_S                         = 57  '売上予算(月間計)
Const P_CON_COL_TASSEIRITSU_URI_S                   = 58  '売上達成率(月間計)
Const P_CON_COL_YOSAN_SAI_URI                       = 59  '売上予算差異(月間計)
Const P_CON_COL_CHAKUCHI_URI                        = 60  '売上着地見込(月間計)
Const P_CON_COL_YOSAN_JIN_S                         = 61  '人件費予算(月間計)
Const P_CON_COL_TASSEIRITSU_JIN                     = 62  '人件費達成率(月間計)
Const P_CON_COL_YOSAN_SAI_JIN                       = 63  '人件費予算差異(月間計)
Const P_CON_COL_CHAKUCHI_JIN                        = 64  '人件費着地見込(月間計)
Const P_CON_COL_YOSAN_GEN_S                         = 65  '原価予算(月間計)
Const P_CON_COL_TASSEIRITSU_GEN                     = 66  '原価達成率(月間計)
Const P_CON_COL_YOSOKU_SAI_GEN                      = 67  '原価予算差異(月間計)
Const P_CON_COL_CHAKUCHI_GEN                        = 68  '原価着地見込(月間計)
Const P_CON_COL_MONTHLY_YOSOKU_WORK_TIME            = 69  '予測労働時間月間計
Const P_CON_COL_MONTHLY_WORK_TIME                   = 70  '実労働時間月間計
Const P_CON_COL_MONTHLY_SHIFT_TIME                  = 71  'シフト時間月間計
Const P_CON_COL_MONTHLY_YOSOKU_DIFFERENCE           = 72  '予測差月間計
Const P_CON_COL_MONTHLY_YOSAN_ACHIEVE_WORK_TIME		= 73  '予算達成必要労働時間月間計
Const P_CON_COL_MONTHLY_YOSOKU_GETSUMATSU_WORK_TIME	= 74  'シフト予測労働時間月間計
Const P_CON_COL_MONTHLY_ADJUST_NEED_TIME_SHIFT      = 75  'シフト調整必要時間月間計
Const P_CON_COL_MONTHLY_ACHIEVE_WORK_TIME_URI		= 76  '売上達成労働時間月間計
Const P_CON_COL_MONTHLY_YOSOKU_WORK_TIME_URI		= 77  '売上予測労働時間月間計
Const P_CON_COL_MONTHLY_YOSAN_COST_RATE             = 78  '予算人件費率月間計
Const P_CON_COL_MONTHLY_AVERAGE_SALARY              = 79  '平均時給月間計

Const P_CON_COL_DATE_CSS                            = 80  '曜日文字色スタイル
	'----------------------------------------------
	'　ﾒｲﾝ処理
	'----------------------------------------------
	call asMain
	
	'----------------------------------------------
	'　ﾃﾞｰﾀﾍﾞｰｽ接続解除
	'----------------------------------------------
	call cfCloseDatabase

Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain
'*	機能概要		: ﾒｲﾝ処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.4.5   新勤怠管理3次フェーズ対応 by 池松
'*                  : Rev 16.12.15 No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'*                  : Rev 18.8.21  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'*                  : Rev 21.4.12  No.209 売上管理　FL管理表の機能追加（s-1086） by 松尾
'*                  : Rev 21.5.26  No.175 FC機能の強化  by 倉元
'************************************************************************
Dim xIdx
Dim xPageMove

	'セッションチェック
	If Not(cfValidateSessionConnection) Then
		Exit Sub
	End If

	'■変数値取得■
	apstrSysDate    = cfSetDatetime()				'システム日付
	apstrSessionID = Session.SessionID				'セッションID
    apstrServerName = cfGetServerName()             'サーバー名
    agstrLogName = Request("hidLogName")
	
	'----------------------------------------------
	'　セッション値の取得
	'----------------------------------------------
	apstrKigyoCd		= Trim(CStr(Session("wk_ComCD")))	   '企業CD
	apstrTenpoCd		= Trim(CStr(Session("wk_BrcCD")))	   '店舗CD
	apstrKigyoKbn       = Trim(CStr(Session("wk_ComType")))	   '企業区分
	apstrPGID           = Trim(CStr(SESSION("PROCID")))        'ﾌﾟﾛｸﾞﾗﾑID
	apintFcKbn			= CLng(Right(Trim(CStr(SESSION("PROCID"))), 1)) 'FC区分
	apstrSvrUserId		= Session("LogonId")				   'ﾛｸﾞｲﾝﾕｰｻﾞｰID
	apintTenpoKbn       = 1									   '店舗区分【1:本部/0:店舗】
	If apstrKigyoKbn = "4" Then
		'Wk_ComType = "4" 時は店舗
		apintTenpoKbn = 0
	End If

	'----------------------------------------------
	'　引継ぎ項目値の取得
	'----------------------------------------------
	apstrSelKigyo   = Request("selKigyoList")		'引継選択企業CD
	apstrSelTenpo	= Request("selTenpoList")		'引継選択店舗CD
	apstrKiten = Request("kitenbi")					'基点日
	
	apintAddTenpo = CLng(Request("addJyokenTenpo")) '検索条件追加(店舗CD)【0:追加しない/1:追加する】
	apintWkCreate = CLng(Request("wkCreateFlg"))    'Wk作成ﾌﾗｸﾞ【1:Wk作成する/0：Wk作成しない】
	apstrSelectSysDate = Request("wkCreateDate")    'Wk作成日付

	If CStr(apstrSelectSysDate) = "" Then
		'初回起動時はシステム日付を入れる
		apstrSelectSysDate = apstrSysDate
	End If
	
	apMeisaiKigyoCd = Request("searchKigyoCd")      '明細検索条件(企業CD)
	apMeisaiTenpoCd = Request("searchTenpoCd")      '明細検索条件(店舗CD)
	'明細検索条件(明細ｾﾚｸﾄﾎﾞｯｸｽvalue値)
	If apMeisaiKigyoCd <> "" and apMeisaiTenpoCd <> "" Then
		apstrSelectTenpoCd = cstr(Right("00000000" & apMeisaiKigyoCd, 8)) & _
		                     cstr(Right("00000" & apMeisaiTenpoCd, 5))
	Else
		apstrSelectTenpoCd = ""
	End If
	
	apintEditFlg    = CLng(Request("editFlg"))			  '検索結果表示方法
	apintLogInsFlg  = CLng(Request("logInsFlg"))		  '操作履歴ﾛｸﾞ出力有無ﾌﾗｸﾞ
	apintEstimateKind = CLng(Request("rdoEstimateKind"))  '予測期間(予測方法)
	apstrTaisyoGatsudo = Request("selTaisyoYear") & "/" & right("00" & Request("selTaisyoMonth"), 2) '対象期間月度
	
	apintBackFlg = CStr(Request("backflg"))				  'ｼﾌﾄからの戻りﾌﾗｸﾞ

    aplngOutputType = cfTryCLng(Request("rdoOutputType"), P_CON_OUTPUT_TYPE_WORK_TIME_NOT_DISPLAY)
    aplngPersonalCostRateCalculateMethod = cfTryCLng(Request("rdoPersonalCostRateCalculateMethod"), P_CON_TOTAL_PERSONAL_COST)
	
	'シフトからの戻り遷移時は、パラメータで渡ってきたSESSIDをセット
	If apintBackFlg = "1" Then
		apstrSessionID = Request("sessID")
	End If
	
	'----------------------------------------------
	'ＤＢ接続
	'----------------------------------------------
	If cfConnectDatabase = False Then Exit Sub
	
	' 操作監視履歴テーブルに処理開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, apstrSysDate)
	End If
		
	'W_バッチ連携抽出条件_選択店舗に選択店舗データを追加
	If Not afInsertSelectTenpo() then
		Exit Sub
	End If

	'----------------------------------------------
	'　企業毎ループでワーク登録処理実行
	'----------------------------------------------
	'Wk作成ﾌﾗｸﾞ=1(Wk作成)の場合のみ、Wk作成処理を実行
	If apintWkCreate = 1Then
		'処理対象の企業を企業Mより取得する
		If afGetKigyoMData = False Then
			Exit Sub
		End if

        '処理対象のワークテーブルを削除
        If (afDelFLReportData=False) Then
            Exit Sub
        End If

		For xIdx = 0 To Ubound(apstrKigyoData, 2)
			'決算日、決算月、年度フラグ、月度フラグを設定(企業毎に異なる)
			apstrKessanM =  Right("00" & apstrKigyoData(0,xIdx),2)	'決算月
			apstrKessanD =  Right("00" & apstrKigyoData(1,xIdx),2)  '決算日
			apintNendoFlg  = apstrKigyoData(2,xIdx)                 '年度フラグ
			apintGetudoFlg = apstrKigyoData(3,xIdx)                 '月度フラグ
			apstrWkKigyoCd = apstrKigyoData(4,xIdx)					'処理対象企業CD
			
			'日付取得、ﾚﾎﾟｰﾄﾍｯﾀﾞ文言作成
			If (afGetHiduke=False) Then
				Exit Sub
			End If

			'仕入伝票データ集約プロシージャの事前実行
			If Not(afExecutePreProcedure_ShiireShuuyaku()) Then
				Exit Sub
			End If
			
			'SVA_FL管理表へのデータ登録処理
			If (afInsFLReportData=False) Then
				Exit Sub
			End If
			
			'SVA_FL管理表の更新・登録処理(日計・月間計)
			If (afUpdFLReportData=False) Then
				Exit Sub
			End If
			
			'SVA_FL管理表へのデータ登録(月計)
			If (afInsFLReportDailySumData = False) Then
				Exit Sub
			End If
		Next
		
		'各種閾値の登録(WkデータのUPDATE)
		If (afUpdBorderRateItems = False) Then
			Exit Sub
		End If
	End If
	
	'----------------------------------------------
	'　再計算処理
	'----------------------------------------------
	'再計算処理の場合、企業毎にWkの日計データのUPDATEを行う
	If apintEditFlg = P_CON_HYOJI_RECALC Then
		'Wkデータアップデート
		If (afUpdFLReportDataForRecalc=False) Then
				Exit Sub
			End If
	End If
	
	'----------------------------------------------
	'　操作履歴ログ出力
	'----------------------------------------------
	'操作履歴ﾛｸﾞ出力ﾌﾗｸﾞ=1の場合のみ実行(管理者時は登録しない)
	If apintLogInsFlg = 1 and (CStr(SESSION("ComType")) <> CON_ASPIT and CStr(SESSION("Admin_ComType")) <> CON_ASPIT) Then
		
		Dim xUriDate
		Dim xLogKind
		
		'画面遷移か
		xPageMove = CStr(Request("pageMove"))
		
		'登録するログの種類を設定
		'初期値(検索実行、PDF出力時)	              … 操作項目=0
		'xPageMove="go"					 : 遷移する時 … 操作項目=1(シフト遷移)
		'xPageMove="back"			     : 戻り時     … 操作項目=2(シフト戻り)
		'apintEditFlg=P_CON_HYOJI_RECALC : 再計算     … 操作項目=3(再計算)
		xLogKind = 0
		
		If apintEditFlg = P_CON_HYOJI_RECALC Then
			xLogKind = 3
		Else
			If xPageMove = "go" Then
				xLogKind = 1
			ElseIf xPageMove = "back" Then
				xLogKind = 2
			End If
		End If
		
		'売上日を設定(シフト遷移、シフト戻り時のみ)
		xUriDate = ""
		If xPageMove <> "" Then
			xUriDate = CStr(Request("uridate"))
		End If
		
		'履歴登録処理
		If afInsOperationHistory(xLogKind, apstrTaisyoGatsudo, xUriDate) = False Then
			Exit Sub
		End If
		
		'ページ遷移(xPageMove="go")時は、処理を終了する(⇒Formサブミットによる画面遷移実施)
		If xPageMove = "go" Then
			Exit Sub
		End If
	End If

	'----------------------------------------------
	'　帳票出力or画面表示処理
	'----------------------------------------------
	Select Case apintEditFlg
	Case P_CON_HYOJI_KENSAKU, P_CON_HYOJI_RECALC	'検索実行、再計算
	
		'明細画面表示(店舗リストデータ取得⇒明細データ取得⇒画面表示)
		If afMeisaiForDisplay = False Then
			Exit Sub
		End If
		
	Case P_CON_HYOJI_PREVIEW	'プレビュー押下
		'PDF表示(明細データ取得⇒PDF表示)
		If afMeisaiForPDF = False Then
			Exit Sub
		End If
	End Select
	
End Sub

Function afDelFLReportData()
'************************************************************************
'*	関数名			: Function afDelFLReportData
'*	機能概要		: SVA_FL管理表の対象企業データ削除
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
    Dim xSql
    Dim xCnt
    Dim xResultCode
	Dim xParameterList

	afDelFLReportData = False
	
    Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "FROM SVA_FL管理表 "
	xSql = xSql & "WHERE SESSIONID = ? "
	xSql = xSql & "AND 作成日時 = ? "
	xSql = xSql & "AND ｻｰﾊﾞｰ名 = ? "
    Call xParameterList.AddVarchar(apstrSessionID, 20)  'セッションID
    Call xParameterList.AddVarchar(apstrSysDate, 19)    'システム日付
    Call xParameterList.AddVarchar(apstrServerName, 20) 'サーバー名

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afDelFLReportData(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            Call asErrorHTML(SQL_NG)
        Else
            Call asErrorHTML(G_CON_RESULT_CODE_NG)
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
	
	afDelFLReportData = True

End Function


Function afInsOperationHistory(ByVal xOpeKind, ByVal xGetsudo, ByVal xOpeDate)
'************************************************************************
'*	関数名			: Function afInsOperationHistory
'*	機能概要		: 操作履歴ログ登録
'*	引数			: ByVal xOpeKind : 操作種類【0:検索/1:シフト遷移/2:シフト戻り/3:再計算】
'*					: ByVal xGetsudo : 対象月度
'*					: ByVal xOpeDate : 年月日
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.4.5 新勤怠管理3次フェーズ対応  by 池松
'*                  : Rev 16.12.15   No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xResultCode
	
	afInsOperationHistory = False
	
	xSql = ""
	xSql = "INSERT INTO L_FL管理操作履歴 "
	xSql = xSql & "( SESSIONID,操作日時,企業CD,店舗CD,ﾕｰｻﾞID,操作区分,月度,年月日 ) "
	xSql = xSql & "VALUES "
	xSql = xSql & "( "
	xSql = xSql & "'" & SESSION.SessionID & "' "
	xSql = xSql & ",'" & apstrSysDate & "' "
	xSql = xSql & "," & apstrKigyoCd & " "
	xSql = xSql & "," & apstrTenpoCd & " "
	xSql = xSql & ",'" & apstrSvrUserId & "' "
	xSql = xSql & "," & xOpeKind & " "
	xSql = xSql & ",'" & xGetsudo & "' " 
	xSql = xSql & ",'" & xOpeDate & "' "
	xSql = xSql & ")"
	
	'SQL実行

    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xCnt, "afInsertOperationHistory(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            Call asErrorHTML(SQL_NG)
        Else
            Call asErrorHTML(G_CON_RESULT_CODE_NG)
        End If
        Exit Function
    End Select
	
	afInsOperationHistory = True
	
End Function


Function afGetKigyoMData()
'************************************************************************
'*	関数名			: Function afGetKigyoMData
'*	機能概要		: 企業マスタデータ取得
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.4.5 新勤怠管理3次フェーズ対応 by 池松
'*                  : Rev 16.12.15   No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'************************************************************************
	Dim xSql		'SQL文字列
	Dim xCnt		'件数
	Dim xstrData()	'決算ﾃﾞｰﾀ
	Dim xKigyoCd    '抽出対象企業CD
    Dim xResultCode
	
	afGetKigyoMData = False
	
	'抽出企業CD設定
	If CLng(apintWkCreate) = 1 Then
		'wk作成時は、引数で渡される選択企業CD
		xKigyoCd = apstrSelKigyo
	Else
		'wk未作成時は、明細部で選択された企業
		xKigyoCd = apMeisaiKigyoCd
	End If
	
	'決算月・決算日を抽出
	xSql = ""
	xSql = xSql & "SELECT M_企業.決算月"
	xSql = xSql & "     , M_企業.決算日"
	xSql = xSql & "     , M_企業.年度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業.月度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業.企業CD "
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & "  INNER JOIN M_店舗 ON M_企業.企業CD = M_店舗.企業CD "
	'店舗絞り込みSQL
	xSql = xSql & " INNER JOIN ("
	xSql = xSql &   cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, apstrKiten, xKigyoCd, apstrSelTenpo)
	xSql = xSql & " ) WK_選択店舗 "
	xSql = xSql & "ON "
	xSql = xSql & " M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	xSql = xSql & " GROUP BY M_企業.決算月, M_企業.決算日, M_企業.年度ﾌﾗｸﾞ, M_企業.月度ﾌﾗｸﾞ, M_企業.企業CD " 
	xSql = xSql & " ORDER BY M_企業.企業CD"

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, apstrKigyoData, "afGetKigyoMData(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        '検索ﾃﾞｰﾀ無し
        Call asErrorHTML(SQL_DATA_NONE)
        Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            Call asErrorHTML(SQL_NG)
        Else
            Call asErrorHTML(G_CON_RESULT_CODE_NG)
        End If
        Exit Function
    End Select
	
	'正常終了
	afGetKigyoMData = True
	
End Function


Function afGetHiduke()
'************************************************************************
'*	関数名			: Function afGetHiduke
'*	機能概要		: 対象期間・予測期間取得
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.4.5 新勤怠管理3次フェーズ対応 by 池松
'*                  : Rev 16.12.15   No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'*                  : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
Dim xDateFF			'期間開始日(FROM)
Dim xDateTF			'期間終了日(FROM)
Dim xDateFT			'期間開始日(TO)
Dim xDateTT			'期間終了日(TO)

Dim xTaisyoYear		'対象期間(年)
Dim xTaisyoMonth	'対象期間(月)
Dim xTempGetsudo	'計算用一時値
Dim xEstimateRange  '予測期間【0:月度 / 1:期間】
Dim xGetsudoY		'予測期間(月度時・年)
Dim xGetsudoM		'予測期間(月度時・月)
Dim xPastRange		'過去xヵ月
Dim xKikanFY		'予測期間(期間時・年FROM)
Dim xKikanFM		'予測期間(期間時・月FROM)
Dim xKikanFD		'予測期間(期間時・日FROM)
Dim xKikanTY		'予測期間(期間時・年TO)
Dim xKikanTM		'予測期間(期間時・月TO)
Dim xKikanTD		'予測期間(期間時・日TO)
Dim xIncludeHolidaySale  '検索条件 - (1:祝日の売上を予測期間に含める / 0:含めない)

	'初期値設定
	afGetHiduke = False
	apstrHeaderTaisyo = ""
	apstrHeaderEstimate = ""
	
	'対象期間(月度指定)より月度初め(FROM)～月度終わり(TO)を求める
	xTaisyoYear = Request("selTaisyoYear")
	xTaisyoMonth = right("00" & Request("selTaisyoMonth"), 2)
	
	Call csChangeGetudo(apstrTaisyoGatsudo,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg,xDateFF,xDateTF)
	
	'対象期間ﾍｯﾀﾞ文言作成
	'月度		  
	apstrHeaderTaisyo = apstrHeaderTaisyo & xTaisyoYear & "年" & xTaisyoMonth & "月度"
	'月度範囲
	apstrHeaderTaisyo = apstrHeaderTaisyo & "　" & _
						left(xDateFF,4) & "年" & _
						mid(xDateFF,6,2) & "月" & _
						right(xDateFF,2) & "日" & _
						"(" & weekdayname(CLng(weekday(xDateFF)),True) & ")" &_
						" ～ " & _
						left(xDateTF,4) & "年" & _
						mid(xDateTF,6,2) & "月" & _
						right(xDateTF,2) & "日" &_
						"(" & weekdayname(CLng(weekday(xDateTF)),True) & ")"
	
	'対象期間(FROM、TO)設定
	apstrTaisyoF = xDateFF
	apstrTaisyoT = xDateTF
	
	'予測期間(方法)＝"日別売上予測入力"の場合、予測期間の取得を行わない。
	If apintEstimateKind = 1 Then
		'ﾍｯﾀﾞ文言生成
		apstrHeaderEstimate = "日別売上予測入力値を使用"
	Else
		
		'予測期間文言取得
		xEstimateRange = Request("rdoEstimateRange")
		If xEstimateRange = 0 Then
			'月度時、「YYYY年度を含む過去xヶ月」
			xGetsudoY = Request("selGetsudoY")
			xGetsudoM = right("00" & Request("selGetsudoM"), 2)
			xPastRange = Request("selPastRange")
			
			'ﾍｯﾀﾞ文言生成
			apstrHeaderEstimate = xGetsudoY & "年" & xGetsudoM & "月度を含む過去" & xPastRange & "ヶ月"
			
			'月度開始日～終了日を取得
			xTempGetsudo = xGetsudoY & "/" & xGetsudoM
			Call csChangeGetudo(xTempGetsudo,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg,xDateFF,xDateTF)
			
			'xヶ月前の月度開始日を求める
			'「当月含む」ため、-1ヶ月、かつ過去日を求めたいので-1掛ける
			xPastRange = (CLng(xPastRange) - 1) * -1
			
			'予測期間(FROM、TO)設定
			apstrKikanT = xDateTF
			apstrKikanF = CStr(DateAdd("m", xPastRange, xDateFF))

		Else
			'期間時、「YYYY年MM月DD日 ～ YYYY年MM月DD日」
			xKikanFY = Request("selFromYear")
			xKikanFM = right("00" & Request("selFromMonth"), 2)
			xKikanFD = right("00" & Request("selFromDay"), 2)
			xKikanTY = Request("selToYear")
			xKikanTM = right("00" & Request("selToMonth"), 2)
			xKikanTD = right("00" & Request("selToDay"), 2)
			
			'予測期間(FROM、TO)設定
			apstrKikanF = xKikanFY & "/" & xKikanFM & "/" & xKikanFD
			apstrKikanT = xKikanTY & "/" & xKikanTM & "/" & xKikanTD
			
			'ﾍｯﾀﾞ文言生成
			'FROM～TOが同じ日"～"以降を表示しない
			If apstrKikanF = apstrKikanT Then
				apstrHeaderEstimate = left(apstrKikanF,4) & "年" & _
									  mid(apstrKikanF,6,2) & "月" & _
								      right(apstrKikanF,2) & "日" & _
									  "(" & weekdayname(CLng(weekday(apstrKikanF)),True) & ")"
			Else
				apstrHeaderEstimate = left(apstrKikanF,4) & "年" & _
									  mid(apstrKikanF,6,2) & "月" & _
							  		  right(apstrKikanF,2) & "日" & _
							  		  "(" & weekdayname(CLng(weekday(apstrKikanF)),True) & ")" & _
							 		  " ～ " & _
							  		  left(apstrKikanT,4) & "年" & _
							  		  mid(apstrKikanT,6,2) & "月" & _
							  		  right(apstrKikanT,2) & "日" & _
							  		  "(" & weekdayname(CLng(weekday(apstrKikanT)),True) & ")"
			End If
		End If
    
        '祝日を予測期間に含む／含まない設定
        aplngIncludeHolidaySale = cfTryCLng(Request("rdoIncludeHolidaySale"), 1)

	End If
	
	'戻り値設定
	afGetHiduke = True
End Function

Function afInsFLReportData()
'************************************************************************
'*	関数名			: Function afInsFLReportData
'*	機能概要		: SVA_FL管理表へのデータ登録
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.4.9 新勤怠管理3次フェーズ対応  by 池松
'*                  : Rev 16.12.15   No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xResultCode
Dim xParameterList

'帳票表示設定関連項目
Dim xstrItemKigyoCD_L	'企業CDL
Dim xstrItemKigyoNM_L	'企業名L
Dim xstrItemKigyoDisp_R	'企業名R
Dim xstrItemTenpoNM		'店舗名称
Dim xstrJoinSql			'帳票設定取得用のJOIN用SQL

	'戻り値初期化
	afInsFLReportData = False
	
	If Not cfGetRptDispConf(apstrKigyoCd, apstrTenpoCd, apstrKigyoKbn, "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		'apintError = 99
		Call asErrorHTML(SQL_NG)
		Call csOutputLogTxt(err.number, _
							"afInsFLReportData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",apstrPGID)
		Exit Function
	End If

    Set xParameterList = New ParameterList
	
	'SQL作成
	xSql = "INSERT INTO SVA_FL管理表 ( "
	xSql = xSql & " SESSIONID "
	xSql = xSql & ",作成日時 "
	xSql = xSql & ",ｻｰﾊﾞｰ名 "
	xSql = xSql & ",企業CD "
	xSql = xSql & ",企業CDL "
	xSql = xSql & ",企業名称L "
	xSql = xSql & ",店舗CD "
	xSql = xSql & ",店舗名称 "
	xSql = xSql & ",企業名称R "
	xSql = xSql & ",企業略称 "
	xSql = xSql & ",月計ﾌﾗｸﾞ "
	xSql = xSql & ",対象日 "
	xSql = xSql & ",予測期間 "
	xSql = xSql & ",売上日 "
	xSql = xSql & ",表示日付 "
	xSql = xSql & ",曜日 "
	xSql = xSql & ",店舗表示順 "
	xSql = xSql & ") "
	'INSERT対象(店舗ごとに対象期間のデータを作成する)
	xSql = xSql & " SELECT "
	xSql = xSql & " '" & apstrSessionID & "' "
	xSql = xSql & ",'" & apstrSysDate & "' "
	xSql = xSql & ",'" & apstrServerName & "' "
	xSql = xSql & ", WK_FL.企業CD "
	xSql = xSql & ", WK_FL.企業CDL "
	xSql = xSql & ", WK_FL.企業名称L "
	xSql = xSql & ", WK_FL.店舗CD "
	xSql = xSql & ", WK_FL.店舗名称 "
	xSql = xSql & ", WK_FL.企業名称R "
	xSql = xSql & ", WK_FL.企業略称 "
	xSql = xSql & ", 2 "							     '月計ﾌﾗｸﾞ(2 = 日計)
	xSql = xSql & ",'" & apstrHeaderTaisyo & "' "		 'ﾍｯﾀﾞ文言(対象期間)
	xSql = xSql & ",'" & apstrHeaderEstimate & "' "		 'ﾍｯﾀﾞ文言(予測期間)
	xSql = xSql & ", 年月日 "
	xSql = xSql & ", SUBSTRING(年月日, 6, 5) "			 '売上日(mm/dd)
	xSql = xSql & ", Left(datename(weekday,年月日), 1) " '曜日
	xSql = xSql & ", WK_FL.表示順 "
	xSql = xSql & " FROM Z_年月日,"
	'年月日以外のデータをサブクエリで取得(金額系項目は後ほどUPDATE)
	xSql = xSql & " ( "
	xSql = xSql & "  SELECT "
	xSql = xSql & "   WK_TBL.企業CD "
	xSql = xSql & "  ,WK_TBL.店舗CD "
	xSql = xSql & "  ,WK_TBL.企業略称 "
	xSql = xSql & "  ," & xstrItemKigyoCD_L & " AS 企業CDL "
	xSql = xSql & "  ," & xstrItemKigyoNM_L & " AS 企業名称L "
	xSql = xSql & "  ," & xstrItemKigyoDisp_R & " AS 企業名称R "
	xSql = xSql & "  ," & xstrItemTenpoNM & " AS 店舗名称 "
	xSql = xSql & "  ,WK_TBL.表示順 "
	xSql = xSql & "  FROM "
	xSql = xSql & "	  ( "
	xSql = xSql & "	    SELECT M_企業.企業CD, M_企業.企業略称, M_店舗.店舗CD, WK_店舗.表示順 FROM M_企業 "
	xSql = xSql & "     INNER JOIN M_店舗 ON M_企業.企業CD = M_店舗.企業CD "
	xSql = xSql & "     INNER JOIN ( "
	xSql = xSql & cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, apstrKiten, apstrWkKigyoCd, apstrSelTenpo)
	xSql = xSql & "				   ) WK_選択店舗 "
	xSql = xSql & "		ON WK_選択店舗.企業CD = M_店舗.企業CD and WK_選択店舗.店舗CD = M_店舗.店舗CD "    
    xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (" & cfGetSelectedTenpoSubQuery_Param(apintFcKbn, Session("wk_ComCd"), Session("LogonId"), apintTenpoKbn, apstrKiten, apstrWkKigyoCd, apstrSelTenpo, xParameterList)
	xSql = xSql & "       ) WK_店舗"
	xSql = xSql & "    ON M_店舗.企業CD = WK_店舗.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = WK_店舗.店舗CD"

	xSql = xSql & "     WHERE M_企業.企業CD = " & apstrWkKigyoCd

	xSql = xSql & "	  ) WK_TBL "
	'帳票表示設定のサブクエリをJOIN
	xSql = xSql & xstrJoinSql
	xSql = xSql & " ) WK_FL "
	'WHERE句(対象期間内の年月日を取得)
	xSql = xSql & " WHERE "
	xSql = xSql & " 年月日 >= '" & apstrTaisyoF & "'"
	xSql = xSql & " AND 年月日 <= '" & apstrTaisyoT & "'"
		
	'SQL実行

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afInsertOperationHistory(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            Call asErrorHTML(SQL_NG)
        Else
            Call asErrorHTML(G_CON_RESULT_CODE_NG)
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
	
	'データがない場合、対象データ無しエラーを表示して終了
	If xCnt = 0 Then
		Call asErrorHTML(SQL_DATA_NONE)
		Exit Function
	End If
	
	'戻り値設定
	afInsFLReportData = True
	
End Function


Function afUpdFLReportData()
'************************************************************************
'*	関数名			: Function afUpdFLReportData
'*	機能概要		: SVA_FL管理表金額系項目のUpdate
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.4.13 新勤怠管理3次フェーズ対応  by 池松
'*                  : Rev 16.12.15   No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'*                  : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
Dim xSql
Dim xCnt
Dim xAnalyzeItem	        '分析金額(M_売上基本より取得)
Dim xKintaiYoteiOutputKubun	'勤怠予定出力区分(M_企業修正より取得)
Dim xAverageSalary          '平均時給
Dim xYosanCostRate          '予算人件費率
Dim xIdx
Dim xArrUpdData()
Dim xArrWeekDayRate '曜日別達成率
Dim xKigyoCd		'処理対象企業CD
Dim xTenpoCd		'処理対象店舗CD
Dim xResultCode

	'戻り値初期化
	afUpdFLReportData = False
	
	'①SVA_FL管理表より、処理対象の店舗を取得する(UPDATEは店舗ごとにループして実施)
	xSql =        "SELECT "
	xSql = xSql & " 企業CD, 店舗CD FROM SVA_FL管理表 "
	xSql = xSql & "WHERE "
	xSql = xSql & "    SESSIONID = '" & apstrSessionID & "' " 
	xSql = xSql & "AND 作成日時 = '" & apstrSysDate & "' " 
	xSql = xSql & "AND ｻｰﾊﾞｰ名 = '" & apstrServerName & "' " 
	xSql = xSql & "AND 企業CD = " & apstrWkKigyoCd & " "
	xSql = xSql & "GROUP BY 企業CD, 店舗CD "
	xSql = xSql & "ORDER BY 企業CD, 店舗CD "
	'SQL実行

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xArrUpdData, "afUpdFLReportData(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        '検索ﾃﾞｰﾀ無し
        Call asErrorHTML(SQL_DATA_NONE)
        Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            Call asErrorHTML(SQL_NG)
        Else
            Call asErrorHTML(G_CON_RESULT_CODE_NG)
        End If
        Exit Function
    End Select
	
	'② 分析金額項目取得
	If afGetAnalyzeItem(xAnalyzeItem) = False Then
		Exit Function
	End If
	
	'分析項目がNULLの場合(設定がない)、データUPDATEを行わず次の企業の処理に移る
	If IsNull(xAnalyzeItem) Then
		afUpdFLReportData = True
		Exit Function
	End If
		
    '②-2 勤怠予定出力区分
    If aplngOutputType = P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY Then
        If afGetKintaiYoteiOutputKubun(apstrWkKigyoCd, xKintaiYoteiOutputKubun) = False Then
            Exit Function
        End If
    End If
	
	'③ ①で取得した店舗分、ループして処理を行う
	For xIdx = 0 To UBound(xArrUpdData, 2)
		
		'処理対象企業CD、店舗CD設定
		xKigyoCd = xArrUpdData(0, xIdx)
		xTenpoCd = xArrUpdData(1, xIdx)

		'③ - 1 曜日別達成率取得 … 共通関数を使用して曜日別の達成率を取得する
		'検索条件:予測期間="予測期間より予測"の場合のみ取得
		If apintEstimateKind = 0 Then
			If cfGetArchievementRatioByWeekday(xKigyoCd, xTenpoCd, CStr(xAnalyzeItem), _
											   apstrKikanF, apstrKikanT, aplngIncludeHolidaySale, xArrWeekDayRate) = False Then
				Call asErrorHTML(SQL_NG)
				Exit Function
			End If
            'ポータルの設定値を取得
            If afGetSettingHolidaysKubun(xKigyoCd) = false Then
				Exit Function
            End If
		End If
		
		'③ - 2 UPDATE処理
		'UPDATE用SQL文取得
		Call asCreateUpdateSQL(xKigyoCd, xTenpoCd, CStr(xAnalyzeItem), xArrWeekDayRate, xSql)
		'Call csOutputLogTxt(err.number, "afUpdFLReportData(crw.asp):" & err.Description & "【SQL】" & xSql, "Debug", apstrPGID)
		
		'SQL実行

        xResultCode = cfExecuteSql_CPT(xSql, Nothing, xCnt, "afUpdFLReportData(crw.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                Call asErrorHTML(SQL_NG)
            Else
                Call asErrorHTML(G_CON_RESULT_CODE_NG)
            End If
            Exit Function
        End Select

        '平均時給、予算人件費率取得
        If Not afGetAverageSalaryAndYosanCostRate(xKigyoCd, xTenpoCd, apstrSysDate, xKintaiYoteiOutputKubun, xAverageSalary, xYosanCostRate) Then
            Exit Function
        End If

        '予算労働時間、予実差更新
        If Not afUpdateYosanWorkTime(xKigyoCd, xTenpoCd, apstrSysDate, xAverageSalary) Then
            Exit Function
        End If

		'③ - 3 月間計データInsert
		If (afInsFLReportMonthlySumData(xKigyoCd, xTenpoCd, CStr(xAnalyzeItem), xArrWeekDayRate, xAverageSalary, xYosanCostRate) = False) Then
			Exit Function
		End If
	Next
	
	'戻り値設定
	afUpdFLReportData = True
	
End Function


Function afGetAnalyzeItem(ByRef xAnalyzeItem)
'************************************************************************
'*	関数名			: Function afGetAnalyzeItem
'*	機能概要		: 分析金額の取得(M_売上基本より)
'*	引数			: ByRef xAnalyzeItem     :
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.4.13 新勤怠管理3次フェーズ対応  by 池松
'*                  : Rev 16.12.15   No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'************************************************************************
Dim xSql	'SQL文字列
Dim xCnt	'取得件数
Dim xArr()	'取得データ配列
Dim xResultCode

	'初期化
	afGetAnalyzeItem = False
	
	'SQL作成
	xSql =        "SELECT DISTINCT 分析金額 "
	xSql = xSql & "FROM M_店舗 "
	xSql = xSql & "LEFT JOIN M_売上基本 ON M_店舗.企業CD = M_売上基本.企業CD "
	xSql = xSql & "WHERE " 
	xSql = xSql & "M_店舗.企業CD = " & apstrWkKigyoCd & " "	
	'SQL実行

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xArr, "afGetAnalyzeItem(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
        'データ取得成功 ⇒ 取得項目をセット
        xAnalyzeItem = xArr(0,0)
    Case SQL_NG
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            Call asErrorHTML(SQL_NG)
        Else
            Call asErrorHTML(G_CON_RESULT_CODE_NG)
        End If
        Exit Function
    End Select
	
	'戻り値設定
	afGetAnalyzeItem = True
End Function


Function afGetKintaiYoteiOutputKubun(ByVal vKigyoCode, ByRef rKintaiYoteiOutputKubun)
'************************************************************************
'*	関数名			: Function afGetKintaiYoteiOutputKubun
'*	機能概要		: 勤怠予定出力区分の取得(M_企業修正より)
'*	引数			: ByVal vKigyoCode              : 企業CD
'*	    			: ByRef rKintaiYoteiOutputKubun : 勤怠予定出力区分(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 16.12.15   No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'************************************************************************
Dim xSql	'SQL文字列
Dim xParameterList
Dim xResultCode
Dim xResult

	'初期化
	afGetKintaiYoteiOutputKubun = False
	
	'SQL作成
    Set xParameterList = New ParameterList
	xSql =        "SELECT 勤怠予定出力区分 "
	xSql = xSql & "FROM M_企業修正 "
	xSql = xSql & "WHERE " 
	xSql = xSql & "M_企業修正.企業CD = ? "
    Call xParameterList.AddNumeric(vKigyoCode, 8, 0)  '企業CD:Numeric(8, 0)

	'SQL実行
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xResult, "afGetKintaiYoteiOutputKubun(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
        rKintaiYoteiOutputKubun = CLng(xResult)
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            Call asErrorHTML(SQL_NG)
        Else
            Call asErrorHTML(G_CON_RESULT_CODE_NG)
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

	Set xParameterList = Nothing

	'戻り値設定
	afGetKintaiYoteiOutputKubun = True
End Function

Function afGetSettingHolidaysKubun(ByVal vKigyoCd)
'************************************************************************
'*  関数名　　: function afGetSettingHolidaysKubun() 
'*  機能概要　: 祝日売上分析曜日区分、祝前日売上分析曜日区分、祝日かつ祝前日売上分析曜日区分を取得する
'*  引数　　　: vKigyoCd   :企業CD
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
Dim xSql
Dim xCnt
Dim xResultCode
Dim xParameterList
Dim xArr()
    
	afGetSettingHolidaysKubun = False

    Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " SELECT "
    xSql = xSql & "    ISNULL(M_環境設定.祝日売上分析曜日区分, 0) "
    xSql = xSql & "   ,ISNULL(M_環境設定.祝前日売上分析曜日区分, 0) "
    xSql = xSql & "   ,ISNULL(M_環境設定.祝日かつ祝前日売上分析曜日区分, 0) "
    xSql = xSql & " FROM M_環境設定_売上_基本設定 AS M_環境設定 WITH(NOLOCK) "
	xSql = xSql & " WHERE M_環境設定.企業CD = ? "
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)  '企業CD:Numeric(8, 0)

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xCnt, xArr, "afGetSettingHolidaysKubun(crw.asp)", SESSION("PROCID"), false)
    Select Case xResultCode
    Case SQL_SUCCESS
        aplngHolidaysYoubiKubun  = cfTryCLng(xArr(0,0), 0)              '祝日売上分析曜日区分
        aplngBHolidaysYoubiKubun = cfTryCLng(xArr(1,0), 0)              '祝前日売上分析曜日区分
        aplngHolidaysAndBHolidaysYoubiKubun = cfTryCLng(xArr(2,0), 0)   '祝日かつ祝前日売上分析曜日区分  
    Case SQL_DATA_NONE
        aplngHolidaysYoubiKubun  = 0
        aplngBHolidaysYoubiKubun = 0
        aplngHolidaysAndBHolidaysHandleKubun = 0
    Case Else
    'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            Call asErrorHTML(SQL_NG)
        Else
            Call asErrorHTML(G_CON_RESULT_CODE_NG)
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

	afGetSettingHolidaysKubun = True

End function

Sub asCreateUpdateSQL(ByVal xKigyoCd, ByVal xTenpoCd, ByVal xAnalyzeItem, ByVal xArrWeekDayRate, ByRef xUpdSql)
'************************************************************************
'*	関数名			: Sub asCreateUpdateSQL
'*	機能概要		: SVA_FL管理表 予算・予測・実績系 項目のUpdate
'*	引数			: ByVal xKigyoCd        : 企業CD(処理対象)
'*					: ByVal xTenpoCd        : 店舗CD(処理対象)
'*					: ByVal xAnalyzeItem    : 分析金額
'*					: ByVal xArrWeekDayRate : 曜日毎の達成率
'*					: ByRef xUpdSql         : SQL文格納変数
'*	備考			:
'*  更新履歴		: Rev 12.4.13  新勤怠管理3次フェーズ対応  by 池松
'*                  : Rev 16.12.15 No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'*                  : Rev 21.4.12  No.209 売上管理　FL管理表の機能追加（s-1086） by 松尾
'************************************************************************
'サブクエリ用SQL変数
Dim xSql_UriYos  	'売上予算取得用サブクエリ
Dim xSql_UriJis		'売上実績取得用サブクエリ
Dim xSql_JinYos		'人件費予算取得用サブクエリ
Dim xSql_JinJis		'総人件費実績取得用サブクエリ
Dim xSql_SfAll	    '総シフト人件費取得用サブクエリ
Dim xSql_SfPA		'PAシフト取得用サブクエリ
Dim xSql_GenYo	    '原価予算取得用サブクエリ
Dim xSql_GenJisS	'原価実績(FROM 仕入伝票F)取得用サブクエリ
Dim xSql_GenJisK	'原価実績(FROM 小口)取得用サブクエリ
Dim xSql_UriYosoku	'売上予測取得用サブクエリ
	
	'ｻﾌﾞｸｴﾘ取得
	Call asGetSubQueryForUpdWkData(xKigyoCd, xTenpoCd, xAnalyzeItem, 0, xArrWeekDayRate, _
								   xSql_UriYos, xSql_UriJis, xSql_JinYos, xSql_JinJis, _
								   xSql_SfAll, xSql_SfPA, xSql_GenYo, xSql_GenJisS, xSql_GenJisK, xSql_UriYosoku)
	
	'SQL文作成開始 ------------------------------------------------------
	xUpdSql =        "UPDATE SVA_FL管理表 SET "
	xUpdSql = xUpdSql & "  売上予算 = WK_val.売上予算 "
	xUpdSql = xUpdSql & " ,売上実績 = WK_val.売上実績 "
	xUpdSql = xUpdSql & " ,売上予測 = WK_val.売上予測 "
	xUpdSql = xUpdSql & " ,売上達成率 = WK_val.売上達成率 "
 	xUpdSql = xUpdSql & " ,売上予測差異 = WK_val.売上予測差異 "
	xUpdSql = xUpdSql & " ,人件費予算 = WK_val.人件費予算 "
	xUpdSql = xUpdSql & " ,総人件費実績 = WK_val.総人件費実績 "
	xUpdSql = xUpdSql & " ,総人件費率予算 = WK_val.総人件費率予算 "
	xUpdSql = xUpdSql & " ,総人件費率実績 = WK_val.総人件費率実績 "
    xUpdSql = xUpdSql & " ,総人件費率予測 = WK_val.総人件費率予測 "
	xUpdSql = xUpdSql & " ,PA人件費実績 = WK_val.PA人件費実績 "
	xUpdSql = xUpdSql & " ,PA人件費率実績 = WK_val.PA人件費率実績 "
	xUpdSql = xUpdSql & " ,PA人件費率予算 = WK_val.PA人件費率予算 "
	xUpdSql = xUpdSql & " ,PA人件費率予測 = WK_val.PA人件費率予測 "
	xUpdSql = xUpdSql & " ,総ｼﾌﾄ人件費 = WK_val.総ｼﾌﾄ人件費 "
	xUpdSql = xUpdSql & " ,総ｼﾌﾄ人件費率実績 = WK_val.総ｼﾌﾄ人件費率実績 "
	xUpdSql = xUpdSql & " ,総ｼﾌﾄ人件費率予算 = WK_val.総ｼﾌﾄ人件費率予算 "
	xUpdSql = xUpdSql & " ,総ｼﾌﾄ人件費率予測 = WK_val.総ｼﾌﾄ人件費率予測 "
	xUpdSql = xUpdSql & " ,PAｼﾌﾄ人件費 = WK_val.PAｼﾌﾄ人件費 "
	xUpdSql = xUpdSql & " ,PAｼﾌﾄ人件費率実績 = WK_val.PAｼﾌﾄ人件費率実績 "
	xUpdSql = xUpdSql & " ,PAｼﾌﾄ人件費率予算 = WK_val.PAｼﾌﾄ人件費率予算 "
	xUpdSql = xUpdSql & " ,PAｼﾌﾄ人件費率予測 = WK_val.PAｼﾌﾄ人件費率予測 "
	xUpdSql = xUpdSql & " ,実労働時間 = WK_val.実労働時間 "
	xUpdSql = xUpdSql & " ,人時売上 = WK_val.人時売上 "
	xUpdSql = xUpdSql & " ,原価予算 = WK_val.原価予算 "
	xUpdSql = xUpdSql & " ,原価実績 = WK_val.原価実績 "
	xUpdSql = xUpdSql & " ,原価率 = WK_val.原価率 "

    If aplngOutputType = P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY Then
	    xUpdSql = xUpdSql & " ,シフト時間 = WK_val.シフト時間 "
    End If

	xUpdSql = xUpdSql & "FROM ("
	
	' --- UPDATE値を取得(SVA_FL管理表に各テーブルをJOIN) ---
	xUpdSql = xUpdSql & "  SELECT "
	xUpdSql = xUpdSql & "    FL.企業CD, FL.店舗CD, FL.売上日 "
	xUpdSql = xUpdSql & "   ,ISNULL(WK_売上予算F.売上予算, 0) AS 売上予算 "
	xUpdSql = xUpdSql & "   ,ISNULL(WK_売上F.売上実績, 0) AS 売上実績 "
	xUpdSql = xUpdSql & "   ,ROUND(ISNULL(100 * WK_売上F.売上実績 / NULLIF(WK_売上予算F.売上予算, 0) ,0), 1) AS 売上達成率 "
	xUpdSql = xUpdSql & "   ,ISNULL(WK_人件費予算F.人件費予算, 0) AS 人件費予算 "
	xUpdSql = xUpdSql & "   ,ISNULL(WK_日別実働時間F.人件費, 0) AS 総人件費実績 "
	If aplngPersonalCostRateCalculateMethod = P_CON_TOTAL_PERSONAL_COST Then
		xUpdSql = xUpdSql & "   ,ROUND(ISNULL(100 * WK_日別実働時間F.人件費 / NULLIF(WK_売上予算F.売上予算, 0) ,0), 1) AS 総人件費率予算 "
	Else
		xUpdSql = xUpdSql & "   ,ROUND(ISNULL(100 * WK_人件費予算F.人件費予算 / NULLIF(WK_売上予算F.売上予算, 0) ,0), 1) AS 総人件費率予算 "
	End If
	xUpdSql = xUpdSql & "   ,ROUND(ISNULL(100 * WK_日別実働時間F.人件費 / NULLIF(WK_売上F.売上実績, 0) ,0), 1) AS 総人件費率実績 "
	xUpdSql = xUpdSql & "   ,ISNULL(WK_日別実働時間F.PA人件費, 0) AS PA人件費実績 "
	xUpdSql = xUpdSql & "   ,ROUND(ISNULL(100 * WK_日別実働時間F.PA人件費 / NULLIF(WK_売上予算F.売上予算, 0) ,0), 1) AS PA人件費率予算 "
	xUpdSql = xUpdSql & "   ,ROUND(ISNULL(100 * WK_日別実働時間F.PA人件費 / NULLIF(WK_売上F.売上実績, 0) ,0), 1) AS PA人件費率実績 "
	xUpdSql = xUpdSql & "   ,ISNULL(WK_総ｼﾌﾄ人件費.総ｼﾌﾄ人件費, 0) AS 総ｼﾌﾄ人件費 "
	xUpdSql = xUpdSql & "   ,ROUND(ISNULL(100 * WK_総ｼﾌﾄ人件費.総ｼﾌﾄ人件費 / NULLIF(WK_売上予算F.売上予算, 0) ,0), 1) AS 総ｼﾌﾄ人件費率予算 "
	xUpdSql = xUpdSql & "   ,ROUND(ISNULL(100 * WK_総ｼﾌﾄ人件費.総ｼﾌﾄ人件費 / NULLIF(WK_売上F.売上実績, 0) ,0), 1) AS 総ｼﾌﾄ人件費率実績 "
	xUpdSql = xUpdSql & "   ,ISNULL(WK_PAｼﾌﾄ人件費.PAｼﾌﾄ人件費, 0) AS PAｼﾌﾄ人件費 "
	xUpdSql = xUpdSql & "   ,ROUND(ISNULL(100 * WK_PAｼﾌﾄ人件費.PAｼﾌﾄ人件費 / NULLIF(WK_売上予算F.売上予算, 0) ,0), 1) AS PAｼﾌﾄ人件費率予算 "
	xUpdSql = xUpdSql & "   ,ROUND(ISNULL(100 * WK_PAｼﾌﾄ人件費.PAｼﾌﾄ人件費 / NULLIF(WK_売上F.売上実績, 0) ,0), 1) AS PAｼﾌﾄ人件費率実績 "
	xUpdSql = xUpdSql & "   ,ISNULL(ROUND(WK_日別実働時間F.実労働時間, 2), 0) AS 実労働時間 "
	xUpdSql = xUpdSql & "   ,ROUND(ISNULL(WK_売上F.売上実績 / NULLIF(ROUND(WK_日別実働時間F.実労働時間, 2), 0) ,0), 0) AS 人時売上 "
	xUpdSql = xUpdSql & "   ,ISNULL(WK_原価予算F.原価予算, 0) AS 原価予算 "
	xUpdSql = xUpdSql & "   ,ISNULL(WK_仕入伝票.原価実績_仕入, 0) + ISNULL(WK_小口現金.原価実績_小口, 0) AS 原価実績 "
	xUpdSql = xUpdSql & "   ,ROUND(ISNULL(100 * (ISNULL(WK_仕入伝票.原価実績_仕入, 0) + ISNULL(WK_小口現金.原価実績_小口, 0)) / NULLIF(WK_売上F.売上実績, 0) ,0), 1) AS 原価率 "
    If aplngOutputType = P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY Then
        xUpdSql = xUpdSql & "   ,ROUND(ISNULL(WK_総ｼﾌﾄ人件費.シフト時間, 0), 2) AS シフト時間 "
    End If
	
	Dim xYosokuTblNm
	
	'売上予測の取得先テーブル名を設定
	If apintEstimateKind = 0 Then
		'① 予測期間 = 予測期間より予測 の場合
		xYosokuTblNm = "WK_売上予算F"
	Else
		'②予測期間="日別売上予測入力"の場合
		xYosokuTblNm = "WK_売上予測F"
	End If
	
	xUpdSql = xUpdSql & " ,ISNULL(" & xYosokuTblNm & ".売上予測, 0) AS 売上予測 "
	xUpdSql = xUpdSql & " ,ISNULL(WK_売上F.売上実績, 0) - ISNULL(" & xYosokuTblNm & ".売上予測, 0) AS 売上予測差異 "
	If aplngPersonalCostRateCalculateMethod = P_CON_TOTAL_PERSONAL_COST Then
		xUpdSql = xUpdSql & " ,ROUND(ISNULL(100 * WK_日別実働時間F.人件費 / NULLIF(" & xYosokuTblNm & ".売上予測, 0) ,0), 1) AS 総人件費率予測 "
	Else
		xUpdSql = xUpdSql & " ,ROUND(ISNULL(100 * WK_人件費予算F.人件費予算 / NULLIF(" & xYosokuTblNm & ".売上予測, 0) ,0), 1) AS 総人件費率予測 "
	End If
	xUpdSql = xUpdSql & " ,ROUND(ISNULL(100 * WK_日別実働時間F.PA人件費 / NULLIF(" & xYosokuTblNm & ".売上予測, 0) ,0), 1) AS PA人件費率予測 "
	xUpdSql = xUpdSql & " ,ROUND(ISNULL(100 * WK_総ｼﾌﾄ人件費.総ｼﾌﾄ人件費 / NULLIF(" & xYosokuTblNm & ".売上予測, 0) ,0), 1) AS 総ｼﾌﾄ人件費率予測 "
	xUpdSql = xUpdSql & " ,ROUND(ISNULL(100 * WK_PAｼﾌﾄ人件費.PAｼﾌﾄ人件費 / NULLIF(" & xYosokuTblNm & ".売上予測, 0) ,0), 1) AS PAｼﾌﾄ人件費率予測 "
	xUpdSql = xUpdSql & "  FROM SVA_FL管理表 FL "
	
	'サブクエリをJOIN
	xUpdSql = xUpdSql & xSql_UriYos		'(1) 売上予算取得
	xUpdSql = xUpdSql & xSql_UriJis		'(2) 売上実績取得
	xUpdSql = xUpdSql & xSql_JinYos		'(3) 人件費予算取得
	xUpdSql = xUpdSql & xSql_JinJis		'(4) 人件費、実労働時間取得
	xUpdSql = xUpdSql & xSql_SfAll		'(5) 総シフト人件費取得
	xUpdSql = xUpdSql & xSql_SfPA		'(6) PAシフト人件費取得
	xUpdSql = xUpdSql & xSql_GenYo		'(7) 原価予算取得
	xUpdSql = xUpdSql & xSql_GenJisS	'(8) 原価実績(仕入伝票F)取得
	xUpdSql = xUpdSql & xSql_GenJisK	'(9) 原価実績(小口)取得
	
	'検索条件:予測期間="日別売上予測入力"の場合のみJOIN
	If apintEstimateKind = 1 Then
		xUpdSql = xUpdSql & xSql_UriYosoku	'(10)売上予測取得
	End If
	
	xUpdSql = xUpdSql & ") WK_val "
	' --- UPDATE対象 WHERE句 ---
	xUpdSql = xUpdSql & "WHERE "
	xUpdSql = xUpdSql & "    SVA_FL管理表.企業CD = WK_val.企業CD "
	xUpdSql = xUpdSql & "AND SVA_FL管理表.店舗CD = WK_val.店舗CD "
	xUpdSql = xUpdSql & "AND SVA_FL管理表.売上日 = WK_val.売上日 "
	xUpdSql = xUpdSql & "AND SVA_FL管理表.SESSIONID = '" & apstrSessionID & "' "
	xUpdSql = xUpdSql & "AND SVA_FL管理表.作成日時 = '" & apstrSysDate & "' "
	xUpdSql = xUpdSql & "AND SVA_FL管理表.ｻｰﾊﾞｰ名 = '" & apstrServerName & "' "
	xUpdSql = xUpdSql & "AND SVA_FL管理表.企業CD = '" & xKigyoCd & "' "
	xUpdSql = xUpdSql & "AND SVA_FL管理表.店舗CD = '" & xTenpoCd & "' "
	
End Sub


Sub asGetSubQueryForUpdWkData(ByVal xKigyoCd, ByVal xTenpoCd, ByVal xAnalyzeItem, ByVal xGatsudoFlg, ByVal xArrWeekDayRate, _
							  ByRef xSubQuery1, ByRef xSubQuery2, ByRef xSubQuery3, ByRef xSubQuery4, ByRef xSubQuery5, _
                              ByRef xSubQuery6, ByRef xSubQuery7, ByRef xSubQuery8, ByRef xSubQuery9, ByRef xSubQuery10)
'************************************************************************
'*	関数名			: Sub asGetSubQueryForUpdWkData
'*	機能概要		: 企業マスタデータの取得処理
'*	引数			: ByVal xKigyoCd         : 企業CD
'*					: ByVal xTenpoCd         : 店舗CD
'*					: ByVal xAnalyzeItem     : 分析金額項目
'*					: ByVal xGatsudoFlg      : 期間範囲ﾌﾗｸﾞ(1:月度開始～終了日固定)
'*					: ByVal xArrWeekDayRate  : 曜日別達成率
'*					: ByRef xSubQuery1       : サブクエリ文字列（売上予算取得用）(OUT)
'*					: ByRef xSubQuery2       : サブクエリ文字列（売上実績取得用）(OUT)
'*					: ByRef xSubQuery3       : サブクエリ文字列（人件費予算取得用）(OUT)
'*					: ByRef xSubQuery4       : サブクエリ文字列（総人件費実績取得用）(OUT)
'*					: ByRef xSubQuery5       : サブクエリ文字列（総シフト人件費取得用）(OUT)
'*					: ByRef xSubQuery6       : サブクエリ文字列（PAシフト取得用）(OUT)
'*					: ByRef xSubQuery7       : サブクエリ文字列（原価予算取得用）(OUT)
'*					: ByRef xSubQuery8       : サブクエリ文字列（原価実績(FROM 仕入伝票F)取得用）(OUT)
'*					: ByRef xSubQuery9       : サブクエリ文字列（原価実績(FROM 小口)取得用）(OUT)
'*					: ByRef xSubQuery10      : サブクエリ文字列（売上予測取得用）(OUT)
'*	備考			:
'*	更新履歴		: Rev 12.4.10 新勤怠管理3次フェーズ対応  by 池松
'*					: Rev 12.10.12 B_日別実働時間F→VB_日別実働時間_月給加算 by 吉村
'*                  : Rev 16.12.15   No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'************************************************************************
Dim xColNm_UriageJ  '売上実績取得対象カラム名
Dim xColNm_GenkaJ   '原価実績取得対象カラム名
Dim xGenkaDispFlg	'原価金額表示区分【0:本部仕入金額 / 1:店舗仕入金額】

'対象期間設定
Dim xGetsudoSta		'月度開始日
Dim xGetsudoEnd		'月度終了日
Dim xTmpDate	    '(日付計算用)
Dim xJDateEnd	    '実績期間終了日

	'取得期間の範囲を求める(月度開始日～システム日付前日)
	xGetsudoSta = apstrTaisyoF
	xGetsudoEnd = apstrTaisyoT
	
	'初期化(期間範囲終了日⇒月度末)
	xJDateEnd = xGetsudoEnd
	
	'xGatsudoFlg=0の場合(範囲が月初め～月終わり固定でない場合のみ、実績日を取得)
	'システム日付＞月度終了日の場合、実績期間(End)は月度終了日
	'システム日付＜月度終了日の場合、実績期間(End)はシステム日付-1日
	If xGatsudoFlg = 0 Then
		If FormatDateTime(apstrSysDate, 2) <= xGetsudoEnd Then
			xTmpDate = DateAdd("d", -1, apstrSysDate)
			xJDateEnd = Year(xTmpDate) & "/" & Right("00" & Month(xTmpDate), 2) & "/" & Right("00" & Day(xTmpDate), 2)
		End If
	End If
	
	'原価金額表示区分の設定
	xGenkaDispFlg = CLng(Request("rdoAmount"))
	
	'分析金額項目により、取得対象カラム名を設定(売上実績)
	Select Case CStr(xAnalyzeItem)
		Case "0" '総売上(税込)
			xColNm_UriageJ = "A_日別売上F.総売上 + A_日別売上F.消費税"
		Case "1" '総売上(税抜)
			xColNm_UriageJ = "A_日別売上F.総売上"
		Case "2" '純売上(税込)
			xColNm_UriageJ = "A_日別売上F.純売上 + A_日別売上F.消費税"
		Case "3" '純売上(税抜)
			xColNm_UriageJ = "A_日別売上F.純売上"
	End Select
	
	'分析金額項目、原価金額表示区分により取得カラム設定(原価実績)
	If xGenkaDispFlg = 0 Then
		'本部仕入金額
		If xAnalyzeItem = "1" or xAnalyzeItem = "3" Then
			'税抜
			xColNm_GenkaJ = "S_仕入伝票HF.伝票合計金額"
		Else
			'税込
			xColNm_GenkaJ = "S_仕入伝票HF.伝票合計金額 + S_仕入伝票HF.伝票外税消費税金額"
		End If
	Else
		'店舗仕入金額
		If xAnalyzeItem = "1" or xAnalyzeItem = "3" Then
			'税抜
			xColNm_GenkaJ = "S_仕入伝票HF.店舗伝票合計金額"
		Else
			'税込
			xColNm_GenkaJ = "S_仕入伝票HF.店舗伝票合計金額 + S_仕入伝票HF.店舗伝票外税消費税金額"
		End If
	End If
	
	'各サブクエリ生成
	' --- 売上予算取得サブクエリ(A_日別売上予算Fより / 取得期間：月度開始日～月度終了日)
    xSubQuery1 =               "LEFT JOIN "
    xSubQuery1 = xSubQuery1 & "( SELECT "
    xSubQuery1 = xSubQuery1 & "    A_日別売上予算F.企業CD, A_日別売上予算F.店舗CD, A_日別売上予算F.売上日, A_日別売上予算F.金額 AS 売上予算 "

    '予測期間 = 予測期間より予測 の場合、曜日別達成率×売上予算で予測を算出する
    If apintEstimateKind = 0 Then
    	xSubQuery1 = xSubQuery1 & ", CASE "
        xSubQuery1 = xSubQuery1 & "     (CASE Z.祝日祝前日区分 WHEN 0 THEN Z.曜日区分 "
        xSubQuery1 = xSubQuery1 & "           WHEN 1 THEN "
        If aplngHolidaysYoubiKubun = 0 Then
            xSubQuery1 = xSubQuery1 & " Z.曜日区分 " '考慮しない
        Else
            xSubQuery1 = xSubQuery1 & aplngHolidaysYoubiKubun
        End If
        xSubQuery1 = xSubQuery1 & "           WHEN 2 THEN "
        If aplngBHolidaysYoubiKubun = 0 Then
            xSubQuery1 = xSubQuery1 & " Z.曜日区分 " '考慮しない
        Else
            xSubQuery1 = xSubQuery1 & aplngBHolidaysYoubiKubun
        End If
        xSubQuery1 = xSubQuery1 & "           WHEN 3 THEN "
        If aplngHolidaysAndBHolidaysYoubiKubun = 0 Then
            xSubQuery1 = xSubQuery1 & " Z.曜日区分 " '考慮しない
        Else
            xSubQuery1 = xSubQuery1 & aplngHolidaysAndBHolidaysYoubiKubun
        End If
        xSubQuery1 = xSubQuery1 & "       END) "
        xSubQuery1 = xSubQuery1 & "       WHEN 1 THEN A_日別売上予算F.金額 * " & xArrWeekDayRate(0) & " "
		xSubQuery1 = xSubQuery1 & "       WHEN 2 THEN A_日別売上予算F.金額 * " & xArrWeekDayRate(1) & " "
		xSubQuery1 = xSubQuery1 & "       WHEN 3 THEN A_日別売上予算F.金額 * " & xArrWeekDayRate(2) & " "
		xSubQuery1 = xSubQuery1 & "       WHEN 4 THEN A_日別売上予算F.金額 * " & xArrWeekDayRate(3) & " "
		xSubQuery1 = xSubQuery1 & "       WHEN 5 THEN A_日別売上予算F.金額 * " & xArrWeekDayRate(4) & " "
		xSubQuery1 = xSubQuery1 & "       WHEN 6 THEN A_日別売上予算F.金額 * " & xArrWeekDayRate(5) & " "
		xSubQuery1 = xSubQuery1 & "       ELSE        A_日別売上予算F.金額 * " & xArrWeekDayRate(6) & " "
		xSubQuery1 = xSubQuery1 & "   END AS 売上予測 "
	End If
	
	xSubQuery1 = xSubQuery1 & "  FROM "  '過去実績取得のため、共通関数でテーブル名取得
	xSubQuery1 = xSubQuery1 & cfGetJissekiDataSubQuery("A_日別売上予算F",xGetsudoSta,xGetsudoEnd,apintFcKbn,apstrKigyoCd,apstrSvrUserId,9,xKigyoCd,apstrSelTenpo,"",False)
    xSubQuery1 = xSubQuery1 & "  INNER JOIN Z_年月日 AS Z ON A_日別売上予算F.売上日 = Z.年月日 "
	'店舗絞込み -- Sta
	xSubQuery1 = xSubQuery1 & "  INNER JOIN M_店舗 ON A_日別売上予算F.企業CD = M_店舗.企業CD "
	xSubQuery1 = xSubQuery1 & "  INNER JOIN ( "
	xSubQuery1 = xSubQuery1 &      cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, apstrKiten, xKigyoCd, apstrSelTenpo)
	xSubQuery1 = xSubQuery1 & "  ) WK_選択店舗 ON "
	xSubQuery1 = xSubQuery1 & "    M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	'店舗絞込み -- End
	xSubQuery1 = xSubQuery1 & "  WHERE "
	xSubQuery1 = xSubQuery1 & "      A_日別売上予算F.企業CD = " & xKigyoCd & " "
	xSubQuery1 = xSubQuery1 & "  AND M_店舗.店舗CD = " & xTenpoCd & " "
	xSubQuery1 = xSubQuery1 & "  AND A_日別売上予算F.売上日 >= '" & xGetsudoSta & "' "
	xSubQuery1 = xSubQuery1 & "  AND A_日別売上予算F.売上日 <= '" & xGetsudoEnd & "' "
	xSubQuery1 = xSubQuery1 & ") WK_売上予算F "
	xSubQuery1 = xSubQuery1 & "ON  FL.企業CD = WK_売上予算F.企業CD AND FL.店舗CD = WK_売上予算F.店舗CD AND FL.売上日 = WK_売上予算F.売上日 "
	' --- (1) 売上予算取得サブクエリ End
	
	' --- (2) 売上実績取得サブクエリ(A_日別売上Fより / 取得期間：月度開始日～実績日) Sta
	xSubQuery2 =              "LEFT JOIN "
	xSubQuery2 = xSubQuery2 & "( SELECT "
	xSubQuery2 = xSubQuery2 & "    A_日別売上F.企業CD, A_日別売上F.店舗CD, A_日別売上F.売上日, " & xColNm_UriageJ & " AS 売上実績 "
	xSubQuery2 = xSubQuery2 & "  FROM "  '過去実績取得のため、共通関数でテーブル名取得
	xSubQuery2 = xSubQuery2 & cfGetJissekiDataSubQuery("A_日別売上F",xGetsudoSta,xJDateEnd,apintFcKbn,apstrKigyoCd,apstrSvrUserId,9,xKigyoCd,apstrSelTenpo,"",False) 
	'店舗絞込み -- Sta
	xSubQuery2 = xSubQuery2 & "  INNER JOIN M_店舗 ON A_日別売上F.企業CD = M_店舗.企業CD "
	xSubQuery2 = xSubQuery2 & "  INNER JOIN ( "
	xSubQuery2 = xSubQuery2 &      cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, apstrKiten, xKigyoCd, apstrSelTenpo)
	xSubQuery2 = xSubQuery2 & "  ) WK_選択店舗 ON "
	xSubQuery2 = xSubQuery2 & "    M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	'店舗絞込み -- End
	xSubQuery2 = xSubQuery2 & "  WHERE "
	xSubQuery2 = xSubQuery2 & "      A_日別売上F.企業CD = " & xKigyoCd & " "
	xSubQuery2 = xSubQuery2 & "  AND M_店舗.店舗CD = " & xTenpoCd & " "
	xSubQuery2 = xSubQuery2 & "  AND A_日別売上F.売上日 >= '" & xGetsudoSta & "' "
	xSubQuery2 = xSubQuery2 & "  AND A_日別売上F.売上日 <= '" & xJDateEnd & "' "
	xSubQuery2 = xSubQuery2 & ") WK_売上F "
	xSubQuery2 = xSubQuery2 & "ON  FL.企業CD = WK_売上F.企業CD AND FL.店舗CD = WK_売上F.店舗CD AND FL.売上日 = WK_売上F.売上日 "
	' --- (2) 売上実績取得サブクエリ End
	
	' --- (3) 人件費予算取得サブクエリ(A_日別人件費予算Fより / 取得期間：月度開始日～月度終了日) Sta
	xSubQuery3 =			  "LEFT JOIN "
	xSubQuery3 = xSubQuery3 & "( SELECT "
	xSubQuery3 = xSubQuery3 & "    A_日別人件費予算F.企業CD, A_日別人件費予算F.店舗CD, A_日別人件費予算F.売上日, A_日別人件費予算F.金額 AS 人件費予算 "
	xSubQuery3 = xSubQuery3 & "  FROM "  '過去実績取得のため、共通関数でテーブル名取得
	xSubQuery3 = xSubQuery3 & cfGetJissekiDataSubQuery("A_日別人件費予算F",xGetsudoSta,xGetsudoEnd,apintFcKbn,apstrKigyoCd,apstrSvrUserId,9,xKigyoCd,apstrSelTenpo,"",False) 
	'店舗絞込み -- Sta
	xSubQuery3 = xSubQuery3 & "  INNER JOIN M_店舗 ON A_日別人件費予算F.企業CD = M_店舗.企業CD "
	xSubQuery3 = xSubQuery3 & "  INNER JOIN ( "
	xSubQuery3 = xSubQuery3 &      cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, apstrKiten, xKigyoCd, apstrSelTenpo)
	xSubQuery3 = xSubQuery3 & "  ) WK_選択店舗 ON "
	xSubQuery3 = xSubQuery3 & "    M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	'店舗絞込み -- End
	xSubQuery3 = xSubQuery3 & "  WHERE "
	xSubQuery3 = xSubQuery3 & "      A_日別人件費予算F.企業CD = " & xKigyoCd & " "
	xSubQuery3 = xSubQuery3 & "  AND M_店舗.店舗CD = " & xTenpoCd & " "
	xSubQuery3 = xSubQuery3 & "  AND A_日別人件費予算F.売上日 >= '" & xGetsudoSta & "' "
	xSubQuery3 = xSubQuery3 & "  AND A_日別人件費予算F.売上日 <= '" & xGetsudoEnd & "' "
	xSubQuery3 = xSubQuery3 & ") WK_人件費予算F "
	xSubQuery3 = xSubQuery3 & "ON  FL.企業CD = WK_人件費予算F.企業CD AND FL.店舗CD = WK_人件費予算F.店舗CD AND FL.売上日 = WK_人件費予算F.売上日 "
	' --- (3) 人件費予算取得サブクエリ End
	
	' --- (4) 人件費、PA人件費、実労働時間取得サブクエリ(B_日別実働時間Fより / 取得期間：月度開始日～実績日) Sta
	xSubQuery4 =              "LEFT JOIN "
	xSubQuery4 = xSubQuery4 & "( SELECT "
	xSubQuery4 = xSubQuery4 & "    日別実働時間.企業CD, 日別実働時間.店舗CD, 日別実働時間.年月日 "
	xSubQuery4 = xSubQuery4 & "   ,SUM(日別実働時間.人件費) as 人件費 "
	xSubQuery4 = xSubQuery4 & "   ,SUM(日別実働時間.PA人件費) as PA人件費 "
	xSubQuery4 = xSubQuery4 & "   ,SUM(日別実働時間.実労働時間) as 実労働時間 "
	xSubQuery4 = xSubQuery4 & "  FROM VB_日別実働時間_月給加算 AS 日別実働時間 "
	'店舗絞込み -- Sta
	xSubQuery4 = xSubQuery4 & "  INNER JOIN M_店舗 ON 日別実働時間.企業CD = M_店舗.企業CD "
	xSubQuery4 = xSubQuery4 & "  INNER JOIN ( "
	xSubQuery4 = xSubQuery4 &      cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, apstrKiten, xKigyoCd, apstrSelTenpo)
	xSubQuery4 = xSubQuery4 & "  ) WK_選択店舗 ON "
	xSubQuery4 = xSubQuery4 & "    M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	'店舗絞込み -- End
	xSubQuery4 = xSubQuery4 & "  WHERE "
	xSubQuery4 = xSubQuery4 & "      日別実働時間.企業CD = " & xKigyoCd & " "
	xSubQuery4 = xSubQuery4 & "  AND M_店舗.店舗CD = " & xTenpoCd & " "
	xSubQuery4 = xSubQuery4 & "  AND 日別実働時間.年月日 >= '" & xGetsudoSta & "' "
	xSubQuery4 = xSubQuery4 & "  AND 日別実働時間.年月日 <= '" & xJDateEnd & "' "
	xSubQuery4 = xSubQuery4 & "  GROUP BY "
	xSubQuery4 = xSubQuery4 & "   日別実働時間.企業CD, 日別実働時間.店舗CD, 日別実働時間.年月日 "
	xSubQuery4 = xSubQuery4 & ") WK_日別実働時間F "
	xSubQuery4 = xSubQuery4 & "  ON FL.企業CD = WK_日別実働時間F.企業CD "
	xSubQuery4 = xSubQuery4 & " AND FL.店舗CD = WK_日別実働時間F.店舗CD "
	xSubQuery4 = xSubQuery4 & " AND FL.売上日 = WK_日別実働時間F.年月日 "
	' --- (4) 人件費、PA人件費、実労働時間取得サブクエリ End
	
	
	'(5) 総ｼﾌﾄ人件費 / (6) PAｼﾌﾄ人件費
	Call asGetShiftSubQuery(xKigyoCd, xTenpoCd, xGetsudoSta, xGetsudoEnd, xSubQuery5, xSubQuery6)
	
	' --- (7) 原価予算取得サブクエリ(A_日別原価予算Fより / 取得期間：月度開始日～月度終了日) Sta
	xSubQuery7 =              "LEFT JOIN "
	xSubQuery7 = xSubQuery7 & "( SELECT "
	xSubQuery7 = xSubQuery7 & "    A_日別原価予算F.企業CD, A_日別原価予算F.店舗CD "
	xSubQuery7 = xSubQuery7 & "   ,A_日別原価予算F.売上日, A_日別原価予算F.金額 AS 原価予算 "
	xSubQuery7 = xSubQuery7 & "  FROM "  '過去実績取得のため、共通関数でテーブル名取得
	xSubQuery7 = xSubQuery7 & cfGetJissekiDataSubQuery("A_日別原価予算F",xGetsudoSta,xGetsudoEnd,apintFcKbn,apstrKigyoCd,apstrSvrUserId,9,xKigyoCd,apstrSelTenpo,"",False) 
	'店舗絞込み -- Sta
	xSubQuery7 = xSubQuery7 & "  INNER JOIN M_店舗 ON A_日別原価予算F.企業CD = M_店舗.企業CD "
	xSubQuery7 = xSubQuery7 & "  INNER JOIN ( "
	xSubQuery7 = xSubQuery7 &      cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, apstrKiten, xKigyoCd, apstrSelTenpo)
	xSubQuery7 = xSubQuery7 & "  ) WK_選択店舗 ON "
	xSubQuery7 = xSubQuery7 & "    M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	'店舗絞込み -- End
	xSubQuery7 = xSubQuery7 & "  WHERE "
	xSubQuery7 = xSubQuery7 & "      A_日別原価予算F.企業CD = " & xKigyoCd & " "
	xSubQuery7 = xSubQuery7 & "  AND M_店舗.店舗CD = " & xTenpoCd & " "
	xSubQuery7 = xSubQuery7 & "  AND A_日別原価予算F.売上日 >= '" & xGetsudoSta & "' "
	xSubQuery7 = xSubQuery7 & "  AND A_日別原価予算F.売上日 <= '" & xGetsudoEnd & "' "
	xSubQuery7 = xSubQuery7 & ") WK_原価予算F "
	xSubQuery7 = xSubQuery7 & "ON  FL.企業CD = WK_原価予算F.企業CD AND FL.店舗CD = WK_原価予算F.店舗CD AND FL.売上日 = WK_原価予算F.売上日 "
	' --- (7) 原価予算取得サブクエリEnd
	
	' --- (8) 原価実績取得サブクエリ(S_仕入伝票HFより / 取得期間：月度開始日～実績日) Sta
	xSubQuery8 =                "LEFT JOIN "
	xSubQuery8 = xSubQuery8 & "( SELECT "
	xSubQuery8 = xSubQuery8 & "    S_仕入伝票HF.企業CD, S_仕入伝票HF.店舗CD, S_仕入伝票HF.精算仕入日 "
	xSubQuery8 = xSubQuery8 & "   ,SUM(CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * (" & xColNm_GenkaJ & ")) AS 原価実績_仕入 "
	xSubQuery8 = xSubQuery8 & "  FROM W_S_仕入伝票HF_集約参照_合算データ AS S_仕入伝票HF "
	'店舗絞込み -- Sta
	xSubQuery8 = xSubQuery8 & "  INNER JOIN M_店舗 ON S_仕入伝票HF.企業CD = M_店舗.企業CD "
	xSubQuery8 = xSubQuery8 & "  INNER JOIN ( "
	xSubQuery8 = xSubQuery8 &      cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, apstrKiten, xKigyoCd, apstrSelTenpo)
	xSubQuery8 = xSubQuery8 & "  ) WK_選択店舗 ON "
	xSubQuery8 = xSubQuery8 & "    M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	'店舗絞込み -- End
	xSubQuery8 = xSubQuery8 & "    WHERE "
	xSubQuery8 = xSubQuery8 & "        S_仕入伝票HF.作成日時　= '" & apstrCreateDate & "'"
	xSubQuery8 = xSubQuery8 & "    AND S_仕入伝票HF.AspitID = '" & CStr(Session("AspitId")) & "'"
	xSubQuery8 = xSubQuery8 & "    AND S_仕入伝票HF.企業CD = " & xKigyoCd & " "
	xSubQuery8 = xSubQuery8 & "    AND M_店舗.店舗CD = " & xTenpoCd & " "
	xSubQuery8 = xSubQuery8 & "    AND S_仕入伝票HF.精算仕入日 >= '" & xGetsudoSta & "' "
	xSubQuery8 = xSubQuery8 & "    AND S_仕入伝票HF.精算仕入日 <= '" & xJDateEnd & "' "
	xSubQuery8 = xSubQuery8 & "    AND S_仕入伝票HF.経費区分 = 0 "
	xSubQuery8 = xSubQuery8 & "    GROUP BY S_仕入伝票HF.企業CD, S_仕入伝票HF.店舗CD, S_仕入伝票HF.精算仕入日 "
	xSubQuery8 = xSubQuery8 & ") WK_仕入伝票 "
	xSubQuery8 = xSubQuery8 & "ON FL.企業CD = WK_仕入伝票.企業CD AND FL.店舗CD = WK_仕入伝票.店舗CD AND FL.売上日 = WK_仕入伝票.精算仕入日 "
	' --- (8) 原価実績取得サブクエリ End
	
	' --- (9) 原価実績取得サブクエリ(F_小口現金出金Fより / 取得期間：月度開始日～実績日) Sta
	xSubQuery9 =               "LEFT JOIN "
	xSubQuery9 = xSubQuery9 & "( SELECT "
	xSubQuery9 = xSubQuery9 & "    F_小口現金出金F.企業CD, F_小口現金出金F.店舗CD, F_小口現金出金F.年月日 "
	xSubQuery9 = xSubQuery9 & "   ,SUM(F_小口現金出金F.金額) AS 原価実績_小口 "
	xSubQuery9 = xSubQuery9 & "  FROM F_小口現金出金F "
	xSubQuery9 = xSubQuery9 & "  LEFT JOIN M_小口現金科目 "
	xSubQuery9 = xSubQuery9 & "    ON F_小口現金出金F.企業CD = M_小口現金科目.企業CD AND F_小口現金出金F.科目CD = M_小口現金科目.科目CD "
	'店舗絞込み -- Sta
	xSubQuery9 = xSubQuery9 & "  INNER JOIN M_店舗 ON F_小口現金出金F.企業CD = M_店舗.企業CD "
	xSubQuery9 = xSubQuery9 & "  INNER JOIN ( "
	xSubQuery9 = xSubQuery9 &      cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, apstrKiten, xKigyoCd, apstrSelTenpo)
	xSubQuery9 = xSubQuery9 & "  ) WK_選択店舗 ON "
	xSubQuery9 = xSubQuery9 & "    M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	'店舗絞込み -- End
	xSubQuery9 = xSubQuery9 & "    WHERE "
	xSubQuery9 = xSubQuery9 & "        F_小口現金出金F.企業CD = " & xKigyoCd & " "
	xSubQuery9 = xSubQuery9 & "    AND M_店舗.店舗CD = " & xTenpoCd & " "
	xSubQuery9 = xSubQuery9 & "    AND F_小口現金出金F.年月日 >= '" & xGetsudoSta & "' "
	xSubQuery9 = xSubQuery9 & "    AND F_小口現金出金F.年月日 <= '" & xJDateEnd & "' "
	xSubQuery9 = xSubQuery9 & "    AND M_小口現金科目.経費区分 = 0 "
	xSubQuery9 = xSubQuery9 & "    GROUP BY F_小口現金出金F.企業CD, F_小口現金出金F.店舗CD, F_小口現金出金F.年月日 "
	xSubQuery9 = xSubQuery9 & ") WK_小口現金 "
	xSubQuery9 = xSubQuery9 & "ON FL.企業CD = WK_小口現金.企業CD AND FL.店舗CD = WK_小口現金.店舗CD AND FL.売上日 = WK_小口現金.年月日 "
	' --- (9) 原価実績取得サブクエリ End
	
	' --- (10) 売上予測取得サブクエリ(A_日別売上予測Fより / 取得期間：月度開始日～月度終了日)
	xSubQuery10 =               "LEFT JOIN "
	xSubQuery10 = xSubQuery10 & "( SELECT "
	xSubQuery10 = xSubQuery10 & "    A_日別売上予測F.企業CD, A_日別売上予測F.店舗CD, A_日別売上予測F.売上日 "
	xSubQuery10 = xSubQuery10 & "   ,A_日別売上予測F.金額 AS 売上予測 "
	xSubQuery10 = xSubQuery10 & "  FROM " '過去実績取得のため、共通関数でテーブル名取得
	xSubQuery10 = xSubQuery10 & cfGetJissekiDataSubQuery("A_日別売上予測F",xGetsudoSta,xJDateEnd,apintFcKbn,apstrKigyoCd,apstrSvrUserId,9,xKigyoCd,apstrSelTenpo,"",False) 
	'店舗絞込み -- Sta
	xSubQuery10 = xSubQuery10 & "  INNER JOIN M_店舗 ON A_日別売上予測F.企業CD = M_店舗.企業CD "
	xSubQuery10 = xSubQuery10 & "  INNER JOIN ( "
	xSubQuery10 = xSubQuery10 &      cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, apstrKiten, xKigyoCd, apstrSelTenpo)
	xSubQuery10 = xSubQuery10 & "  ) WK_選択店舗 ON "
	xSubQuery10 = xSubQuery10 & "    M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	'店舗絞込み -- End
	xSubQuery10 = xSubQuery10 & "  WHERE "
	xSubQuery10 = xSubQuery10 & "        A_日別売上予測F.企業CD = " & xKigyoCd & " "
	xSubQuery10 = xSubQuery10 & "    AND M_店舗.店舗CD = " & xTenpoCd & " "
	xSubQuery10 = xSubQuery10 & "    AND A_日別売上予測F.売上日 >= '" & xGetsudoSta & "' "
	xSubQuery10 = xSubQuery10 & "    AND A_日別売上予測F.売上日 <= '" & xGetsudoEnd & "' "
	xSubQuery10 = xSubQuery10 & ") WK_売上予測F "
	xSubQuery10 = xSubQuery10 & "ON FL.企業CD = WK_売上予測F.企業CD AND FL.店舗CD = WK_売上予測F.店舗CD AND FL.売上日 = WK_売上予測F.売上日 "
	' --- (10) 原価実績取得サブクエリ End
End Sub

Function afGetAverageSalaryAndYosanCostRate(ByVal vKigyoCd,ByVal vTenpoCd, ByVal vWorkCreateDate, ByVal vWorkPlanOutputKubun, ByRef rAverageSalary, ByRef rYosanCostRate)
'************************************************************************
'*	関数名			: Sub afGetAverageSalaryAndYosanCostRate
'*	機能概要		: 平均時給、予算人件費率の取得関数
'*	引数			: ByVal vKigyoCd                : 企業CD
'*	    			: ByVal vTenpoCd                : 店舗CD
'*	    			: ByVal vWorkCreateDate         : ワーク作成日時
'*	    			: ByVal vWorkPlanOutputKubun    : 勤怠予定出力区分
'*					: ByRef rAverageSalary          : 平均時給(OUT)
'*					: ByRef rYosanCostRate          : 予算人件費率(OUT)
'*	備考			: 
'*	更新履歴		: Rev 16.12.15   No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'*                  : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************    
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xResultTbl()
    Dim xResultCnt
    
    Dim xJinkenCostYosan '人件費予算
    Dim xUriageYosan     '売上予算
    Dim xWorkTime        '労働時間

    afGetAverageSalaryAndYosanCostRate = False

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "     SELECT "
    xSql = xSql & "       ISNULL(SUM(SVA.人件費予算), 0) "
    xSql = xSql & "       ,ISNULL(SUM(SVA.売上予算), 0)"
    If vWorkPlanOutputKubun = P_CON_WORK_PLAN_OUTPUT_KUBUN_SHIFT Then
        xSql = xSql & "       , ISNULL(SUM(TMP_人員配置.労働時間), 0) "
        xSql = xSql & "     FROM SVA_FL管理表 AS SVA WITH(NOLOCK) "
        xSql = xSql & "       LEFT JOIN ( SELECT E_人員配置F.企業CD  "
        xSql = xSql & "                         , E_人員配置F.店舗CD "
        xSql = xSql & "                         , E_人員配置F.年月日 "
        xSql = xSql & "                         , SUM(E_人員配置F.労働時間) AS 労働時間 "
        xSql = xSql & "                   FROM E_人員配置F WITH(NOLOCK) "
        xSql = xSql & "                   INNER JOIN M_店舗 WITH(NOLOCK)"
        xSql = xSql & "                      ON E_人員配置F.企業CD = M_店舗.企業CD "
        xSql = xSql & "                     AND E_人員配置F.店舗CD = M_店舗.店舗CD "
        xSql = xSql & "                   INNER JOIN M_社員 WITH(NOLOCK)"
        xSql = xSql & "                      ON E_人員配置F.企業CD = M_社員.企業CD "
        xSql = xSql & "                     AND E_人員配置F.店舗CD = M_社員.店舗CD "
        xSql = xSql & "                     AND E_人員配置F.社員CD = M_社員.社員CD "
        xSql = xSql & "                   WHERE E_人員配置F.企業CD = ? "
        xSql = xSql & "                   AND E_人員配置F.店舗CD = ? "
        Call xParameterList.AddNumeric(vKigyoCd, 8, 0)          '企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(vTenpoCd, 4, 0)          '店舗CD, numeric(4, 0)
        xSql = xSql & "                   GROUP BY E_人員配置F.企業CD "
        xSql = xSql & "                         , E_人員配置F.店舗CD "
        xSql = xSql & "                         , E_人員配置F.年月日 "
        xSql = xSql & "                 ) TMP_人員配置 "
        xSql = xSql & "         ON TMP_人員配置.企業CD = SVA.企業CD "
        xSql = xSql & "        AND TMP_人員配置.店舗CD = SVA.店舗CD "
        xSql = xSql & "        AND TMP_人員配置.年月日 = SVA.売上日 "
    Else
        xSql = xSql & "       , ISNULL(SUM(B_勤怠予定データ.社員H + B_勤怠予定データ.PAH), 0) "
        xSql = xSql & "     FROM SVA_FL管理表 AS SVA WITH(NOLOCK)  "
        xSql = xSql & "       LEFT JOIN B_勤怠予定データ WITH(NOLOCK) "
        xSql = xSql & "         ON B_勤怠予定データ.企業CD = SVA.企業CD "
        xSql = xSql & "        AND B_勤怠予定データ.店舗CD = SVA.店舗CD "
        xSql = xSql & "        AND B_勤怠予定データ.年月日 = SVA.売上日 "
    End If

    xSql = xSql & "     WHERE SVA.SESSIONID = ? "
    xSql = xSql & "       AND SVA.作成日時 = ? "
    xSql = xSql & "       AND SVA.ｻｰﾊﾞｰ名 = ? "
	xSql = xSql & "       AND SVA.企業CD = ? "
	xSql = xSql & "       AND SVA.店舗CD = ? "
	xSql = xSql & "       AND SVA.月計ﾌﾗｸﾞ = 2 "
    Call xParameterList.AddVarchar(apstrSessionID, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(vWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(vTenpoCd, 4, 0)          '店舗CD, numeric(4, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xResultCnt, xResultTbl, "afGetAverageSalaryAndYosanCostRate(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS

        xJinkenCostYosan = cfTryCCur(xResultTbl(0,0), 0)
        xUriageYosan     = cfTryCCur(xResultTbl(1,0), 0)
        xWorkTime        = cfTryCCur(xResultTbl(2,0), 0)

        '平均時給を算出
        If xJinkenCostYosan = 0 Or xWorkTime = 0 Then
            rAverageSalary = 0
        Else
            rAverageSalary = xJinkenCostYosan / xWorkTime
        End If

        '予算人件費率を算出
        If xJinkenCostYosan = 0 Or xUriageYosan = 0 Then
            rYosanCostRate = 0
        Else
            rYosanCostRate = xJinkenCostYosan / xUriageYosan
        End If

    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            Call asErrorHTML(SQL_NG)
        Else
            Call asErrorHTML(G_CON_RESULT_CODE_NG)
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing

    afGetAverageSalaryAndYosanCostRate = True

End Function

Function afUpdateYosanWorkTime(ByVal vKigyoCd,ByVal vTenpoCd, ByVal vWorkCreateDate, ByVal vAverageSalary)
'************************************************************************
'*	関数名			: Sub afUpdateYosanWorkTime
'*	機能概要		: 予算労働時間、予実差更新用関数
'*	引数			: ByVal vKigyoCd                : 企業CD
'*	    			: ByVal vTenpoCd                : 店舗CD
'*	    			: ByVal vWorkCreateDate         : ワーク作成日時
'*	    			: ByVal vAverageSalary          : 平均時給
'*	備考			:
'*	更新履歴		: Rev 16.12.15   No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'************************************************************************    
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xCnt
    
    afUpdateYosanWorkTime = False

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " UPDATE SVA_FL管理表 "
    xSql = xSql & " SET "
    If vAverageSalary = 0 Then
        xSql = xSql & "   予算労働時間 = 0 "
        xSql = xSql & "   , 予実差 = 実労働時間 "
    Else
        xSql = xSql & "   予算労働時間 = ROUND(CASE WHEN 売上日 >= ? THEN 売上予測 ELSE 売上実績 END * (COALESCE(人件費予算 / NULLIF(売上予算, 0) , 0)) / ?, 2) "
        xSql = xSql & "   , 予実差 = ROUND(実労働時間 - (CASE WHEN 売上日 >= ? THEN 売上予測 ELSE 売上実績 END * (COALESCE(人件費予算 / NULLIF(売上予算, 0) , 0)) / ?), 2) "
        Call xParameterList.AddVarchar(DateValue(apstrSysDate), 19)        '日付, varchar(19)
        Call xParameterList.AddMoney(vAverageSalary)                       '平均時給, Money
        Call xParameterList.AddVarchar(DateValue(apstrSysDate), 19)        '日付, varchar(19)
        Call xParameterList.AddMoney(vAverageSalary)                       '平均時給, Money
    End If
    xSql = xSql & " FROM SVA_FL管理表 "
    xSql = xSql & " WHERE SVA_FL管理表.SESSIONID = ? "
    xSql = xSql & "   AND SVA_FL管理表.作成日時 = ? "
    xSql = xSql & "   AND SVA_FL管理表.ｻｰﾊﾞｰ名 = ? "
	xSql = xSql & "   AND SVA_FL管理表.企業CD = ? "
	xSql = xSql & "   AND SVA_FL管理表.店舗CD = ? "
	xSql = xSql & "   AND SVA_FL管理表.月計ﾌﾗｸﾞ = 2 "
    Call xParameterList.AddVarchar(apstrSessionID, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(vWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(vTenpoCd, 4, 0)          '店舗CD, numeric(4, 0)

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afUpdateYosanWorkTime(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            Call asErrorHTML(SQL_NG)
        Else
            Call asErrorHTML(G_CON_RESULT_CODE_NG)
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing
    
    afUpdateYosanWorkTime = True

End Function

Sub asGetShiftSubQuery(ByVal xKigyoCd, ByVal xTenpoCd, ByVal xGetsudoSta, ByVal xGetsudoEnd, ByRef xQuery1, ByRef xQuery2)
'************************************************************************
'*	関数名			: Sub asGetShiftSubQuery
'*	機能概要		: シフト人件費取得用サブクエリ
'*	引数			: ByVal xKigyoCd         : 企業CD
'*					: ByVal xTenpoCd         : 店舗CD
'*					: ByVal xGetsudoSta      : 月度開始日
'*					: ByVal xGetsudoEnd      : 月度終了日
'*					: ByRef xQuery1          : サブクエリ文字列（総シフト人件費取得用）(OUT)
'*					: ByRef xQuery2          : サブクエリ文字列（PAシフト取得用）(OUT)
'*	備考			:
'*	更新履歴		: Rev 12.4.18  新勤怠管理3次フェーズ対応  by 池松
'*					: Rev 12.6.13  月給人件費の応援対応       by 西野
'*					: Rev 12.10.15 休暇の日割り月給人件費対応 by 吉村
'************************************************************************
	'再計算時にシフト人件費取得サブクエリのみ使用するため、
	'asGetSubQueryForUpdWkDataより分離(曜日別達成率、分析金額等は不要なため)。
	
	' --- (5) 総ｼﾌﾄ人件費取得サブクエリ(E_人員配置F、E_月給人件費Fより / 取得期間：月度開始日～月度終了日) Sta
    xQuery1 =           "LEFT JOIN "
    xQuery1 = xQuery1 & "( SELECT "
    xQuery1 = xQuery1 & "    WK_ｼﾌﾄ.企業CD, WK_ｼﾌﾄ.店舗CD, WK_ｼﾌﾄ.年月日 "
    xQuery1 = xQuery1 & "   ,SUM(WK_ｼﾌﾄ.人件費) + SUM(ISNULL(WK_ｼﾌﾄ.日割人件費,0)) AS 総ｼﾌﾄ人件費 "
    If aplngOutputType = P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY Then
        xQuery1 = xQuery1 & "   ,SUM(シフト時間) AS シフト時間 "
    End If
    xQuery1 = xQuery1 & "  FROM "  
	xQuery1 = xQuery1 & "  ( SELECT "  
    xQuery1 = xQuery1 & "       M_社員.企業CD, E_人員配置F.店舗CD, E_人員配置F.年月日 "
    xQuery1 = xQuery1 & "      ,CASE WHEN E_人員配置F.種別 = 0"
    xQuery1 = xQuery1 & "            THEN ISNULL(E_人員配置F.人件費, 0)"
    xQuery1 = xQuery1 & "            ELSE 0"
    xQuery1 = xQuery1 & "       END AS 人件費 "
    xQuery1 = xQuery1 & "      ,CASE WHEN E_人員配置F.年月日 = E_月給人件費F.実績月末日 "
    xQuery1 = xQuery1 & "            THEN (CASE WHEN 種別 = 0"
    xQuery1 = xQuery1 & "                       THEN ISNULL(E_月給人件費F.月末人件費, 0) * E_人員配置F.店舗労働時間/NULLIF(当日配置.当日労働時間,0)"
    xQuery1 = xQuery1 & "                       ELSE ISNULL(E_月給人件費F.月末人件費, 0)"
    xQuery1 = xQuery1 & "                  END) "
    xQuery1 = xQuery1 & "            ELSE (CASE WHEN 種別 = 0"
    xQuery1 = xQuery1 & "                       THEN ISNULL(E_月給人件費F.日割人件費, 0) * E_人員配置F.店舗労働時間/NULLIF(当日配置.当日労働時間,0)"
    xQuery1 = xQuery1 & "                       ELSE ISNULL(E_月給人件費F.日割人件費, 0)"
    xQuery1 = xQuery1 & "                  END) "
    xQuery1 = xQuery1 & "       END AS 日割人件費 "
    If aplngOutputType = P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY Then
        xQuery1 = xQuery1 & "      ,当日配置.当日労働時間 AS シフト時間 "
    End If
    xQuery1 = xQuery1 & "    FROM M_社員 "
    xQuery1 = xQuery1 & "    LEFT JOIN "
    xQuery1 = xQuery1 & "              (SELECT E_人員配置F.企業CD,社員CD,年月日,E_人員配置F.店舗CD,VM_勤怠基本勤務区分設定.種別,SUM(労働時間)店舗労働時間,SUM(人件費)人件費 "
    xQuery1 = xQuery1 & "                 FROM E_人員配置F "
    xQuery1 = xQuery1 & "                 LEFT JOIN "
    xQuery1 = xQuery1 & "                      VM_勤怠基本勤務区分設定 "
    xQuery1 = xQuery1 & "                   ON E_人員配置F.企業CD   = VM_勤怠基本勤務区分設定.企業CD "
    xQuery1 = xQuery1 & "                  AND E_人員配置F.店舗CD   = VM_勤怠基本勤務区分設定.店舗CD "
    xQuery1 = xQuery1 & "                  AND E_人員配置F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "  
    xQuery1 = xQuery1 & "                WHERE E_人員配置F.企業CD = " & xKigyoCd & " "
    xQuery1 = xQuery1 & "                  AND E_人員配置F.店舗CD = " & xTenpoCd & " "
    xQuery1 = xQuery1 & "                  AND E_人員配置F.年月日 >= '" & xGetsudoSta & "' "
    xQuery1 = xQuery1 & "                  AND E_人員配置F.年月日 <= '" & xGetsudoEnd & "' "
    xQuery1 = xQuery1 & "                GROUP BY E_人員配置F.企業CD,社員CD,年月日,E_人員配置F.店舗CD,VM_勤怠基本勤務区分設定.種別 "
    xQuery1 = xQuery1 & "               )E_人員配置F "
    xQuery1 = xQuery1 & "           ON M_社員.企業CD = E_人員配置F.企業CD AND M_社員.社員CD = E_人員配置F.社員CD "
	'社員 月給人件費
	xQuery1 = xQuery1 & "    LEFT JOIN "
	xQuery1 = xQuery1 & "              (SELECT 企業CD,社員CD,月度開始日,月度終了日,実績月末日,月末人件費,日割人件費 "
    xQuery1 = xQuery1 & "                 FROM E_月給人件費F "
    xQuery1 = xQuery1 & "                WHERE 企業CD = " & xKigyoCd & " "
    xQuery1 = xQuery1 & "               )E_月給人件費F "	
	xQuery1 = xQuery1 & "           ON E_人員配置F.企業CD  = E_月給人件費F.企業CD "
	xQuery1 = xQuery1 & "          AND E_人員配置F.社員CD  = E_月給人件費F.社員CD "
	xQuery1 = xQuery1 & "          AND E_人員配置F.年月日 >= E_月給人件費F.月度開始日 "
	xQuery1 = xQuery1 & "          AND E_人員配置F.年月日 <= E_月給人件費F.月度終了日 "
    '社員 全労働時間/日
    xQuery1 = xQuery1 & "    LEFT JOIN "
    xQuery1 = xQuery1 & "              (SELECT 企業CD,社員CD,年月日,SUM(労働時間)当日労働時間 "
    xQuery1 = xQuery1 & "                 FROM E_人員配置F "
    xQuery1 = xQuery1 & "                WHERE 企業CD = " & xKigyoCd & " "
    xQuery1 = xQuery1 & "                  AND E_人員配置F.年月日 >= '" & xGetsudoSta & "' "
    xQuery1 = xQuery1 & "                  AND E_人員配置F.年月日 <= '" & xGetsudoEnd & "' "
    xQuery1 = xQuery1 & "                GROUP BY 企業CD,社員CD,年月日 "
    xQuery1 = xQuery1 & "               )当日配置 "
    xQuery1 = xQuery1 & "           ON E_人員配置F.企業CD = 当日配置.企業CD AND E_人員配置F.社員CD = 当日配置.社員CD AND E_人員配置F.年月日 = 当日配置.年月日 "
    '店舗絞込み -- Sta
    xQuery1 = xQuery1 & "  INNER JOIN M_店舗 ON M_社員.企業CD = M_店舗.企業CD "
	xQuery1 = xQuery1 & "  INNER JOIN ( "
	xQuery1 = xQuery1 &      cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, apstrKiten, xKigyoCd, apstrSelTenpo)
	xQuery1 = xQuery1 & "  ) WK_選択店舗 ON "
	xQuery1 = xQuery1 & "    M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	'店舗絞込み -- End
    xQuery1 = xQuery1 & "    WHERE "
    xQuery1 = xQuery1 & "        M_社員.企業CD = " & xKigyoCd & " "
    xQuery1 = xQuery1 & "    AND M_店舗.店舗CD = " & xTenpoCd & " "
	xQuery1 = xQuery1 & "    AND E_人員配置F.年月日 >= '" & xGetsudoSta & "' "
    xQuery1 = xQuery1 & "    AND E_人員配置F.年月日 <= '" & xGetsudoEnd & "' "
    xQuery1 = xQuery1 & "  ) WK_ｼﾌﾄ "
    xQuery1 = xQuery1 & "  GROUP BY WK_ｼﾌﾄ.企業CD, WK_ｼﾌﾄ.店舗CD, WK_ｼﾌﾄ.年月日 "


    xQuery1 = xQuery1 & ") WK_総ｼﾌﾄ人件費 "
    xQuery1 = xQuery1 & "ON FL.企業CD = WK_総ｼﾌﾄ人件費.企業CD AND FL.店舗CD = WK_総ｼﾌﾄ人件費.店舗CD AND FL.売上日 = WK_総ｼﾌﾄ人件費.年月日 "
    ' --- (5) 総ｼﾌﾄ人件費取得サブクエリ End
	
	' --- (6) PAｼﾌﾄ人件費取得サブクエリ(E_人員配置F、E_月給人件費Fより / 取得期間：月度開始日～月度終了日) Sta
    xQuery2 =           "LEFT JOIN "
    xQuery2 = xQuery2 & "( SELECT "
    xQuery2 = xQuery2 & "    WK_PAｼﾌﾄ.企業CD, WK_PAｼﾌﾄ.店舗CD, WK_PAｼﾌﾄ.年月日 "
    xQuery2 = xQuery2 & "   ,SUM(WK_PAｼﾌﾄ.人件費) + SUM(ISNULL(WK_PAｼﾌﾄ.日割人件費,0)) AS PAｼﾌﾄ人件費 "
    xQuery2 = xQuery2 & "  FROM "  
    xQuery2 = xQuery2 & "  ( SELECT "  
    xQuery2 = xQuery2 & "       M_社員.企業CD, E_人員配置F.店舗CD, M_社員.社員区分, E_人員配置F.年月日 "
    xQuery2 = xQuery2 & "      ,CASE WHEN E_人員配置F.種別 = 0"
    xQuery2 = xQuery2 & "            THEN ISNULL(E_人員配置F.人件費, 0)"
    xQuery2 = xQuery2 & "            ELSE 0"
    xQuery2 = xQuery2 & "       END AS 人件費 "
    xQuery2 = xQuery2 & "      ,CASE WHEN E_人員配置F.年月日 = E_月給人件費F.実績月末日 "
    xQuery2 = xQuery2 & "            THEN (CASE WHEN 種別 = 0"
    xQuery2 = xQuery2 & "                       THEN ISNULL(E_月給人件費F.月末人件費, 0) * E_人員配置F.店舗労働時間/NULLIF(当日配置.当日労働時間,0)"
    xQuery2 = xQuery2 & "                       ELSE ISNULL(E_月給人件費F.月末人件費, 0)"
    xQuery2 = xQuery2 & "                  END) "
    xQuery2 = xQuery2 & "            ELSE (CASE WHEN 種別 = 0"
    xQuery2 = xQuery2 & "                       THEN ISNULL(E_月給人件費F.日割人件費, 0) * E_人員配置F.店舗労働時間/NULLIF(当日配置.当日労働時間,0)"
    xQuery2 = xQuery2 & "                       ELSE ISNULL(E_月給人件費F.日割人件費, 0)"
    xQuery2 = xQuery2 & "                  END) "
    xQuery2 = xQuery2 & "       END AS 日割人件費 "
    xQuery2 = xQuery2 & "    FROM M_社員 "
    xQuery2 = xQuery2 & "    LEFT JOIN "
    xQuery2 = xQuery2 & "              (SELECT E_人員配置F.企業CD,社員CD,年月日,E_人員配置F.店舗CD,VM_勤怠基本勤務区分設定.種別,SUM(労働時間)店舗労働時間,SUM(人件費)人件費 "
    xQuery2 = xQuery2 & "                 FROM E_人員配置F "
    xQuery2 = xQuery2 & "                 LEFT JOIN "
    xQuery2 = xQuery2 & "                      VM_勤怠基本勤務区分設定 "
    xQuery2 = xQuery2 & "                   ON E_人員配置F.企業CD   = VM_勤怠基本勤務区分設定.企業CD "
    xQuery2 = xQuery2 & "                  AND E_人員配置F.店舗CD   = VM_勤怠基本勤務区分設定.店舗CD "
    xQuery2 = xQuery2 & "                  AND E_人員配置F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "  
    xQuery2 = xQuery2 & "                WHERE E_人員配置F.企業CD = " & xKigyoCd & " "
    xQuery2 = xQuery2 & "                  AND E_人員配置F.店舗CD = " & xTenpoCd & " "
    xQuery2 = xQuery2 & "                  AND E_人員配置F.年月日 >= '" & xGetsudoSta & "' "
    xQuery2 = xQuery2 & "                  AND E_人員配置F.年月日 <= '" & xGetsudoEnd & "' "
    xQuery2 = xQuery2 & "                GROUP BY E_人員配置F.企業CD,社員CD,年月日,E_人員配置F.店舗CD,VM_勤怠基本勤務区分設定.種別 "
    xQuery2 = xQuery2 & "               )E_人員配置F "
    xQuery2 = xQuery2 & "           ON M_社員.企業CD = E_人員配置F.企業CD AND M_社員.社員CD = E_人員配置F.社員CD "
	'PA 月給人件費
	xQuery2 = xQuery2 & "    LEFT JOIN "
	xQuery2 = xQuery2 & "              (SELECT 企業CD,社員CD,月度開始日,月度終了日,実績月末日,月末人件費,日割人件費 "
    xQuery2 = xQuery2 & "                 FROM E_月給人件費F "
    xQuery2 = xQuery2 & "                WHERE E_月給人件費F.企業CD = " & xKigyoCd & " "
    xQuery2 = xQuery2 & "               )E_月給人件費F "	
	xQuery2 = xQuery2 & "           ON E_人員配置F.企業CD  = E_月給人件費F.企業CD "
	xQuery2 = xQuery2 & "          AND E_人員配置F.社員CD  = E_月給人件費F.社員CD "
	xQuery2 = xQuery2 & "          AND E_人員配置F.年月日 >= E_月給人件費F.月度開始日 "
	xQuery2 = xQuery2 & "          AND E_人員配置F.年月日 <= E_月給人件費F.月度終了日 "
	'PA 全労働時間/日
    xQuery2 = xQuery2 & "    LEFT JOIN "
    xQuery2 = xQuery2 & "              (SELECT 企業CD,社員CD,年月日,SUM(労働時間)当日労働時間 "
    xQuery2 = xQuery2 & "                 FROM E_人員配置F "
    xQuery2 = xQuery2 & "                WHERE 企業CD = " & xKigyoCd & " "
    xQuery2 = xQuery2 & "                  AND E_人員配置F.年月日 >= '" & xGetsudoSta & "' "
    xQuery2 = xQuery2 & "                  AND E_人員配置F.年月日 <= '" & xGetsudoEnd & "' "
    xQuery2 = xQuery2 & "                GROUP BY 企業CD,社員CD,年月日 "
    xQuery2 = xQuery2 & "               )当日配置 "
    xQuery2 = xQuery2 & "           ON E_人員配置F.企業CD = 当日配置.企業CD AND E_人員配置F.社員CD = 当日配置.社員CD AND E_人員配置F.年月日 = 当日配置.年月日 "
    '店舗絞込み -- Sta
    xQuery2 = xQuery2 & "  INNER JOIN M_店舗 ON M_社員.企業CD = M_店舗.企業CD "
	xQuery2 = xQuery2 & "  INNER JOIN ( "
	xQuery2 = xQuery2 &      cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, apstrKiten, xKigyoCd, apstrSelTenpo)
	xQuery2 = xQuery2 & "  ) WK_選択店舗 ON "
	xQuery2 = xQuery2 & "    M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	'店舗絞込み -- End
    xQuery2 = xQuery2 & "    WHERE "
    xQuery2 = xQuery2 & "        M_社員.企業CD = " & xKigyoCd & " "
    xQuery2 = xQuery2 & "    AND M_店舗.店舗CD = " & xTenpoCd & " "
    xQuery2 = xQuery2 & "    AND M_社員.社員区分 > 0 "
	xQuery2 = xQuery2 & "    AND E_人員配置F.年月日 >= '" & xGetsudoSta & "' "
    xQuery2 = xQuery2 & "    AND E_人員配置F.年月日 <= '" & xGetsudoEnd & "' "
    xQuery2 = xQuery2 & "  ) WK_PAｼﾌﾄ "
    xQuery2 = xQuery2 & "  GROUP BY WK_PAｼﾌﾄ.企業CD, WK_PAｼﾌﾄ.店舗CD, WK_PAｼﾌﾄ.年月日 "
    xQuery2 = xQuery2 & ") WK_PAｼﾌﾄ人件費 "
    xQuery2 = xQuery2 & "ON FL.企業CD = WK_PAｼﾌﾄ人件費.企業CD AND FL.店舗CD = WK_PAｼﾌﾄ人件費.店舗CD AND FL.売上日 = WK_PAｼﾌﾄ人件費.年月日 "
	' --- (6) PAｼﾌﾄ人件費取得サブクエリ End

End Sub


Function afInsFLReportMonthlySumData(ByVal xKigyoCd, ByVal xTenpoCd, ByVal xAnalyzeItem, ByVal xArrWeekDayRate, _
                                     ByVal xAverageSalary, ByVal xYosanCostRate)
'************************************************************************
'*	関数名			: Function afInsFLReportMonthlySumData
'*	機能概要		: 月間計データを登録する
'*	引数			: ByVal xKigyoCd         : 企業CD
'*					: ByVal xTenpoCd         : 店舗CD
'*					: ByVal xAnalyzeItem     : 分析金額項目
'*					: ByVal xArrWeekDayRate  : 曜日別達成率
'*					: ByVal xAverageSalary   : 平均時給
'*					: ByVal xYosanCostRate   : 予算人件費率
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.4.17 新勤怠管理3次フェーズ対応  by 池松
'*                  : Rev 16.12.15   No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'*                  : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
Dim xSql
Dim xCnt
Dim xResultCode

'サブクエリ用SQL変数
Dim xSql_UriYos  	'売上予算取得用サブクエリ
Dim xSql_UriJis		'売上実績取得用サブクエリ
Dim xSql_JinYos		'人件費予算取得用サブクエリ
Dim xSql_JinJis		'総人件費実績取得用サブクエリ
Dim xSql_SfAll	    '総シフト人件費取得用サブクエリ
Dim xSql_SfPA		'PAシフト取得用サブクエリ
Dim xSql_GenYo	    '原価予算取得用サブクエリ
Dim xSql_GenJisS	'原価実績(FROM 仕入伝票F)取得用サブクエリ
Dim xSql_GenJisK	'原価実績(FROM 小口)取得用サブクエリ
Dim xSql_UriYosoku	'売上予測取得用サブクエリ

Dim xYosokuColNm    '売上予測取得カラム名

	'初期化
	afInsFLReportMonthlySumData = False
	
	'サブクエリ取得(取得範囲は月初日～月末日固定)
	Call asGetSubQueryForUpdWkData(xKigyoCd, xTenpoCd, xAnalyzeItem, 1, xArrWeekDayRate, _
								   xSql_UriYos, xSql_UriJis, xSql_JinYos, xSql_JinJis, _
								   xSql_SfAll, xSql_SfPA, xSql_GenYo, xSql_GenJisS, xSql_GenJisK, xSql_UriYosoku)
		
	'売上予測取得のカラム名を設定しておく
    If apintEstimateKind = 0 Then
		'① 予測期間 = 予測期間より予測 の場合
		xYosokuColNm = "WK_売上予算F.売上予測"
	Else
		'②予測期間="日別売上予測入力"の場合
		xYosokuColNm = "WK_売上予測F.売上予測"
	End If
	
	'SQL作成
	xSql = "INSERT INTO SVA_FL管理表 "
	xSql = xSql & "( SESSIONID,作成日時, ｻｰﾊﾞｰ名 "
	xSql = xSql & " ,企業CD,企業CDL,企業名称L,店舗CD,店舗名称,企業名称R,企業略称,月計ﾌﾗｸﾞ,対象日,予測期間,売上日 "
	xSql = xSql & " ,売上予算,売上達成率,売上予算差異, 売上着地見込 "
	xSql = xSql & " ,人件費予算,人件費達成率,人件費予算差異,人件費着地見込 "
    xSql = xSql & " ,原価予算,原価達成率,原価予算差異,原価着地見込 "
    If aplngOutputType = P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY Then
        xSql = xSql & " ,予測労働時間 "
        xSql = xSql & " ,実労働時間 "
        xSql = xSql & " ,シフト時間 "
        xSql = xSql & " ,予測差 "
        xSql = xSql & " ,予算達成必要労働時間 "
        xSql = xSql & " ,シフト調整必要時間 "
        xSql = xSql & " ,シフト予測労働時間 "
        xSql = xSql & " ,売上達成労働時間 "
        xSql = xSql & " ,売上予測労働時間 "
        xSql = xSql & " ,予算人件費率 "
        xSql = xSql & " ,平均時給 "
    End If
    xSql = xSql & " ,店舗表示順 "
	xSql = xSql & " ) "
	'INSERT値取得
	xSql = xSql & "  SELECT "
	xSql = xSql & "   '" & apstrSessionID & "' "
	xSql = xSql & "  ,'" & apstrSysDate & "' "
	xSql = xSql & "  ,'" & apstrServerName & "' "
	xSql = xSql & "  ,企業CD,企業CDL,企業名称L,店舗CD,店舗名称,企業名称R,企業略称,0,対象日,予測期間 " '月計ﾌﾗｸﾞ⇒"月間計"
	xSql = xSql & "  ,'9999/99/99' "  '売上日⇒ﾀﾞﾐｰ日付
	xSql = xSql & "  ,SUM(売上予算) "
	xSql = xSql & "  ,Round(ISNULL(100 * ISNULL(SUM(売上実績), 0) / NULLIF(ISNULL(SUM(売上予算), 0), 0) ,0), 1) "
	xSql = xSql & "  ,SUM(売上実績) - SUM(売上予算) "
	xSql = xSql & "  ,SUM(売上着地見込) "
	xSql = xSql & "  ,SUM(人件費予算) "
	xSql = xSql & "  ,Round(ISNULL(100 * ISNULL(SUM(総人件費), 0) / NULLIF(ISNULL(SUM(人件費予算), 0), 0) ,0), 1) "
	xSql = xSql & "  ,SUM(総人件費) - SUM(人件費予算) "
    xSql = xSql & "  ,SUM(人件費着地見込) "
	xSql = xSql & "  ,SUM(原価予算) "
	xSql = xSql & "  ,Round(ISNULL(100 * ISNULL(SUM(原価実績), 0) / NULLIF(ISNULL(SUM(原価予算), 0), 0) ,0), 1) "
	xSql = xSql & "  ,SUM(原価実績) - SUM(原価予算) "
    xSql = xSql & "  ,SUM(原価着地見込) "
    If aplngOutputType = P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY Then
        xSql = xSql & "  ,SUM(予測労働時間) "   '予測労働時間
        xSql = xSql & "  ,SUM(実労働時間) "     '実労働時間
        xSql = xSql & "  ,SUM(シフト時間) "     'シフト時間
        xSql = xSql & "  ,SUM(予測差) "         '予測差
        If  xAverageSalary = 0 Then
            xSql = xSql & " ,0 "                                        '予算達成必要労働時間
            xSql = xSql & " ,Round(0 - SUM(シフト予測労働時間), 2) "    'シフト調整必要時間
        Else
            xSql = xSql & " ,Round(SUM(売上着地見込) * " & xYosanCostRate & " / "& xAverageSalary &", 2) "    '予算達成必要労働時間      
            xSql = xSql & " ,Round(SUM(売上着地見込) * " & xYosanCostRate & " / "& xAverageSalary &" - SUM(シフト予測労働時間), 2) "     'シフト調整必要時間
        End If
        xSql = xSql & "  ,SUM(シフト予測労働時間) "             'シフト予測労働時間
        xSql = xSql & "  ,Round(SUM(売上達成労働時間), 2)"      '売上達成労働時間
        xSql = xSql & "  ,Round(SUM(売上予測労働時間), 2)"      '売上予測労働時間
        xSql = xSql & "  ,Round(100 * " & xYosanCostRate & ", 1) "    '予算人件費率
        xSql = xSql & "  ,Round(" & xAverageSalary & ", 1) "    '平均時給
    End If
	xSql = xSql & "    ,店舗表示順 "

	xSql = xSql & " FROM "
	xSql = xSql & " ( SELECT "
	xSql = xSql & "     FL.企業CD,FL.企業CDL,FL.企業名称L,FL.店舗CD,FL.店舗名称,FL.企業名称R,FL.企業略称,FL.対象日,FL.予測期間 " 
	xSql = xSql & "    ,ISNULL(WK_売上F.売上実績, 0) AS 売上実績 "
	xSql = xSql & "    ,ISNULL(WK_売上予算F.売上予算, 0) AS 売上予算 "
	xSql = xSql & "    ,ISNULL(WK_日別実働時間F.人件費, 0) AS 総人件費 "
	xSql = xSql & "    ,ISNULL(WK_人件費予算F.人件費予算, 0) AS 人件費予算 "
	xSql = xSql & "    ,ISNULL(WK_仕入伝票.原価実績_仕入, 0) + ISNULL(WK_小口現金.原価実績_小口, 0) AS 原価実績 "
	xSql = xSql & "    ,ISNULL(WK_原価予算F.原価予算, 0) AS 原価予算 "
	xSql = xSql & "    ,CASE WHEN FL.売上日 >= '" & DateValue(apstrSysDate) & "' THEN ISNULL(" & xYosokuColNm & ", 0) "
	xSql = xSql & "          ELSE ISNULL(WK_売上F.売上実績, 0) END AS 売上着地見込 "
    xSql = xSql & "    ,CASE WHEN FL.売上日 >= '" & DateValue(apstrSysDate) & "' THEN ISNULL(WK_総ｼﾌﾄ人件費.総ｼﾌﾄ人件費, 0) "
	xSql = xSql & "          ELSE ISNULL(WK_日別実働時間F.人件費, 0) END AS 人件費着地見込 "
    xSql = xSql & "    ,CASE WHEN FL.売上日 >= '" & DateValue(apstrSysDate) & "' THEN ISNULL(WK_原価予算F.原価予算, 0) "
	xSql = xSql & "          ELSE ISNULL(WK_仕入伝票.原価実績_仕入, 0) + ISNULL(WK_小口現金.原価実績_小口, 0) END AS 原価着地見込 "
    If aplngOutputType = P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY Then
	    xSql = xSql & "    ,ISNULL(ROUND(WK_日別実働時間F.実労働時間, 2), 0) AS 実労働時間 "
	    xSql = xSql & "    ,ISNULL(WK_総ｼﾌﾄ人件費.シフト時間, 0) AS シフト時間 "
	    xSql = xSql & "    ,CASE WHEN FL.売上日 >= '" & DateValue(apstrSysDate) & "' THEN ISNULL(FL.予算労働時間, 0) "
	    xSql = xSql & "          ELSE ISNULL(ROUND(WK_日別実働時間F.実労働時間, 2), 0) END AS 予測労働時間 "
	    xSql = xSql & "    ,CASE WHEN FL.売上日 >= '" & DateValue(apstrSysDate) & "' THEN ISNULL(WK_総ｼﾌﾄ人件費.シフト時間, 0) - ISNULL(FL.予算労働時間, 0) "
	    xSql = xSql & "          ELSE 0 END AS 予測差 " 
        xSql = xSql & "    ,CASE WHEN FL.売上日 >= '" & DateValue(apstrSysDate) & "' THEN ISNULL(WK_総ｼﾌﾄ人件費.シフト時間, 0) "
	    xSql = xSql & "          ELSE ISNULL(ROUND(WK_日別実働時間F.実労働時間, 2), 0) END AS シフト予測労働時間 "
        If xAverageSalary = 0 Then
            xSql = xSql & " ,0 AS 売上達成労働時間 "
            xSql = xSql & " ,0 AS 売上予測労働時間 "
        Else
            xSql = xSql & " ,ISNULL(WK_売上F.売上実績, 0) * " & xYosanCostRate & " / "& xAverageSalary &" AS 売上達成労働時間 "
            xSql = xSql & " ,ISNULL(" & xYosokuColNm & ", 0) * " & xYosanCostRate & " / "& xAverageSalary &" AS 売上予測労働時間 "
        End If
    End If
	xSql = xSql & "    ,FL.店舗表示順 "
	xSql = xSql & "   FROM SVA_FL管理表 FL "
	
	'サブクエリのJOIN
    xSql = xSql & xSql_UriYos	  '(1) 売上予算取得
    xSql = xSql & xSql_UriJis	  '(2) 売上実績取得
    xSql = xSql & xSql_JinYos	  '(3) 人件費予算取得
    xSql = xSql & xSql_JinJis	  '(4) 総人件費実績取得
    xSql = xSql & xSql_SfAll	  '(5) 総シフト人件費取得
    xSql = xSql & xSql_GenYo	  '(8) 原価予算取得
    xSql = xSql & xSql_GenJisS	  '(9) 原価実績(仕入伝票F)取得
    xSql = xSql & xSql_GenJisK	  '(10)原価実績(小口)取得
    
    '検索条件:予測期間="日別売上予測入力"の場合のみJOIN
    If apintEstimateKind = 1 Then
		xSql = xSql & xSql_UriYosoku	'(11)売上予測取得
	End If
	
	xSql = xSql & "   WHERE "
	xSql = xSql & "       FL.SESSIONID = '" & apstrSessionID & "' " 
	xSql = xSql & "   AND FL.作成日時 = '" & apstrSysDate & "' "
	xSql = xSql & "   AND FL.ｻｰﾊﾞｰ名 = '" & apstrServerName & "' "
	xSql = xSql & "   AND FL.企業CD = " & xKigyoCd
	xSql = xSql & "   AND FL.店舗CD = " & xTenpoCd
	xSql = xSql & " ) Wk_val "

	xSql = xSql & "GROUP BY 企業CD,企業CDL,企業名称L,店舗CD,店舗名称,企業名称R,企業略称,対象日,予測期間, 店舗表示順 "
	
	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xCnt, "afInsFLReportMonthlySumData(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            Call asErrorHTML(SQL_NG)
        Else
            Call asErrorHTML(G_CON_RESULT_CODE_NG)
        End If
        Exit Function
    End Select

	'戻り値設定
	afInsFLReportMonthlySumData = True
End Function


Function afInsFLReportDailySumData()
'************************************************************************
'*	関数名			: Function afInsFLReportDailySumData
'*	機能概要		: 月計データを登録する
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.4.10  新勤怠管理3次フェーズ対応  by 池松
'*                  : Rev 16.12.15 No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'*                  : Rev 21.4.12  No.209 売上管理　FL管理表の機能追加（s-1086） by 松尾
'************************************************************************
Dim xSql
Dim xCnt
Dim xResultCode
Dim xTmpDate	'集計期間終了日計算用
Dim xDateSta    '集計期間開始日(月度開始日)
Dim xDateEnd	'集計期間終了日(システム日付前日)

	'初期化
	afInsFLReportDailySumData = False
	
	'取得期間の範囲を求める(月度開始日～システム日付前日)
	'システム日付＞月度終了日の場合、実績期間(End)は月度終了日
	'システム日付＜月度終了日の場合、実績期間(End)はシステム日付-1日
	xDateSta = apstrTaisyoF
	xDateEnd = apstrTaisyoT
	If xDateSta <= apstrSysDate And apstrSysDate < xDateEnd Then
		xTmpDate = DateAdd("d", -1, apstrSysDate)
		xDateEnd = Year(xTmpDate) & "/" & Right("00" & Month(xTmpDate), 2) & "/" & Right("00" & Day(xTmpDate), 2)
	End If
	
	'SQL作成
	xSql = "INSERT INTO SVA_FL管理表 "
	xSql = xSql & "(SESSIONID,作成日時, ｻｰﾊﾞｰ名,企業CD,企業CDL, 企業名称L,店舗CD,店舗名称,企業名称R,企業略称,月計ﾌﾗｸﾞ, "
	xSql = xSql & " 対象日,予測期間,売上日,表示日付,曜日,売上予算,売上実績,売上予測,売上達成率,売上予測差異, "
	xSql = xSql & " 人件費予算,総人件費実績,総人件費率予算,総人件費率実績,総人件費率予測, "
	xSql = xSql & " PA人件費実績,PA人件費率予算,PA人件費率実績,PA人件費率予測, "
	xSql = xSql & " 総ｼﾌﾄ人件費,総ｼﾌﾄ人件費率予算,総ｼﾌﾄ人件費率実績,総ｼﾌﾄ人件費率予測, "
	xSql = xSql & " PAｼﾌﾄ人件費,PAｼﾌﾄ人件費率予算,PAｼﾌﾄ人件費率実績,PAｼﾌﾄ人件費率予測, "
	xSql = xSql & " 実労働時間,人時売上,原価予算,原価実績,原価率 "
    If aplngOutputType = P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY Then
        xSql = xSql & " ,予算労働時間 "
        xSql = xSql & " ,シフト時間 "
        xSql = xSql & " ,予実差 "
    End If
    xSql = xSql & " ,店舗表示順 "
	xSql = xSql & "  ) "
	'INSERT値取得
	xSql = xSql & "SELECT "
	xSql = xSql & " '" & apstrSessionID & "' "
	xSql = xSql & ",'" & apstrSysDate & "' "
	xSql = xSql & ",'" & apstrServerName & "' "
	xSql = xSql & ",企業CD "
	xSql = xSql & ",企業CDL "
	xSql = xSql & ",企業名称L "
	xSql = xSql & ",店舗CD "
	xSql = xSql & ",店舗名称 "
	xSql = xSql & ",企業名称R "
	xSql = xSql & ",企業略称 "
	xSql = xSql & ",1 " '月計ﾌﾗｸﾞ
	xSql = xSql & ",対象日 "
	xSql = xSql & ",予測期間 "
	xSql = xSql & ",'9999/99/99' "
	xSql = xSql & ",'月計' "
	xSql = xSql & ",NULL "
	xSql = xSql & ",SUM(売上予算) "
	xSql = xSql & ",SUM(売上実績) "
	xSql = xSql & ",SUM(売上予測) "
	xSql = xSql & ",Round(ISNULL(100 * SUM(売上実績) / NULLIF(SUM(売上予算), 0) ,0), 1) "	   '売上達成率:0除算回避
	xSql = xSql & ",SUM(売上予測差異) "
	xSql = xSql & ",SUM(人件費予算) "
	xSql = xSql & ",SUM(総人件費実績) "
	If aplngPersonalCostRateCalculateMethod = P_CON_TOTAL_PERSONAL_COST Then
		xSql = xSql & ",Round(ISNULL(100 * SUM(総人件費実績) / NULLIF(SUM(売上予算), 0) ,0), 1) "  '総人件費率予算：0除算回避
		xSql = xSql & ",Round(ISNULL(100 * SUM(総人件費実績) / NULLIF(SUM(売上実績), 0) ,0), 1) "  '総人件費率実績：0除算回避
		xSql = xSql & ",Round(ISNULL(100 * SUM(総人件費実績) / NULLIF(SUM(売上予測), 0) ,0), 1) "  '総人件費率予測：0除算回避
	Else
		xSql = xSql & ",Round(ISNULL(100 * SUM(人件費予算)   / NULLIF(SUM(売上予算), 0) ,0), 1) "  '総人件費率予算：0除算回避
		xSql = xSql & ",Round(ISNULL(100 * SUM(総人件費実績) / NULLIF(SUM(売上実績), 0) ,0), 1) "  '総人件費率実績：0除算回避
		xSql = xSql & ",Round(ISNULL(100 * SUM(人件費予算)   / NULLIF(SUM(売上予測), 0) ,0), 1) "  '総人件費率予測：0除算回避
	End If
	xSql = xSql & ",SUM(PA人件費実績) "
	xSql = xSql & ",Round(ISNULL(100 * SUM(PA人件費実績) / NULLIF(SUM(売上予算), 0) ,0), 1) "  'PA人件費率予算：0除算回避
	xSql = xSql & ",Round(ISNULL(100 * SUM(PA人件費実績) / NULLIF(SUM(売上実績), 0) ,0), 1) "  'PA人件費率実績：0除算回避
	xSql = xSql & ",Round(ISNULL(100 * SUM(PA人件費実績) / NULLIF(SUM(売上予測), 0) ,0), 1) "  'PA人件費率予測：0除算回避
	xSql = xSql & ",SUM(総ｼﾌﾄ人件費) "
	xSql = xSql & ",Round(ISNULL(100 * SUM(総ｼﾌﾄ人件費) / NULLIF(SUM(売上予算), 0) ,0), 1) "  '総ｼﾌﾄ人件費率予算：0除算回避
	xSql = xSql & ",Round(ISNULL(100 * SUM(総ｼﾌﾄ人件費) / NULLIF(SUM(売上実績), 0) ,0), 1) "  '総ｼﾌﾄ人件費率実績：0除算回避
	xSql = xSql & ",Round(ISNULL(100 * SUM(総ｼﾌﾄ人件費) / NULLIF(SUM(売上予測), 0) ,0), 1) "  '総ｼﾌﾄ人件費率予測：0除算回避
	xSql = xSql & ",SUM(PAｼﾌﾄ人件費) "
	xSql = xSql & ",Round(ISNULL(100 * SUM(PAｼﾌﾄ人件費) / NULLIF(SUM(売上予算), 0) ,0), 1) "  'PAｼﾌﾄ人件費率予算：0除算回避
	xSql = xSql & ",Round(ISNULL(100 * SUM(PAｼﾌﾄ人件費) / NULLIF(SUM(売上実績), 0) ,0), 1) "  'PAｼﾌﾄ人件費率実績：0除算回避
	xSql = xSql & ",Round(ISNULL(100 * SUM(PAｼﾌﾄ人件費) / NULLIF(SUM(売上予測), 0) ,0), 1) "  'PAｼﾌﾄ人件費率予測：0除算回避
	xSql = xSql & ",SUM(実労働時間) "
	xSql = xSql & ",Round(ISNULL(SUM(売上実績) / NULLIF(ROUND(SUM(実労働時間), 2), 0) ,0), 0) "  '人時売上：0除算回避
	xSql = xSql & ",SUM(原価予算) "
	xSql = xSql & ",SUM(原価実績) "
	xSql = xSql & ",Round(ISNULL(100 * SUM(原価実績) / NULLIF(SUM(売上実績), 0) ,0), 1) " 	  '売上実績：0除算回避
    If aplngOutputType = P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY Then
        xSql = xSql & ", SUM(予算労働時間) "
        xSql = xSql & ", SUM(シフト時間) "
        xSql = xSql & ", SUM(予実差) "
    End If
	xSql = xSql & ",店舗表示順 "
	xSql = xSql & "FROM SVA_FL管理表 "

	xSql = xSql & "WHERE "
	xSql = xSql & "    SESSIONID = '" & apstrSessionID & "' " 
	xSql = xSql & "AND 作成日時 = '" & apstrSysDate & "' "
	xSql = xSql & "AND ｻｰﾊﾞｰ名 = '" & apstrServerName & "' "
	xSql = xSql & "AND 売上日 >= '" & xDateSta & "' AND 売上日 <= '" & xDateEnd & "' "  '実績ﾃﾞｰﾀのみ合算
	xSql = xSql & "AND 月計ﾌﾗｸﾞ = 2 "													    '日計ﾃﾞｰﾀのみ合算
	xSql = xSql & "AND 企業CD = " & apstrWkKigyoCd & " "
	xSql = xSql & "GROUP BY 企業CD, 店舗CD, 企業CDL, 企業名称L, 店舗名称, 企業略称, 企業名称R, 対象日, 予測期間, 店舗表示順 "

	'SQL実行

    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xCnt, "afInsFLReportDailySumData(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            Call asErrorHTML(SQL_NG)
        Else
            Call asErrorHTML(G_CON_RESULT_CODE_NG)
        End If
        Exit Function
    End Select
	
	'戻り値設定
	afInsFLReportDailySumData = True
End Function


Function afUpdBorderRateItems()
'************************************************************************
'*	関数名			: Function afUpdBorderRateItems
'*	機能概要		: 閾値項目の登録(Wkデータ更新)
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.4.19 新勤怠管理3次フェーズ対応  by 池松
'*                  : Rev 16.12.15   No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'************************************************************************
Dim xUpdSql
Dim xCnt
Dim xResultCode

	'初期化
	afUpdBorderRateItems = False
	
	'SQL作成
	xUpdSql =           "UPDATE SVA_FL管理表 SET "
	xUpdSql = xUpdSql & "  総人件費率閾値 = WK_val.総人件費率閾値 "
	xUpdSql = xUpdSql & " ,PA人件費率閾値 = WK_val.PA人件費率閾値 "
	xUpdSql = xUpdSql & " ,原価率閾値 = WK_val.原価率閾値 "
	xUpdSql = xUpdSql & "FROM "
	' --- UPDATE値を取得(SVA_FL管理表より) ---
	xUpdSql = xUpdSql & "(SELECT "
	xUpdSql = xUpdSql & "   FL.企業CD, FL.店舗CD "
	xUpdSql = xUpdSql & "  ,ISNULL(WK_閾値.総人件費率閾値, 999.99) AS 総人件費率閾値 "
	xUpdSql = xUpdSql & "  ,ISNULL(WK_閾値.PA人件費率閾値, 999.99) AS PA人件費率閾値 "
	xUpdSql = xUpdSql & "  ,ISNULL(WK_閾値.原価率閾値, 999.99) AS 原価率閾値 "
	xUpdSql = xUpdSql & " FROM SVA_FL管理表 FL "
	'各種閾値取得サブクエリをJOIN
	'取得の優先度を付ける(店舗設定⇒業態設定⇒企業設定)
	xUpdSql = xUpdSql & " LEFT JOIN "
	xUpdSql = xUpdSql & "  (SELECT "
	xUpdSql = xUpdSql & "    M_店舗.企業CD,M_店舗.店舗CD "
	xUpdSql = xUpdSql & "    ,CASE WHEN 店舗設定.総人件費率 IS NOT NULL THEN 店舗設定.総人件費率  "
	xUpdSql = xUpdSql & "		   WHEN 業態設定.総人件費率 IS NOT NULL THEN 業態設定.総人件費率 "
	xUpdSql = xUpdSql & "		   ELSE 企業設定.総人件費率 END AS 総人件費率閾値 "
	xUpdSql = xUpdSql & "    ,CASE WHEN 店舗設定.PA人件費率 IS NOT NULL THEN 店舗設定.PA人件費率 "
	xUpdSql = xUpdSql & "	 	   WHEN 業態設定.PA人件費率 IS NOT NULL THEN 業態設定.PA人件費率 "
	xUpdSql = xUpdSql & "	       ELSE 企業設定.PA人件費率 END AS PA人件費率閾値 "
	xUpdSql = xUpdSql & "    ,CASE WHEN 店舗設定.原価率 IS NOT NULL THEN 店舗設定.原価率 "
	xUpdSql = xUpdSql & "		   WHEN 業態設定.原価率 IS NOT NULL THEN 業態設定.原価率 "
	xUpdSql = xUpdSql & "		   ELSE 企業設定.原価率 END AS 原価率閾値 "
	xUpdSql = xUpdSql & "   FROM M_店舗 "
	xUpdSql = xUpdSql & "   LEFT JOIN M_FL管理閾値設定 企業設定 "
	xUpdSql = xUpdSql & "     ON M_店舗.企業CD = 企業設定.企業CD AND 企業設定.業態CD = 0 AND 企業設定.店舗CD = 0 "
	xUpdSql = xUpdSql & "   LEFT JOIN M_FL管理閾値設定 店舗設定 "
	xUpdSql = xUpdSql & "     ON M_店舗.企業CD = 店舗設定.企業CD AND 店舗設定.業態CD = 0 AND M_店舗.店舗CD = 店舗設定.店舗CD "
	xUpdSql = xUpdSql & "   LEFT JOIN M_FL管理閾値設定 業態設定 "
	xUpdSql = xUpdSql & "     ON M_店舗.企業CD = 業態設定.企業CD AND 業態設定.業態CD = M_店舗.業態CD AND 業態設定.店舗CD = 0 "
	xUpdSql = xUpdSql & "  ) WK_閾値 "
	xUpdSql = xUpdSql & "  ON WK_閾値.企業CD = FL.企業CD AND WK_閾値.店舗CD = FL.店舗CD "
	xUpdSql = xUpdSql & "  WHERE FL.SESSIONID = '" & apstrSessionID & "' "
	xUpdSql = xUpdSql & "    AND FL.作成日時 = '" & apstrSysDate & "' "
	xUpdSql = xUpdSql & ") WK_val "
	' --- UPDATE対象 WHERE句 ---
	xUpdSql = xUpdSql & "WHERE "
	xUpdSql = xUpdSql & "    SVA_FL管理表.企業CD = WK_val.企業CD "
	xUpdSql = xUpdSql & "AND SVA_FL管理表.店舗CD = WK_val.店舗CD "
	xUpdSql = xUpdSql & "AND SVA_FL管理表.SESSIONID = '" & apstrSessionID & "' "
	xUpdSql = xUpdSql & "AND SVA_FL管理表.作成日時 = '" & apstrSysDate & "' "
	xUpdSql = xUpdSql & "AND SVA_FL管理表.ｻｰﾊﾞｰ名 = '" & apstrServerName & "' "
		
	'SQL実行

    xResultCode = cfExecuteSql_CPT(xUpdSql, Nothing, xCnt, "afUpdBorderRateItems(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            Call asErrorHTML(SQL_NG)
        Else
            Call asErrorHTML(G_CON_RESULT_CODE_NG)
        End If
        Exit Function
    End Select
	
	'戻り値設定
	afUpdBorderRateItems = True
End Function


Function afUpdFLReportDataForRecalc()
'************************************************************************
'*	関数名			: Function afUpdFLReportDataForRecalc
'*	機能概要		: 再計算処理を実施(Wkデータ更新)
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.4.18 新勤怠管理3次フェーズ対応  by 池松
'*                  : Rev 16.12.15   No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'*                  : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
Dim xSql
Dim xCnt
Dim xArr()
Dim xResultCode
Dim xGatsudoSta
Dim xGatsudoEnd
Dim xKintaiYoteiOutputKubun
Dim xAverageSalary
Dim xYosanCostRate

	'初期化
	afUpdFLReportDataForRecalc = False

    'wkから月度開始日と終了日を取得する
    If Not afGetGatsudoStartEndDate(xGatsudoSta, xGatsudoEnd) Then
        Exit Function
    End If

    '勤怠予定出力区分	
    If aplngOutputType = P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY Then
        If afGetKintaiYoteiOutputKubun(apMeisaiKigyoCd, xKintaiYoteiOutputKubun) = False Then
            Exit Function
        End If
    End If
	
	'日計データUPDATE
	If afUpdFLReportDailyData(xGatsudoSta, xGatsudoEnd) = False Then
		Exit Function
	End If

    If xKintaiYoteiOutputKubun = P_CON_WORK_PLAN_OUTPUT_KUBUN_SHIFT Then
        '平均時給、予算人件費率取得
        If Not afGetAverageSalaryAndYosanCostRate(apMeisaiKigyoCd, apMeisaiTenpoCd, apstrSelectSysDate, xKintaiYoteiOutputKubun, xAverageSalary, xYosanCostRate) Then
            Exit Function
        End If

        '予算労働時間、予実差更新
        If Not afUpdateYosanWorkTime(apMeisaiKigyoCd, apMeisaiTenpoCd, apstrSelectSysDate, xAverageSalary) Then
            Exit Function
        End If
    End If
	
	'月計データUPDATE
	If afUpdFLReportDailySumData(xGatsudoSta, xGatsudoEnd, xKintaiYoteiOutputKubun) = False Then
		Exit Function
	End If

    '月間計データUPDATE
    If aplngOutputType = P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY Then
        If afUpdFLReportMonthlyData(xKintaiYoteiOutputKubun, xAverageSalary, xYosanCostRate) = False Then
            Exit Function
        End If
    End If

	'戻り値設定
	afUpdFLReportDataForRecalc = True
End Function


Function afGetGatsudoStartEndDate(ByRef rGatsudoSta, ByRef rGatsudoEnd)
'************************************************************************
'*	関数名			: Function afGetGatsudoStartEndDate
'*	機能概要		: wkから月度開始日と終了日を取得する
'*	引数			: ByRef xGatsudoSta : 月度開始日(OUT)
'*					: ByRef xGatsudoEnd : 月度終了日(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 16.12.15 新規作成 by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xArr()
Dim xResultCode

	'初期化
	afGetGatsudoStartEndDate = False
	
	'処理対象企業、店舗、月度開始日、終了日をSVA_FL管理表のWkデータより抽出する
	xSql =	      " SELECT min(売上日), max(売上日) FROM SVA_FL管理表 "
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "' "
	xSql = xSql & "   AND 作成日時 = '" & apstrSelectSysDate & "' "
	xSql = xSql & "   AND ｻｰﾊﾞｰ名 = '" & apstrServerName & "' "
	xSql = xSql & "   AND 月計ﾌﾗｸﾞ = 2 "
		
	'SQL実行

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xArr, "afGetGatsudoStartEndDate(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
        rGatsudoSta = xArr(0,0)
        rGatsudoEnd = xArr(1, 0)
    Case SQL_DATA_NONE
        '検索ﾃﾞｰﾀ無し
        Call asErrorHTML(SQL_DATA_NONE)
        Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            Call asErrorHTML(SQL_NG)
        Else
            Call asErrorHTML(G_CON_RESULT_CODE_NG)
        End If
        Exit Function
    End Select

	'戻り値設定
	afGetGatsudoStartEndDate = True

End Function


Function afUpdFLReportDailyData(ByVal xGatsudoSta, ByVal xGatsudoEnd)
'************************************************************************
'*	関数名			: Function afUpdFLReportDailyData
'*	機能概要		: Wkの日計データを更新する(再計算処理)
'*	引数			: ByVal xGatsudoSta : 月度開始日
'*					: ByVal xGatsudoEnd : 月度終了日
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.4.18 新勤怠管理3次フェーズ対応  by 池松
'*                  : Rev 16.12.15   No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'************************************************************************
Dim xSubQuery1	'シフト人件費取得用サブクエリ文字列
Dim xSybQuery2	'PAシフト人件費取得用サブクエリ文字列
Dim xUpdSql		'UPDATE SQL文
Dim xCnt
Dim xResultCode

	'初期化
	afUpdFLReportDailyData = False
	
	'サブクエリ取得
	Call asGetShiftSubQuery(apMeisaiKigyoCd, apMeisaiTenpoCd, xGatsudoSta, xGatsudoEnd, xSubQuery1, xSubQuery2)
	
	'SQL文作成開始 ------------------------------------------------------
	xUpdSql =           "UPDATE SVA_FL管理表 SET "
	xUpdSql = xUpdSql & "  総ｼﾌﾄ人件費 = WK_val.総ｼﾌﾄ人件費 "
	xUpdSql = xUpdSql & " ,総ｼﾌﾄ人件費率予算 = WK_val.総ｼﾌﾄ人件費率予算 "
	xUpdSql = xUpdSql & " ,総ｼﾌﾄ人件費率実績 = WK_val.総ｼﾌﾄ人件費率実績 "
	xUpdSql = xUpdSql & " ,総ｼﾌﾄ人件費率予測 = WK_val.総ｼﾌﾄ人件費率予測 "
	xUpdSql = xUpdSql & " ,PAｼﾌﾄ人件費 = WK_val.PAｼﾌﾄ人件費 "
	xUpdSql = xUpdSql & " ,PAｼﾌﾄ人件費率予算 = WK_val.PAｼﾌﾄ人件費率予算 "
	xUpdSql = xUpdSql & " ,PAｼﾌﾄ人件費率実績 = WK_val.PAｼﾌﾄ人件費率実績 "
	xUpdSql = xUpdSql & " ,PAｼﾌﾄ人件費率予測 = WK_val.PAｼﾌﾄ人件費率予測 "
    If aplngOutputType = P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY Then
	    xUpdSql = xUpdSql & " ,シフト時間 = WK_val.シフト時間 "
    End If
	xUpdSql = xUpdSql & "FROM ("
	' --- UPDATE値を取得(SVA_FL管理表に各テーブルをJOIN) ---
	xUpdSql = xUpdSql & "  SELECT "
	xUpdSql = xUpdSql & "    FL.企業CD, FL.店舗CD, FL.売上日 "
	xUpdSql = xUpdSql & "   ,ISNULL(WK_総ｼﾌﾄ人件費.総ｼﾌﾄ人件費, 0) AS 総ｼﾌﾄ人件費 "
	xUpdSql = xUpdSql & "   ,ROUND(ISNULL(100 * WK_総ｼﾌﾄ人件費.総ｼﾌﾄ人件費 / NULLIF(FL.売上予算, 0) ,0), 1) AS 総ｼﾌﾄ人件費率予算 "
	xUpdSql = xUpdSql & "   ,ROUND(ISNULL(100 * WK_総ｼﾌﾄ人件費.総ｼﾌﾄ人件費 / NULLIF(FL.売上実績, 0) ,0), 1) AS 総ｼﾌﾄ人件費率実績 "
	xUpdSql = xUpdSql & "   ,ROUND(ISNULL(100 * WK_総ｼﾌﾄ人件費.総ｼﾌﾄ人件費 / NULLIF(FL.売上予測, 0) ,0), 1) AS 総ｼﾌﾄ人件費率予測 "
	xUpdSql = xUpdSql & "   ,ISNULL(WK_PAｼﾌﾄ人件費.PAｼﾌﾄ人件費, 0) AS PAｼﾌﾄ人件費 "
	xUpdSql = xUpdSql & "   ,ROUND(ISNULL(100 * WK_PAｼﾌﾄ人件費.PAｼﾌﾄ人件費 / NULLIF(FL.売上予算, 0) ,0), 1) AS PAｼﾌﾄ人件費率予算 "
	xUpdSql = xUpdSql & "   ,ROUND(ISNULL(100 * WK_PAｼﾌﾄ人件費.PAｼﾌﾄ人件費 / NULLIF(FL.売上実績, 0) ,0), 1) AS PAｼﾌﾄ人件費率実績 "
	xUpdSql = xUpdSql & "   ,ROUND(ISNULL(100 * WK_PAｼﾌﾄ人件費.PAｼﾌﾄ人件費 / NULLIF(FL.売上予測, 0) ,0), 1) AS PAｼﾌﾄ人件費率予測 "
    If aplngOutputType = P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY Then
	    xUpdSql = xUpdSql & "   ,ROUND(ISNULL(WK_総ｼﾌﾄ人件費.シフト時間, 0), 2) AS シフト時間 "
    End If
	xUpdSql = xUpdSql & "  FROM SVA_FL管理表 FL "
    
    'サブクエリをJOIN
    xUpdSql = xUpdSql & xSubQuery1		' 総シフト人件費取得
    xUpdSql = xUpdSql & xSubQuery2		' PAシフト人件費取得
	
	xUpdSql = xUpdSql & "  WHERE FL.SESSIONID = '" & apstrSessionID & "' "
	xUpdSql = xUpdSql & "    AND FL.作成日時 = '" & apstrSelectSysDate & "' "
	xUpdSql = xUpdSql & "    AND FL.ｻｰﾊﾞｰ名 = '" & apstrServerName & "' "
	xUpdSql = xUpdSql & "    AND FL.企業CD = " & apMeisaiKigyoCd & " "
	xUpdSql = xUpdSql & "    AND FL.店舗CD = " & apMeisaiTenpoCd & " "
	xUpdSql = xUpdSql & "    AND FL.月計ﾌﾗｸﾞ = 2 "
	xUpdSql = xUpdSql & ") WK_val "
	' --- UPDATE対象 WHERE句 ---
	xUpdSql = xUpdSql & "WHERE "
	xUpdSql = xUpdSql & "    SVA_FL管理表.企業CD = WK_val.企業CD "
	xUpdSql = xUpdSql & "AND SVA_FL管理表.店舗CD = WK_val.店舗CD "
	xUpdSql = xUpdSql & "AND SVA_FL管理表.売上日 = WK_val.売上日 "
	xUpdSql = xUpdSql & "AND SVA_FL管理表.SESSIONID = '" & apstrSessionID & "' "
	xUpdSql = xUpdSql & "AND SVA_FL管理表.作成日時 = '" & apstrSelectSysDate & "' "
	xUpdSql = xUpdSql & "AND SVA_FL管理表.ｻｰﾊﾞｰ名 = '" & apstrServerName & "' "
	xUpdSql = xUpdSql & "AND SVA_FL管理表.月計ﾌﾗｸﾞ = 2 "
	
	'SQL実行
    xResultCode = cfExecuteSql_CPT(xUpdSql, Nothing, xCnt, "afUpdFLReportDailyData(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            Call asErrorHTML(SQL_NG)
        Else
            Call asErrorHTML(G_CON_RESULT_CODE_NG)
        End If
        Exit Function
    End Select

	'戻り値
	afUpdFLReportDailyData = True
End Function


Function afUpdFLReportDailySumData(ByVal xGatsudoSta, ByVal xGatsudoEnd, ByVal vKintaiYoteiOutputKubun)
'************************************************************************
'*	関数名			: Function afUpdFLReportDailySumData
'*	機能概要		: 月計データをUPDATEする(再計算処理)
'*	引数			: ByVal xGatsudoSta             : 月度開始日
'*					: ByVal xGatsudoEnd             : 月度終了日
'*					: ByVal vKintaiYoteiOutputKubun : 勤怠予定出力区分
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.4.18 新勤怠管理3次フェーズ対応  by 池松
'*                  : Rev 16.12.15   No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xResultCode
Dim xTmpDate
Dim xDateEnd

    '取得期間の範囲を求める(月度開始日～実績期間(End))
    'システム日付＞月度終了日の場合、実績期間(End)は月度終了日
    'システム日付＜月度終了日の場合、実績期間(End)はシステム日付-1日
    xDateEnd = xGatsudoEnd
    If xGatsudoSta <= apstrSysDate And apstrSysDate < xGatsudoEnd Then
        xTmpDate = DateAdd("d", -1, apstrSysDate)
        xDateEnd = Year(xTmpDate) & "/" & Right("00" & Month(xTmpDate), 2) & "/" & Right("00" & Day(xTmpDate), 2)
    End If

	'初期化
	afUpdFLReportDailySumData = False
	
	'SQL文作成開始 ------------------------------------------------------
	xUpdSql =           "UPDATE SVA_FL管理表 SET "
	xUpdSql = xUpdSql & "  総ｼﾌﾄ人件費 = WK_val.総ｼﾌﾄ人件費 "
	xUpdSql = xUpdSql & " ,総ｼﾌﾄ人件費率予算 = WK_val.総ｼﾌﾄ人件費率予算 "
	xUpdSql = xUpdSql & " ,総ｼﾌﾄ人件費率実績 = WK_val.総ｼﾌﾄ人件費率実績 "
	xUpdSql = xUpdSql & " ,総ｼﾌﾄ人件費率予測 = WK_val.総ｼﾌﾄ人件費率予測 "
	xUpdSql = xUpdSql & " ,PAｼﾌﾄ人件費 = WK_val.PAｼﾌﾄ人件費 "
	xUpdSql = xUpdSql & " ,PAｼﾌﾄ人件費率予算 = WK_val.PAｼﾌﾄ人件費率予算 "
	xUpdSql = xUpdSql & " ,PAｼﾌﾄ人件費率実績 = WK_val.PAｼﾌﾄ人件費率実績 "
	xUpdSql = xUpdSql & " ,PAｼﾌﾄ人件費率予測 = WK_val.PAｼﾌﾄ人件費率予測 "
    If aplngOutputType = P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY Then
	    xUpdSql = xUpdSql & " ,シフト時間 = WK_val.シフト時間 "
        If vKintaiYoteiOutputKubun = P_CON_WORK_PLAN_OUTPUT_KUBUN_SHIFT Then
	        xUpdSql = xUpdSql & " ,予算労働時間 = WK_val.予算労働時間 "
	        xUpdSql = xUpdSql & " ,予実差 = WK_val.予実差 "
        End If
    End If
	xUpdSql = xUpdSql & "FROM "
	' --- UPDATE値を取得(SVA_FL管理表より) ---
	xUpdSql = xUpdSql & "( SELECT "
	xUpdSql = xUpdSql & "    FL月計.企業CD, FL月計.店舗CD "
	xUpdSql = xUpdSql & "   ,ISNULL(ｼﾌﾄ月計.総ｼﾌﾄ人件費, 0) AS 総ｼﾌﾄ人件費 "
	xUpdSql = xUpdSql & "   ,ROUND(ISNULL(100 * ｼﾌﾄ月計.総ｼﾌﾄ人件費 / NULLIF(FL月計.売上予算, 0) ,0), 1) AS 総ｼﾌﾄ人件費率予算 "
	xUpdSql = xUpdSql & "   ,ROUND(ISNULL(100 * ｼﾌﾄ月計.総ｼﾌﾄ人件費 / NULLIF(FL月計.売上実績, 0) ,0), 1) AS 総ｼﾌﾄ人件費率実績 "
	xUpdSql = xUpdSql & "   ,ROUND(ISNULL(100 * ｼﾌﾄ月計.総ｼﾌﾄ人件費  / NULLIF(FL月計.売上予測, 0) ,0), 1) AS 総ｼﾌﾄ人件費率予測 "
	xUpdSql = xUpdSql & "   ,ISNULL(ｼﾌﾄ月計.PAｼﾌﾄ人件費, 0) AS PAｼﾌﾄ人件費 "
	xUpdSql = xUpdSql & "   ,ROUND(ISNULL(100 * ｼﾌﾄ月計.PAｼﾌﾄ人件費 / NULLIF(FL月計.売上予算, 0) ,0), 1) AS PAｼﾌﾄ人件費率予算 "
	xUpdSql = xUpdSql & "   ,ROUND(ISNULL(100 * ｼﾌﾄ月計.PAｼﾌﾄ人件費 / NULLIF(FL月計.売上実績, 0) ,0), 1) AS PAｼﾌﾄ人件費率実績 "
	xUpdSql = xUpdSql & "   ,ROUND(ISNULL(100 * ｼﾌﾄ月計.PAｼﾌﾄ人件費 / NULLIF(FL月計.売上予測, 0) ,0), 1) AS PAｼﾌﾄ人件費率予測 "
    If aplngOutputType = P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY Then
	    xUpdSql = xUpdSql & "   ,ROUND(ISNULL(ｼﾌﾄ月計.シフト時間, 0), 2) AS シフト時間 "
        If vKintaiYoteiOutputKubun = P_CON_WORK_PLAN_OUTPUT_KUBUN_SHIFT Then
	        xUpdSql = xUpdSql & "   ,ROUND(ISNULL(ｼﾌﾄ月計.予算労働時間, 0), 2) AS 予算労働時間 "
	        xUpdSql = xUpdSql & "   ,ROUND(ISNULL(ｼﾌﾄ月計.予実差, 0), 2) AS 予実差 "
        End If
    End If
	xUpdSql = xUpdSql & "  FROM SVA_FL管理表 FL月計 "
	'再計算項目の合計を取得
	xUpdSql = xUpdSql & "  LEFT JOIN "
	xUpdSql = xUpdSql & "  ( "
	xUpdSql = xUpdSql & "    SELECT "
	xUpdSql = xUpdSql & "      SESSIONID, 作成日時, ｻｰﾊﾞｰ名, 企業CD, 店舗CD "
	xUpdSql = xUpdSql & "     ,SUM(総ｼﾌﾄ人件費) as 総ｼﾌﾄ人件費 "
	xUpdSql = xUpdSql & "     ,SUM(PAｼﾌﾄ人件費) as PAｼﾌﾄ人件費 "
    If aplngOutputType = P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY Then
	    xUpdSql = xUpdSql & "     ,SUM(シフト時間) AS シフト時間 "
        If vKintaiYoteiOutputKubun = P_CON_WORK_PLAN_OUTPUT_KUBUN_SHIFT Then
	        xUpdSql = xUpdSql & "     ,SUM(予算労働時間) AS 予算労働時間 "
	        xUpdSql = xUpdSql & "     ,SUM(予実差) AS 予実差 "
        End If
    End If
	xUpdSql = xUpdSql & "    FROM  SVA_FL管理表 "
	xUpdSql = xUpdSql & "    WHERE SESSIONID = '" & apstrSessionID & "' "
	xUpdSql = xUpdSql & "      AND 作成日時 = '" & apstrSelectSysDate & "' "
	xUpdSql = xUpdSql & "      AND ｻｰﾊﾞｰ名 = '" & apstrServerName & "' "
	xUpdSql = xUpdSql & "      AND 月計ﾌﾗｸﾞ = 2 "
	xUpdSql = xUpdSql & "      AND 企業CD = " & apMeisaiKigyoCd & " "
	xUpdSql = xUpdSql & "      AND 店舗CD = " & apMeisaiTenpoCd & " "
	xUpdSql = xUpdSql & "      AND 売上日 >= '" & xGatsudoSta & "' AND 売上日 <= '" & xDateEnd & "' "  '実績ﾃﾞｰﾀのみ合算
	xUpdSql = xUpdSql & "    GROUP BY SESSIONID, 作成日時, ｻｰﾊﾞｰ名, 企業CD, 店舗CD "
	xUpdSql = xUpdSql & "  ) ｼﾌﾄ月計 ON "
	xUpdSql = xUpdSql & "       ｼﾌﾄ月計.SESSIONID = FL月計.SESSIONID "
	xUpdSql = xUpdSql & "   AND ｼﾌﾄ月計.作成日時 = FL月計.作成日時 "
	xUpdSql = xUpdSql & "   AND ｼﾌﾄ月計.ｻｰﾊﾞｰ名 = FL月計.ｻｰﾊﾞｰ名 "
	xUpdSql = xUpdSql & "  WHERE FL月計.SESSIONID = '" & apstrSessionID & "' "
	xUpdSql = xUpdSql & "    AND FL月計.作成日時 = '" & apstrSelectSysDate & "' "
	xUpdSql = xUpdSql & "    AND FL月計.ｻｰﾊﾞｰ名 = '" & apstrServerName & "' "
	xUpdSql = xUpdSql & "    AND FL月計.月計ﾌﾗｸﾞ = 1 "
	xUpdSql = xUpdSql & "    AND FL月計.企業CD = " & apMeisaiKigyoCd & " "
	xUpdSql = xUpdSql & "    AND FL月計.店舗CD = " & apMeisaiTenpoCd & " "
	xUpdSql = xUpdSql & ") WK_val "
	' --- UPDATE対象 WHERE句 ---
	xUpdSql = xUpdSql & "WHERE "
	xUpdSql = xUpdSql & "    SVA_FL管理表.企業CD = WK_val.企業CD "
	xUpdSql = xUpdSql & "AND SVA_FL管理表.店舗CD = WK_val.店舗CD "
	xUpdSql = xUpdSql & "AND SVA_FL管理表.SESSIONID = '" & apstrSessionID & "' "
	xUpdSql = xUpdSql & "AND SVA_FL管理表.作成日時 = '" & apstrSelectSysDate & "' "
	xUpdSql = xUpdSql & "AND SVA_FL管理表.ｻｰﾊﾞｰ名 = '" & apstrServerName & "' "
	xUpdSql = xUpdSql & "AND SVA_FL管理表.月計ﾌﾗｸﾞ = 1 "
	
	'SQL実行
    xResultCode = cfExecuteSql_CPT(xUpdSql, Nothing, xCnt, "afUpdFLReportDailySumData(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            Call asErrorHTML(SQL_NG)
        Else
            Call asErrorHTML(G_CON_RESULT_CODE_NG)
        End If
        Exit Function
    End Select
	
	'戻り値設定
	afUpdFLReportDailySumData = True
End Function


Function afUpdFLReportMonthlyData(ByVal vKintaiYoteiOutputKubun, ByVal vAverageSalary, ByVal vYosanCostRate)
'************************************************************************
'*  関数名          : Function afUpdFLReportMonthlyData
'*  機能概要        : Wkの月間計データを更新する(再計算処理)
'*  引数            : ByVal vKintaiYoteiOutputKubun : 勤怠予定出力区分
'*                  : ByVal vAverageSalary          : 平均時給
'*                  : ByVal vYosanCostRate          : 予算人件費率 
'*  戻り値          : True:正常時、False:異常時
'*  備考            :
'*  更新履歴        : Rev 16.12.15   No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'*                  : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
Dim xUpdSql     'UPDATE SQL文
Dim xCnt
Dim xResultCode
Dim xParameterList
Dim xAverageSalary
Dim xYosanCostRate

    If IsEmpty(vAverageSalary) Then 
        xAverageSalary = 0
    Else
        xAverageSalary = vAverageSalary
    End If

    If IsEmpty(vYosanCostRate) Then 
        xYosanCostRate = 0
    Else
        xYosanCostRate = vYosanCostRate
    End If

    '初期化
    afUpdFLReportMonthlyData = False
    
    'SQL文作成開始 ------------------------------------------------------
    Set xParameterList = New ParameterList

    xUpdSql =           "UPDATE SVA_FL管理表 SET "
    xUpdSql = xUpdSql & "  シフト時間 = WK_val.シフト時間 "
    xUpdSql = xUpdSql & " ,予測差 = WK_val.予測差 "
    xUpdSql = xUpdSql & " ,シフト予測労働時間 = WK_val.シフト予測労働時間 "
    If vKintaiYoteiOutputKubun = P_CON_WORK_PLAN_OUTPUT_KUBUN_SHIFT Then
        xUpdSql = xUpdSql & " ,予測労働時間 = WK_val.予測労働時間 "
        xUpdSql = xUpdSql & " ,予算達成必要労働時間 = WK_val.予算達成必要労働時間 "
        xUpdSql = xUpdSql & " ,売上達成労働時間 = WK_val.売上達成労働時間 "
        xUpdSql = xUpdSql & " ,売上予測労働時間 = WK_val.売上予測労働時間 "
        xUpdSql = xUpdSql & " ,平均時給 = WK_val.平均時給 "
    End If
    xUpdSql = xUpdSql & "FROM ("
    ' --- UPDATE値を取得(SVA_FL管理表に各テーブルをJOIN) ---
    xUpdSql = xUpdSql & "  SELECT "
    xUpdSql = xUpdSql & "    FL.企業CD "
    xUpdSql = xUpdSql & "   ,FL.店舗CD "
    xUpdSql = xUpdSql & "   ,SUM(FL.シフト時間) AS シフト時間 "
    xUpdSql = xUpdSql & "   ,SUM(FL.予測差) AS 予測差 "
    xUpdSql = xUpdSql & "   ,SUM(FL.シフト予測労働時間) AS シフト予測労働時間 "
    If vKintaiYoteiOutputKubun = P_CON_WORK_PLAN_OUTPUT_KUBUN_SHIFT Then
        xUpdSql = xUpdSql & " ,SUM(FL.予測労働時間) AS 予測労働時間 "
        If xAverageSalary = 0 Then                      
            xUpdSql = xUpdSql & " ,0 AS 予算達成必要労働時間 "
        Else
            xUpdSql = xUpdSql & " ,Round(SUM(FL.売上着地見込) * ? / ?, 2) AS 予算達成必要労働時間 "
            Call xParameterList.AddMoney(xYosanCostRate)            '予算人件費率, Money
            Call xParameterList.AddMoney(xAverageSalary)            '平均時給, Money
        End If
        xUpdSql = xUpdSql & " ,Round(SUM(FL.売上達成労働時間), 2) AS 売上達成労働時間 "
        xUpdSql = xUpdSql & " ,Round(SUM(FL.売上予測労働時間), 2) AS 売上予測労働時間 "
        xUpdSql = xUpdSql & " ,Round(?, 1) AS 平均時給 "
        Call xParameterList.AddMoney(xAverageSalary)                '平均時給, Money
    End If
    xUpdSql = xUpdSql & "  FROM ( "

    xUpdSql = xUpdSql & "  SELECT "
    xUpdSql = xUpdSql & "   FL_TMP.企業CD "
    xUpdSql = xUpdSql & "   , FL_TMP.企業CDL "
    xUpdSql = xUpdSql & "   , FL_TMP.企業名称L "
    xUpdSql = xUpdSql & "   , FL_TMP.店舗CD "
    xUpdSql = xUpdSql & "   , FL_TMP.店舗名称 "
    xUpdSql = xUpdSql & "   , FL_TMP.企業名称R "
    xUpdSql = xUpdSql & "   , FL_TMP.企業略称 "
    xUpdSql = xUpdSql & "   , FL_TMP.対象日 "
    xUpdSql = xUpdSql & "   , FL_TMP.予測期間 "
    xUpdSql = xUpdSql & "   ,ISNULL(FL_TMP.シフト時間, 0) AS シフト時間 "
    xUpdSql = xUpdSql & "   ,CASE WHEN FL_TMP.売上日 >= ? THEN ISNULL(FL_TMP.シフト時間, 0) - ISNULL(FL_TMP.予算労働時間, 0) "
    xUpdSql = xUpdSql & "         ELSE 0 END AS 予測差 "
    xUpdSql = xUpdSql & "   ,CASE WHEN FL_TMP.売上日 >= ? THEN ISNULL(FL_TMP.シフト時間, 0) "
	xUpdSql = xUpdSql & "         ELSE ISNULL(FL_TMP.実労働時間, 0) END AS シフト予測労働時間 "
    Call xParameterList.AddVarchar(DateValue(apstrSysDate), 19)        '日付, varchar(19)
    Call xParameterList.AddVarchar(DateValue(apstrSysDate), 19)        '日付, varchar(19)
    If vKintaiYoteiOutputKubun = P_CON_WORK_PLAN_OUTPUT_KUBUN_SHIFT Then
	    xUpdSql = xUpdSql & "  ,CASE WHEN FL_TMP.売上日 >= ? THEN ISNULL(FL_TMP.予算労働時間, 0) "
	    xUpdSql = xUpdSql & "        ELSE ISNULL(ROUND(FL_TMP.実労働時間, 2), 0) END AS 予測労働時間 "
        xUpdSql = xUpdSql & "  ,CASE WHEN FL_TMP.売上日 >= ? THEN ISNULL(FL_TMP.売上予測, 0) "
	    xUpdSql = xUpdSql & "         ELSE ISNULL(FL_TMP.売上実績, 0) END AS 売上着地見込 "  
        Call xParameterList.AddVarchar(DateValue(apstrSysDate), 19)     '日付, varchar(19)
        Call xParameterList.AddVarchar(DateValue(apstrSysDate), 19)     '日付, varchar(19)
        If xAverageSalary = 0 Then      
            xUpdSql = xUpdSql & " ,0 AS 売上達成労働時間 "
            xUpdSql = xUpdSql & " ,0 AS 売上予測労働時間 "
        Else
            xUpdSql = xUpdSql & " ,ISNULL(FL_TMP.売上実績, 0) * ? / ? AS 売上達成労働時間 "
            xUpdSql = xUpdSql & " ,ISNULL(FL_TMP.売上予測, 0) * ? / ? AS 売上予測労働時間 "
            Call xParameterList.AddMoney(xYosanCostRate)                '予算人件費率, Money
            Call xParameterList.AddMoney(xAverageSalary)                '平均時給, Money
            Call xParameterList.AddMoney(xYosanCostRate)                '予算人件費率, Money
            Call xParameterList.AddMoney(xAverageSalary)                '平均時給, Money
        End If
    End If
    xUpdSql = xUpdSql & "  FROM SVA_FL管理表 AS FL_TMP "
    xUpdSql = xUpdSql & "  WHERE FL_TMP.SESSIONID = ? "
    xUpdSql = xUpdSql & "    AND FL_TMP.作成日時 = ? "
    xUpdSql = xUpdSql & "    AND FL_TMP.ｻｰﾊﾞｰ名 = ? "
    xUpdSql = xUpdSql & "    AND FL_TMP.企業CD = ? "
    xUpdSql = xUpdSql & "    AND FL_TMP.店舗CD = ? "
    Call xParameterList.AddVarchar(apstrSessionID, 20)              'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrSelectSysDate, 19)          '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(apMeisaiKigyoCd, 8, 0)           '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apMeisaiTenpoCd, 4, 0)           '店舗CD, numeric(4, 0)
    xUpdSql = xUpdSql & "    AND FL_TMP.月計ﾌﾗｸﾞ = 2 "
    xUpdSql = xUpdSql & " ) AS FL "

    xUpdSql = xUpdSql & " GROUP BY FL.企業CD "
    xUpdSql = xUpdSql & "   , FL.企業CDL "
    xUpdSql = xUpdSql & "   , FL.企業名称L "
    xUpdSql = xUpdSql & "   , FL.店舗CD "
    xUpdSql = xUpdSql & "   , FL.店舗名称 "
    xUpdSql = xUpdSql & "   , FL.企業名称R "
    xUpdSql = xUpdSql & "   , FL.企業略称 "
    xUpdSql = xUpdSql & "   , FL.対象日 "
    xUpdSql = xUpdSql & "   , FL.予測期間 "
    xUpdSql = xUpdSql & ") WK_val "
    ' --- UPDATE対象 WHERE句 ---
    xUpdSql = xUpdSql & "WHERE "
    xUpdSql = xUpdSql & "    SVA_FL管理表.企業CD = WK_val.企業CD "
    xUpdSql = xUpdSql & "AND SVA_FL管理表.店舗CD = WK_val.店舗CD "
    xUpdSql = xUpdSql & "AND SVA_FL管理表.SESSIONID = ? "
    xUpdSql = xUpdSql & "AND SVA_FL管理表.作成日時 = ? "
    xUpdSql = xUpdSql & "AND SVA_FL管理表.ｻｰﾊﾞｰ名 = ? "
    xUpdSql = xUpdSql & "AND SVA_FL管理表.月計ﾌﾗｸﾞ = 0 "

    Call xParameterList.AddVarchar(apstrSessionID, 20)          'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrSelectSysDate, 19)      '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    'SQL実行
    xResultCode = cfExecuteSql_CPT(xUpdSql, xParameterList, xCnt, "afUpdFLReportMonthlyData(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            Call asErrorHTML(SQL_NG)
        Else
            Call asErrorHTML(G_CON_RESULT_CODE_NG)
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing


    '----------------------------
    ' シフト調整必要時間の更新
    '----------------------------
    'SQL文作成開始 ------------------------------------------------------
    Set xParameterList = New ParameterList

    xUpdSql =           "UPDATE SVA_FL管理表 "
    xUpdSql = xUpdSql & "SET "
    xUpdSql = xUpdSql & "  シフト調整必要時間 = WK_val.予算達成必要労働時間 - WK_val.シフト予測労働時間 "
    xUpdSql = xUpdSql & "  FROM ("
    xUpdSql = xUpdSql & "    SELECT"
    xUpdSql = xUpdSql & "      予算達成必要労働時間 "
    xUpdSql = xUpdSql & "     ,シフト予測労働時間 "
    xUpdSql = xUpdSql & "    FROM SVA_FL管理表 "
    xUpdSql = xUpdSql & "    WHERE SVA_FL管理表.SESSIONID = ? "
    xUpdSql = xUpdSql & "    AND SVA_FL管理表.作成日時 = ? "
    xUpdSql = xUpdSql & "    AND SVA_FL管理表.ｻｰﾊﾞｰ名 = ? "
    xUpdSql = xUpdSql & "    AND SVA_FL管理表.企業CD = ? "
    xUpdSql = xUpdSql & "    AND SVA_FL管理表.店舗CD = ? "
    Call xParameterList.AddVarchar(apstrSessionID, 20)          'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrSelectSysDate, 19)      '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(apMeisaiKigyoCd, 8, 0)       '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apMeisaiTenpoCd, 4, 0)       '店舗CD, numeric(4, 0)
    xUpdSql = xUpdSql & "    AND SVA_FL管理表.月計ﾌﾗｸﾞ = 0"
    xUpdSql = xUpdSql & ") WK_val "
    ' --- UPDATE対象 WHERE句 ---
    xUpdSql = xUpdSql & "WHERE SVA_FL管理表.SESSIONID = ? "
    xUpdSql = xUpdSql & "AND SVA_FL管理表.作成日時 = ? "
    xUpdSql = xUpdSql & "AND SVA_FL管理表.ｻｰﾊﾞｰ名 = ? "
    xUpdSql = xUpdSql & "AND SVA_FL管理表.企業CD = ? "
    xUpdSql = xUpdSql & "AND SVA_FL管理表.店舗CD = ? "
    Call xParameterList.AddVarchar(apstrSessionID, 20)          'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrSelectSysDate, 19)      '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(apMeisaiKigyoCd, 8, 0)       '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apMeisaiTenpoCd, 4, 0)       '店舗CD, numeric(4, 0)
    xUpdSql = xUpdSql & "AND SVA_FL管理表.月計ﾌﾗｸﾞ = 0"

    xResultCode = cfExecuteSql_CPT(xUpdSql, xParameterList, xCnt, "afUpdFLReportMonthlyData:ｼﾌﾄ調整(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            Call asErrorHTML(SQL_NG)
        Else
            Call asErrorHTML(G_CON_RESULT_CODE_NG)
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    '戻り値
    afUpdFLReportMonthlyData = True
End Function

Function afInsertSelectTenpo()
'************************************************************************
'*  関数名　　: Function afInsertSelectTenpo()
'*  版数　　　: 001
'*  機能概要　: W_バッチ連携抽出条件_選択店舗に選択店舗データを追加
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 21.5.26 新規作成 by 倉元
'************************************************************************
    Dim xSql
	Dim xCnt
	
	afInsertSelectTenpo = False

'エラー時も次のステップへ進む
On Error Resume Next
	
    '事前削除
    xSql =""
    xSql = xSql & "DELETE "
    xSql = xSql & "FROM W_バッチ連携抽出条件_選択店舗 "
	xSql = xSql & " WHERE 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "   AND AspitID  = '" & CStr(Session("AspitId")) & "'"

    objConn.Execute xSql, xCnt
    If err <> 0 Then
	    'エラー時、ログ出力
	    Call csOutputLogTxt(err.number, "afInsertSelectTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
	    Call asErrorHTML(SQL_NG)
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
		xSql = xSql & "  '" & apstrSysDate & "'"
		xSql = xSql & ", '" & CStr(Session("AspitId")) & "'"
		xSql = xSql & ", " & SESSION("wk_ComCD")
		xSql = xSql & ", " & SESSION("wk_BrcCD")
		xSql = xSql & " )"
		Else
		xSql = xSql & "SELECT '" & apstrSysDate & "'"
		xSql = xSql & "     , '" & CStr(Session("AspitId")) & "'"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , 店舗CD"
		xSql = xSql & "  FROM (" & cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, apstrKiten, apstrSelKigyo, apstrSelTenpo)
		xSql = xSql & "       ) TMP_店舗"
		End If

	objConn.Execute xSql, xCnt

	If err <> 0 Then
		'エラー時、ログ出力
		Call csOutputLogTxt(err.number, "afInsertSelectTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If
	If xCnt = 0 Then
		Call asErrorHTML(SQL_DATA_NONE)
		Exit Function
	End If

	afInsertSelectTenpo = True
End Function

Function afExecutePreProcedure_ShiireShuuyaku()
'************************************************************************
'* 関数名     : Function afExecutePreProcedure_ShiireShuuyaku
'* 機能概要   : 事前プロシージャ実行（仕入伝票集約）
'* 引数       : 無し
'* 戻り値     : True:正常時、False:異常時
'* 備考       : 
'* 更新履歴   : Rev 21.5.26 新規作成 by 倉元
'************************************************************************
    Dim xSql
	Dim xCnt
	
	afExecutePreProcedure_ShiireShuuyaku = False
	
On Error Resume Next
	
	'プロシージャを実行
	xSql = ""
	xSql = xSql & "EXEC [dbo].[PS_仕入伝票_集約参照_合算データ作成] "
	xSql = xSql & " @CreateDateTime='" & apstrSysDate & "'"
	xSql = xSql & ",@AspitId='" & CStr(Session("AspitId")) & "'"
    xSql = xSql & ",@JyokenDateKbn=1"
    xSql = xSql & ",@JyokenDate='" & apstrTaisyoF & apstrTaisyoT & "'"
	xSql = xSql & ",@JyokenGetsudo=''"
	xSql = xSql & ",@TargetKbn=1"
	'クエリ実行
	objConn.execute xSql, xCnt
	'DBエラー発生時処理
	If err<>0 Then
		apstrMessage = MSG_ERR001
		apstrDetail = "afExecutePreProcedure_ShiireShuuyaku(crw.asp):" & err.Description & "【SQL】" & xSql
		Call csOutputLogTxt(err.number, apstrDetail, "Error", SESSION("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If
	
	afExecutePreProcedure_ShiireShuuyaku = True
	
End Function

Function afMeisaiForDisplay()
'************************************************************************
'*	関数名			: Function afMeisaiForDisplay
'*	機能概要		: 画面に明細データを表示する
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.4.10 新勤怠管理3次フェーズ対応  by 池松
'*                  : Rev 16.12.15   No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xResultCode

	'初期化
	afMeisaiForDisplay = False
	
	'検索部店舗セレクトボックス内容取得
	If Not(afGetTenpoData) Then
		Exit Function
	End If
	
	'データSELECT用SQL取得
	xSql = afCreateMeisaiDataSQL(P_CON_GET_SQL_MEISAI_MODE)
	
	'明細表示データ取得(SQL実行)

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, apMeisaiData, "afMeisaiForDisplay(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
        'データ取得成功 ⇒ 明細画面表示
        Call asMakeMeisaiHTML()
        Exit Function
    Case SQL_DATA_NONE
        '検索ﾃﾞｰﾀ無し
        Call asErrorHTML(SQL_DATA_NONE)
        Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            Call asErrorHTML(SQL_NG)
        Else
            Call asErrorHTML(G_CON_RESULT_CODE_NG)
        End If
        Exit Function
    End Select
	
	'戻り値設定
	afMeisaiForDisplay = True
End Function


Function afMeisaiForPDF()
'************************************************************************
'*	関数名			: Function afMeisaiForPDF
'*	機能概要		: 明細データをPDF出力する
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.4.10  新勤怠管理3次フェーズ対応  by 池松
'*                  : Rev 16.12.15 No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'*                  : Rev 21.4.12  No.209 売上管理　FL管理表の機能追加（s-1086） by 松尾
'************************************************************************
Dim xSql
Dim xobjSvf		'帳票エンジン
Dim fName
Dim iWhichRpt
Dim bRunSuccess
Dim xRptOutputFlg '帳票出力区分
	
	'初期化
	afMeisaiForPDF = False
	
	'帳票出力区分の設定
	xRptOutputFlg = CLng(request("rdoRptOutput"))

	'データSELECT用SQL取得
	xSql = afCreateMeisaiDataSQL(P_CON_GET_SQL_PREVIEW_MODE)
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
			'SQLエラー
			Call asErrorHTML(SQL_NG)
			Call csOutputLogTxt(err.number, "afMeisaiForPDF(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			Call asErrorHTML(SQL_DATA_NONE)
			Exit Function
	End Select
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
    If aplngPersonalCostRateCalculateMethod = P_CON_PERSONAL_COST_YOSAN And xRptOutputFlg = 0 Then
        '総人件費率計算方法：人件費予算、かつ帳票出力区分：総人件費を表示の場合
	    If aplngOutputType = P_CON_OUTPUT_TYPE_WORK_TIME_NOT_DISPLAY Then
	        xobjSvf.pLayoutFileName = "tar940_3.xml"
        Else
            xobjSvf.pLayoutFileName = "tar940_4.xml"
        End If
    Else
        '上記以外
        If aplngOutputType = P_CON_OUTPUT_TYPE_WORK_TIME_NOT_DISPLAY Then
	        xobjSvf.pLayoutFileName = "tar940.xml"
        Else
            xobjSvf.pLayoutFileName = "tar940_2.xml"
        End If
    End If
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力設定(SQLで渡さず、直接値をセット)
	'帳票出力区分【0：総人件費 / 1:PA人件費】
	xobjSvf.AddItemAssign "帳票出力区分", xRptOutputFlg
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CLng(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If
	
	'----------------------------------------------
	'画面出力準備(エラーメッセージ用)
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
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
			SubPdfWin = window.open('../tar940/pop_pdf.asp?hidPdfName=<%cwStr(fName)%>','',jOption)
			
			// Wk未作成時のみダウンロードボタンを表示
			if('<%cwStr(apintWkCreate)%>' == '0'){
				asjSetImgDownLoadDisplay(1);	// ダウンロードボタン
			}
		//-->
		</script>
<%	Else
		'出力ｴﾗｰ
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()

	'戻り値設定
	afMeisaiForPDF = True
End Function


Function afGetTenpoData()
'************************************************************************
'*	関数名			: Function afGetTenpoData
'*	機能概要		: 明細の店舗セレクトボックス内容を取得する
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.4.9 新勤怠管理3次フェーズ対応 by 池松
'*                  : Rev 16.12.15   No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xResult
Dim xTblNm
Dim xResultCode
Dim xParameterList
    Set xParameterList = New ParameterList
	
	afGetTenpoData = False

	'本部ログイン時以外は店舗セレクト非表示のため、データの取得を行わない
	If apintTenpoKbn <> 1 Then
		'企業CD8桁0埋め + 店舗CD5桁0埋め
		apMeisaiKigyoCd = Right("00000000" & apstrKigyoCd, 8)
		apMeisaiTenpoCd = Right("00000" & apstrTenpoCd, 5)
		apstrSelectTenpoCd = apMeisaiKigyoCd & apMeisaiTenpoCd
	Else
		'SQL作成(SVA_FL管理表に存在するものを取得)
		xSql =        " SELECT "
		xSql = xSql & "   店舗CD, 店舗名称, 企業CD, 企業略称, 店舗表示順 "
		xSql = xSql & " FROM SVA_FL管理表 " 	

		xSql = xSql & " WHERE SESSIONID = ? "
        Call xParameterList.AddVarchar(apstrSessionID, 20)              'SESSIONID, varchar(20)
	
		'Wk未作成時、抽出条件はﾊﾟﾗﾒｰﾀでわたってきた日付
		If CLng(apintWkCreate) = 1 Then
			xSql = xSql & "   AND 作成日時 = ? "
            Call xParameterList.AddVarchar(apstrSysDate, 19)            '作成日時, varchar(19)
		Else
			xSql = xSql & "   AND 作成日時 = ? "
            Call xParameterList.AddVarchar(apstrSelectSysDate, 19)      '作成日時, varchar(19)
		End If
	
		xSql = xSql & "   AND ｻｰﾊﾞｰ名 = ? "
        Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
		xSql = xSql & "   GROUP BY "
		xSql = xSql & "    店舗CD, 店舗名称, 企業CD, 企業略称, 店舗表示順 "
		
		'ORDER BY
		xSql = xSql & " ORDER BY 店舗表示順 "

		'SQL実行

        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xCnt, apstrSelTenpoData, "afGetTenpoData(crw.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
            '検索ﾃﾞｰﾀ無し
            Call asErrorHTML(SQL_DATA_NONE)
            Exit Function
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                Call asErrorHTML(SQL_NG)
            Else
                Call asErrorHTML(G_CON_RESULT_CODE_NG)
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select

        Set xParameterList = Nothing

		If CStr(apstrSelectTenpoCd) = "" Then
			'初回起動時の場合、検索対象の店舗CDを設定
			apMeisaiKigyoCd = Right("00000000" & apstrSelTenpoData(2,0), 8)
			apMeisaiTenpoCd = Right("00000" & apstrSelTenpoData(0,0), 5)
			apstrSelectTenpoCd = apMeisaiKigyoCd & apMeisaiTenpoCd
		End If
	End If

	afGetTenpoData = True
End Function


Function afCreateMeisaiDataSQL(ByVal vMode)
'************************************************************************
'*	関数名			: Function afCreateMeisaiDataSQL
'*	機能概要		: 明細表示用データ取得SQLを作成する
'*	引数			: vMode 1:明細 2:帳票
'*	戻り値			: 明細データ取得用のSQL文
'*	備考			:
'*	更新履歴		: Rev 12.4.9 新勤怠管理3次フェーズ対応 by 池松
'*                  : Rev 16.12.15   No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'*                  : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
Dim xCreateDate '作成日時(Wk未作成時はﾊﾟﾗﾒｰﾀ値、作成時はsysdate)

	afCreateMeisaiDataSQL = ""

	'抽出条件(作成日時)設定
	If CLng(apintWkCreate) = 1 Then
		xCreateDate = apstrSysDate
	Else
		xCreateDate = apstrSelectSysDate
	End If
	
	'SQL生成
	xSql =		  "SELECT "

    If vMode = P_CON_GET_SQL_MEISAI_MODE Then
        xSql = xSql & "FL.SESSIONID "           '0
        xSql = xSql & ", FL.作成日時 "          '1
        xSql = xSql & ", FL.ｻｰﾊﾞｰ名 "           '2
        xSql = xSql & ", FL.企業CD "            '3
        xSql = xSql & ", FL.企業CDL "           '4
        xSql = xSql & ", FL.企業名称L "         '5
        xSql = xSql & ", FL.店舗CD "            '6
        xSql = xSql & ", FL.店舗名称 "          '7
        xSql = xSql & ", FL.企業名称R "         '8
        xSql = xSql & ", FL.企業略称 "          '9
        xSql = xSql & ", FL.月計ﾌﾗｸﾞ "          '10
        xSql = xSql & ", FL.対象日 "            '11
        xSql = xSql & ", FL.予測期間 "          '12
        xSql = xSql & ", FL.売上日 "            '13
        xSql = xSql & ", FL.表示日付 "          '14
        xSql = xSql & ", FL.曜日 "              '15
        xSql = xSql & ", FL.売上予算 "          '16
        xSql = xSql & ", FL.売上実績 "          '17
        xSql = xSql & ", FL.売上予測 "          '18
        xSql = xSql & ", FL.売上達成率 "        '19
        xSql = xSql & ", FL.売上予測差異 "      '20
        xSql = xSql & ", FL.売上予算差異 "      '21
        xSql = xSql & ", FL.売上着地見込 "      '22
        xSql = xSql & ", FL.人件費予算 "        '23
        xSql = xSql & ", FL.総人件費実績 "      '24
        xSql = xSql & ", FL.総人件費率予算 "    '25
        xSql = xSql & ", FL.総人件費率実績 "    '26
        xSql = xSql & ", FL.総人件費率予測 "    '27
        xSql = xSql & ", FL.PA人件費実績 "      '28
        xSql = xSql & ", FL.PA人件費率予算 "    '29
        xSql = xSql & ", FL.PA人件費率実績 "    '30
        xSql = xSql & ", FL.PA人件費率予測 "    '31
        xSql = xSql & ", FL.人件費達成率 "      '32
        xSql = xSql & ", FL.人件費予算差異 "    '33
        xSql = xSql & ", FL.総ｼﾌﾄ人件費 "       '34
        xSql = xSql & ", FL.総ｼﾌﾄ人件費率予算 " '35
        xSql = xSql & ", FL.総ｼﾌﾄ人件費率実績 " '36
        xSql = xSql & ", FL.総ｼﾌﾄ人件費率予測 " '37
        xSql = xSql & ", FL.PAｼﾌﾄ人件費 "       '38
        xSql = xSql & ", FL.PAｼﾌﾄ人件費率予算 " '39
        xSql = xSql & ", FL.PAｼﾌﾄ人件費率実績 " '40
        xSql = xSql & ", FL.PAｼﾌﾄ人件費率予測 " '41
        xSql = xSql & ", FL.予測労働時間 "      '42
        xSql = xSql & ", FL.予算労働時間 "      '43
        xSql = xSql & ", FL.実労働時間 "        '44
        xSql = xSql & ", FL.シフト時間 "        '45
        xSql = xSql & ", FL.予測差 "            '46
        xSql = xSql & ", FL.予実差 "            '47
        xSql = xSql & ", FL.人時売上 "          '48
        xSql = xSql & ", FL.原価予算 "          '49
        xSql = xSql & ", FL.原価実績 "          '50
        xSql = xSql & ", FL.原価率 "            '51
        xSql = xSql & ", FL.原価達成率 "        '52
        xSql = xSql & ", FL.原価予算差異 "      '53
        xSql = xSql & ", FL.総人件費率閾値 "    '54
        xSql = xSql & ", FL.PA人件費率閾値 "    '55
        xSql = xSql & ", FL.原価率閾値 "        '56
    Else
        xSql = xSql & "FL.* "
    End If

	xSql = xSql & " ,ISNULL(月間.売上予算, 0) AS 売上予算月間計 "                         '57
	xSql = xSql & " ,ISNULL(月間.売上達成率, 0) AS 売上達成率月間計 "                     '58
	xSql = xSql & " ,ISNULL(月間.売上予算差異, 0) AS 売上予算差異月間計 "                 '59
	xSql = xSql & " ,ISNULL(月間.売上着地見込, 0) AS 売上着地見込月間計 "                 '60
	xSql = xSql & " ,ISNULL(月間.人件費予算, 0) AS 人件費予算月間計 "                     '61
	xSql = xSql & " ,ISNULL(月間.人件費達成率, 0) AS 人件費達成率月間計 "                 '62
	xSql = xSql & " ,ISNULL(月間.人件費予算差異, 0) AS 人件費予算差異月間計 "             '63
	xSql = xSql & ", ISNULL(月間.人件費着地見込, 0) AS 人件費着地見込月間計 "             '64
	xSql = xSql & " ,ISNULL(月間.原価予算, 0) AS 原価予算月間計 "                         '65
	xSql = xSql & " ,ISNULL(月間.原価達成率, 0) AS 原価達成率月間計 "                     '66
	xSql = xSql & " ,ISNULL(月間.原価予算差異, 0) AS 原価予算差異月間計 "                 '67
	xSql = xSql & ", ISNULL(月間.原価着地見込, 0) AS 原価着地見込月間計 "                 '68
	xSql = xSql & " ,ISNULL(月間.予測労働時間, 0) AS 予測労働時間月間計 "                 '69
	xSql = xSql & " ,ISNULL(月間.実労働時間, 0) AS 実労働時間月間計 "                     '70
	xSql = xSql & " ,ISNULL(月間.シフト時間, 0) AS シフト時間月間計 "                     '71
	xSql = xSql & " ,ISNULL(月間.予測差, 0) AS 予測差月間計 "                             '72
	xSql = xSql & " ,ISNULL(月間.予算達成必要労働時間, 0) AS 予算達成必要労働時間月間計 " '73
	xSql = xSql & " ,ISNULL(月間.シフト予測労働時間, 0) AS シフト予測労働時間月間計 "     '74
	xSql = xSql & " ,ISNULL(月間.シフト調整必要時間, 0) AS シフト調整必要時間月間計 "     '75
	xSql = xSql & " ,ISNULL(月間.売上達成労働時間, 0) AS 売上達成労働時間月間計 "         '76
	xSql = xSql & " ,ISNULL(月間.売上予測労働時間, 0) AS 売上予測労働時間月間計 "         '77
	xSql = xSql & ", ISNULL(月間.予算人件費率, 0) AS 予算人件費率月間計 "    		      '78
    xSql = xSql & ", ISNULL(月間.平均時給, 0) AS 平均時給月間計 "        			      '79
	
	'曜日文字色クラス。検索実行時のみ取得
	If apintEditFlg = P_CON_HYOJI_KENSAKU or apintEditFlg = P_CON_HYOJI_RECALC Then
		xSql = xSql & " ,CASE WHEN FL.売上日 <> '9999/99/99' THEN "  '正しい日付の場合のみクラスを取得
		xSql = xSql & "    CASE WHEN M_祝祭日.年月日 IS NOT NULL THEN 'colorHoliday' " 
		xSql = xSql & "    ELSE 'colorWeekday' + CONVERT(varchar, DATEPART(weekday, FL.売上日)) END "
		xSql = xSql & "  ELSE '' END AS 曜日文字色クラス"                          '80
	End If

	xSql = xSql & " ,RIGHT('00000000' + CONVERT(Varchar,FL.企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,FL.店舗CD), 4) AS 改ページキー "
	xSql = xSql & "FROM SVA_FL管理表 FL "
	'月間計データ
	xSql = xSql & "LEFT JOIN ( "
	xSql = xSql & " SELECT * FROM SVA_FL管理表 "
	xSql = xSql & " WHERE 月計ﾌﾗｸﾞ = 0 "
	xSql = xSql & ") 月間 ON 月間.企業CD = FL.企業CD AND  月間.店舗CD = FL.店舗CD AND "
	xSql = xSql & "          月間.SESSIONID = FL.SESSIONID  "
	xSql = xSql & "          AND  月間.作成日時 = FL.作成日時 "
	xSql = xSql & "          AND  月間.ｻｰﾊﾞｰ名 = FL.ｻｰﾊﾞｰ名 "
	'祝日フラグ(明細表示時、曜日の文字色を赤に変える) -- 検索実行時のみ取得
	If apintEditFlg = P_CON_HYOJI_KENSAKU or apintEditFlg = P_CON_HYOJI_RECALC Then
		xSql = xSql & "LEFT JOIN ( "
		xSql = xSql & "     SELECT 年月日 FROM M_祝祭日 "
		xSql = xSql & ") M_祝祭日 ON M_祝祭日.年月日 = FL.売上日 "
	End If
	'WHERE句
	xSql = xSql & " WHERE FL.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND FL.作成日時 = '" & xCreateDate & "'"
	xSql = xSql & "   AND FL.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
	xSql = xSql & "   AND FL.月計ﾌﾗｸﾞ <> 0 "
	'条件フラグON時、店舗コードを条件に含める
	If CLng(apintAddTenpo) = 1 Then
		xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,FL.企業CD),8)+RIGHT('00000' + CONVERT(VARCHAR,FL.店舗CD),5)) = " & apstrSelectTenpoCd & " "
	End If
	
	'ORDER句
	xSql = xSql & "ORDER BY FL.店舗表示順, FL.企業CD, FL.店舗CD, FL.月計ﾌﾗｸﾞ, FL.売上日"
	
	'戻り値設定
	afCreateMeisaiDataSQL = xSql
End Function


Sub asMakeMeisaiHTML()
'************************************************************************
'*	関数名			: Sub asMakeMeisaiHTML
'*	機能概要		: 明細HTML作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.4.4   新勤怠管理3次フェーズ対応  by 池松
'*                  : Rev 16.12.15 No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'*                  : Rev 18.8.21  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'*                  : Rev 21.4.12  No.209 売上管理　FL管理表の機能追加（s-1086） by 松尾
'************************************************************************
Dim xBGColor      '明細背景色
Dim xArrColName	  '明細配列(名前)
Dim xArrColClose  '明細配列(閉じるボタン付時、1)
Dim xWidth		  '明細セルwidth設定用
Dim xColIdx		  '明細作成用ﾙｰﾌﾟｶｳﾝﾀ
Dim xIdx          'ﾙｰﾌﾟｶｳﾝﾀ

Dim xBG			  '明細背景色設定用
Dim xFontColor1	  '率系(予算)項目文字色設定用
Dim xFontColor2	  '率系(実績)項目文字色設定用
Dim xFontColor3	  '率系(予測)項目文字色設定用
Dim xVal1		  '文字色設定時計算用
Dim xVal2		  '文字色設定時計算用
Dim xVal3		  '文字色設定時計算用
Dim xBorderVal	  '閾値(文字色設定計算用)

Dim xNotDisplayColumnNo '非表示可能項目番号
	
	
	'操作監視履歴(検索終了)
	If (PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If
	
	'明細ヘッダ情報定義
	ReDim xArrColName(31)
	ReDim xArrColClose(31)
	
	xArrColName(0) = "日付"
	xArrColName(1) = "曜日"
	xArrColName(2) = "売上予算"
	xArrColName(3) = "売上実績"
	xArrColName(4) = "売上予測"
	xArrColName(5) = "売上達成率"
	xArrColName(6) = "予測差異"
	xArrColName(7) = "人件費予算"
    If aplngPersonalCostRateCalculateMethod = P_CON_TOTAL_PERSONAL_COST Then
        xArrColName(8) = "総人件費実績"
	    xArrColName(9) = "総人件費率<br>予算"
	    xArrColName(10) = "総人件費率<br>実績"
	    xArrColName(11) = "総人件費率<br>予測"
    Else
        xArrColName(8) = "予算人件費率<br>予算"
        xArrColName(9) = "予算人件費率<br>予測"
        xArrColName(10) = "総人件費実績"
	    xArrColName(11) = "総人件費率<br>実績"
    End If
	xArrColName(12) = "PA人件費実績"
	xArrColName(13) = "PA人件費率<br>予算"
	xArrColName(14) = "PA人件費率<br>実績"
	xArrColName(15) = "PA人件費率<br>予測"
	xArrColName(16) = "総シフト人件費"
	xArrColName(17) = "総シフト<br>人件費率予算"
	xArrColName(18) = "総シフト<br>人件費率実績"
	xArrColName(19) = "総シフト<br>人件費率予測"
	xArrColName(20) = "PA<br>シフト人件費"
	xArrColName(21) = "PAシフト<br>人件費率予算"
	xArrColName(22) = "PAシフト<br>人件費率実績"
	xArrColName(23) = "PAシフト<br>人件費率予測"

    If aplngOutputType = P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY Then
	    xArrColName(24) = "予算労働時間"
	    xArrColName(25) = "実労働時間"
	    xArrColName(26) = "シフト時間"
	    xArrColName(27) = "予実差"
    Else
	    xArrColName(24) = ""
	    xArrColName(25) = "実労働時間"
	    xArrColName(26) = ""
	    xArrColName(27) = ""
    End If

	xArrColName(28) = "人時売上"
	xArrColName(29) = "原価予算"
	xArrColName(30) = "原価実績"
	xArrColName(31) = "原価率"
	
	xArrColClose(0) = "0"
	xArrColClose(1) = "0"
	xArrColClose(2) = "0"
	xArrColClose(3) = "0"
	xArrColClose(4) = "0"
	xArrColClose(5) = "0"
	xArrColClose(6) = "0"
	xArrColClose(7) = "0"
        If aplngPersonalCostRateCalculateMethod = P_CON_TOTAL_PERSONAL_COST Then
        xArrColClose(8) = "0"
	    xArrColClose(9) = "1"
	    xArrColClose(10) = "1"
	    xArrColClose(11) = "1"
    Else
        xArrColClose(8) = "1"
	    xArrColClose(9) = "1"
	    xArrColClose(10) = "0"
	    xArrColClose(11) = "1"
    End If
	xArrColClose(12) = "0"
	xArrColClose(13) = "1"
	xArrColClose(14) = "1"
	xArrColClose(15) = "1"
	xArrColClose(16) = "0"
	xArrColClose(17) = "1"
	xArrColClose(18) = "1"
	xArrColClose(19) = "1"
	xArrColClose(20) = "0"
	xArrColClose(21) = "1"
	xArrColClose(22) = "1"
	xArrColClose(23) = "1"
    If aplngOutputType = P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY Then
	    xArrColClose(24) = "1"
	    xArrColClose(25) = "0"
	    xArrColClose(26) = "1"
	    xArrColClose(27) = "1"
    Else
	    xArrColClose(24) = "0"
	    xArrColClose(25) = "0"
	    xArrColClose(26) = "0"
	    xArrColClose(27) = "0"
    End If

	xArrColClose(28) = "0"
	xArrColClose(29) = "0"
	xArrColClose(30) = "0"
	xArrColClose(31) = "0"
	
    '非表示にできる項目番号を取得
    For xIdx = 0 To Ubound(xArrColClose)
        If xArrColClose(xIdx) = "1" Then
            xNotDisplayColumnNo = xNotDisplayColumnNo & xIdx & "|"
        End If
    Next
    
    apblnMoveTEF06XFlg = cfCheckUseFunction_t("TEF06" & CStr(apintFcKbn), True) 'シフト入力への遷移が可能かチェック

    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"

%>
  <form name="frmMeisai">
<!-- 検索条件部作成 -->
	<% Call asMakeKensakuInfoHTML(0) %>
	
<!-- 明細部1 -->
	<br>
        <table>
            <tr>
                <td>
                    <table width="470px" class="tbl_radius tbl_shadow tbl_border">
                        <tr>
                            <td style="width:90px;"  class="cell_header cell_center">月間計</td>
                            <td style="width:100px;" class="cell_header cell_center">予算</td>
                            <td style="width:80px;"  class="cell_header cell_center">達成率</td>
                            <td style="width:100px;" class="cell_header cell_center">達成まで</td>
                            <td style="width:100px;" class="cell_header cell_center">着地見込</td>
                        </tr>
                        <tr>
                            <td class="cell_header cell_center">売上</td>
                            <td class="cell_field_odd cell_right">
                                <% '月間計売上予算
                                cwStr(FormatNumber(apMeisaiData(P_CON_COL_YOSAN_URI_S, 0),0,-1,0,-1)) %> </td>
                            <td class="cell_field_odd cell_right">
                                <% '月間計売上達成率
                                cwStr(cfRoundFormatNumber(apMeisaiData(P_CON_COL_TASSEIRITSU_URI_S, 0),1))%> %</td>
                            <td class="cell_field_odd cell_right">
                                <% '月間計売上達成まで(差異)
                                cwStr(FormatNumber(apMeisaiData(P_CON_COL_YOSAN_SAI_URI, 0),0,-1,0,-1)) %> </td>
                            <td class="cell_field_odd cell_right">
                                <% '月間計売上着地見込
                                cwStr(FormatNumber(apMeisaiData(P_CON_COL_CHAKUCHI_URI, 0),0,-1,0,-1)) %> </td>
                        </tr>
                        <tr>
                            <td class="cell_header cell_center">人件費</td>
                            <td class="cell_field_even cell_right">
                                <% '月間計人件費予算
                                cwStr(FormatNumber(apMeisaiData(P_CON_COL_YOSAN_JIN_S, 0),0,-1,0,-1)) %> </td>
                            <td class="cell_field_even cell_right">
                                <% '月間計人件費達成率
                                cwStr(cfRoundFormatNumber(apMeisaiData(P_CON_COL_TASSEIRITSU_JIN, 0),1))%> %</td>
                            <td class="cell_field_even cell_right">
                                <% '月間計人件費達成まで(差異)
                                cwStr(FormatNumber(apMeisaiData(P_CON_COL_YOSAN_SAI_JIN, 0),0,-1,0,-1)) %> </td>
                            <td class="cell_field_even cell_right">
                                <% '月間計人件費着地見込
                                cwStr(FormatNumber(apMeisaiData(P_CON_COL_CHAKUCHI_JIN, 0),0,-1,0,-1)) %> </td>
                        </tr>
                        <tr>
                        <td class="cell_header cell_center">原価</td>
                            <td class="cell_field_odd cell_right">
                                <% '月間計原価予算
                                cwStr( FormatNumber(apMeisaiData(P_CON_COL_YOSAN_GEN_S, 0),0,-1,0,-1)) %> </td>
                            <td class="cell_field_odd cell_right">
                                <% '月間計原価達成率
                                cwStr( cfRoundFormatNumber(apMeisaiData(P_CON_COL_TASSEIRITSU_GEN, 0),1))%> %</td>
                            <td class="cell_field_odd cell_right">
                                <% '月間計原価達成まで(差異)
                                cwStr( FormatNumber(apMeisaiData(P_CON_COL_YOSOKU_SAI_GEN, 0),0,-1,0,-1)) %> </td>
                            <td class="cell_field_odd cell_right">
                                <% '月間計原価着地見込
                                cwStr(FormatNumber(apMeisaiData(P_CON_COL_CHAKUCHI_GEN, 0),0,-1,0,-1)) %> </td>
                        </tr>
                    </table>
                </td>
                <td style="padding-left:50px;">
                    <%If aplngOutputType = P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY Then %>
                        <table width="220px" class="tbl_radius tbl_shadow tbl_border">
                            <tr>
                                <td class="cell_header cell_center" nowrap><span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TAR940_Yosoku_Work_Time')" >
                                    予測労働時間</span></td>
                                <td style="width:130px;" class="cell_field_odd cell_right">
                                    <%cwStr(cfFormatCommaNumber(apMeisaiData(P_CON_COL_MONTHLY_YOSOKU_WORK_TIME, 0),2)) %></td>
                            </tr>
                            <tr>
                                <td class="cell_header cell_center" nowrap><span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TAR940_Jitsu_Work_Time')" >
                                    実労働時間</span></td>
                                <td style="width:130px;" class="cell_field_even cell_right">
                                    <%cwStr(cfFormatCommaNumber(apMeisaiData(P_CON_COL_MONTHLY_WORK_TIME, 0),2)) %></td>
                            </tr>
                            <tr>
                                <td class="cell_header cell_center" nowrap>
                                    シフト時間</td>
                                <td style="width:130px;" class="cell_field_odd cell_right">
                                    <%cwStr(cfFormatCommaNumber(apMeisaiData(P_CON_COL_MONTHLY_SHIFT_TIME, 0),2)) %></td>
                            </tr>
                            <tr>
                                <td class="cell_header cell_center" nowrap><span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TAR940_Yosoku_Difference')" >
                                    予測差</span></td>
                                <td style="width:130px;" class="cell_field_even cell_right">
                                    <%cwStr(cfFormatCommaNumber(apMeisaiData(P_CON_COL_MONTHLY_YOSOKU_DIFFERENCE, 0),2)) %></td>
                            </tr>
                        </table>
                    <%End If %>
                </td>
                <td style="padding-left:20px; vertical-align:top;" >
                    <%If aplngOutputType = P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY Then %>
                        <table width="295px" class="tbl_radius tbl_shadow tbl_border">
                            <tr>
                                <td class="cell_header cell_center" nowrap><span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TAR940_Yosan_Achieve_Work_Time')" >
                                    予算達成のための労働時間</span></td>
                                <td style="width:130px;" class="cell_field_even cell_right">
                                    <%cwStr(cfFormatCommaNumber(apMeisaiData(P_CON_COL_MONTHLY_YOSAN_ACHIEVE_WORK_TIME, 0),2)) %></td>
                            </tr>
                            <tr>
                                <td class="cell_header cell_center" nowrap><span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TAR940_Getsumatsu_Yosoku_Work_Time')" >
                                    月末までの予測労働時間</span></td>
                                <td style="width:130px;" class="cell_field_odd cell_right">
                                    <%cwStr(cfFormatCommaNumber(apMeisaiData(P_CON_COL_MONTHLY_YOSOKU_GETSUMATSU_WORK_TIME, 0),2)) %></td>
                            </tr>
                            <tr>
                                <td class="cell_header cell_center" nowrap><span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TAR940_Shift_Adjust_Need_Time')" >
                                    シフト調整が必要な時間</span></td>
                                <td style="width:130px;" class="cell_field_even cell_right">
                                    <%cwStr(cfFormatCommaNumber(apMeisaiData(P_CON_COL_MONTHLY_ADJUST_NEED_TIME_SHIFT, 0),2)) %></td>
                            </tr>
                        </table>
                    <%End If %>
                </td>
                <td style="padding-left:20px;">
                    <%If aplngOutputType = P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY Then %>
                        <table width="245px" class="tbl_radius tbl_shadow tbl_border">
                            <tr>
                                <td class="cell_header cell_center" nowrap><span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TAR940_Uriage_Achieve_Work_Time')" >
                                    売上達成労働時間</span></td>
                                <td style="width:130px;" class="cell_field_odd cell_right">
                                    <%cwStr(cfFormatCommaNumber(apMeisaiData(P_CON_COL_MONTHLY_ACHIEVE_WORK_TIME_URI, 0),2)) %></td>
                            </tr>
                            <tr>
                                <td class="cell_header cell_center" nowrap><span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TAR940_Uriage_Yosoku_Work_Time')" >
                                    売上予測労働時間</span></td>
                                <td style="width:130px;" class="cell_field_even cell_right">
                                    <%cwStr(cfFormatCommaNumber(apMeisaiData(P_CON_COL_MONTHLY_YOSOKU_WORK_TIME_URI, 0),2)) %></td>
                            </tr>
                            <tr>
                                <td class="cell_header cell_center" nowrap><span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TAR940_Yosan_Cost_Rate')" >
                                    予算人件費率</span></td>
                                <td style="width:130px;" class="cell_field_odd cell_right">
                                    <%cwStr(cfRoundFormatNumber(apMeisaiData(P_CON_COL_MONTHLY_YOSAN_COST_RATE, 0),1)) %> </td>
                            </tr>
                            <tr>
                                <td class="cell_header cell_center" nowrap><span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TAR940_Average_Salary')" >
                                    平均時給</span></td>
                                <td style="width:130px;" class="cell_field_even cell_right">
                                    <%cwStr(cfFormatCommaNumber(apMeisaiData(P_CON_COL_MONTHLY_AVERAGE_SALARY, 0),1)) %></td>
                            </tr>
                        </table>
                    <%End If %>
                </td>
            </tr>
        </table>
<!-- 明細部2 -->
	<br>
	<table>
	  <tr>
	    <td>
		  <img src="<%cwStr(G_CON_IMG_BTN_ALL_DISPLAY)%>" class="img_button img_left" id="btnDispAllItem" alt="全項目表示"
	           onclick="asjMeisaiItemAllDisp();" /></td>
	  </tr>
	</table>
	
	<br>
	<table class="tbl_radius tbl_shadow tbl_border">
	<tbody>
	    <tr>
		<% For xColIdx = 0 to Ubound(xArrColName) 
                If Not xArrColName(xColIdx) = "" Then 

                    xWidth = "100px"
                    If xColIdx = 0 Then 
                        xWidth = "60px" 
                    ElseIf xColIdx = 1 Then
                        xWidth = "30px"
                    ElseIf xColIdx > 8 and xColIdx < 24 and xArrColClose(xColIdx) = "1" Then
                        '×付カラム
                        xWidth = "90px"
                    End If 

                    If xArrColName(xColIdx) = "予算労働時間" Then %>
                    <!-- 予算労働時間の説明レイヤを表示用 -->
                        <td class="cell_header cell_nopadding cell_ColClose<%cwStr(xColIdx)%>" width="<%cwStr(xWidth)%>" nowrap>
                            <div style="width:100%;height:100%;">
                                <div style="text-align:right;">
                                    <img src="<%cwStr(G_CON_IMG_BTN_CLOSE_MEISAI)%>" alt="閉じる" class="img_button imgColClose<%cwStr(xColIdx)%>" 
                                        onclick="asjImgColCloseClick('<%cwStr(xColIdx)%>')" />
                                    <table width="100%">
                                        <tr>
                                            <td style="text-align: center;" nowrap><span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TAR940_Yosan_Work_Time')" ><%cwStr(xArrColName(xColIdx))%></span></td>
                                        </tr>
                                    </table>
                                </div>
                            </div>
                        </td>
                    <% Else

                        If xArrColClose(xColIdx) = 1 Then %>
                            <td class="cell_header cell_nopadding cell_ColClose<%cwStr(xColIdx)%>" width="<%cwStr(xWidth)%>" nowrap>
                                <div style="width:100%;height:100%;">
                                    <div style="text-align:right;">
                                        <img src="<%cwStr(G_CON_IMG_BTN_CLOSE_MEISAI)%>" alt="閉じる" class="img_button imgColClose<%cwStr(xColIdx)%>" 
                                            onclick="asjImgColCloseClick('<%cwStr(xColIdx)%>')" />
                                        <table width="100%">
                                            <tr>
                                                <td style="text-align: center;" nowrap><%=xArrColName(xColIdx)%></td>
                                            </tr>
                                        </table>
                                    </div>
                                </div>
                            </td>
            <%          Else %>
                            <td class="cell_header cell_center" nowrap><%=xArrColName(xColIdx)%></td>
            <%          End If
                    End If
                End If
		   Next %>
		</tr>
		<% For xIdx = 0 To Ubound(apMeisaiData, 2)
			   '背景色、文字色設定
			   If apMeisaiData(P_CON_COL_SUMFLG, xIdx) = "1" Then
				    '月計行
				    xBG = "sub_cell_field"
			   Else
				   '明細(日計)データ部
				   xBG = "cell_Meisai cell_field_even"
				   
				   If (xIdx - 1) mod 2 = 0 Then
				       '偶数行は背景色を変更
					   xBG = "cell_Meisai cell_field_odd"
				   End If
			   End If %>
		<tr>

		<%     '月計の場合2カラム結合して値をセット
		       If apMeisaiData(P_CON_COL_SUMFLG, xIdx) = "1" Then %>
			       <td class="cell_header cell_center" colspan="2"><%cwStr(apMeisaiData(P_CON_COL_DATE, xIdx))%></td>
		<%     ElseIf apblnMoveTEF06XFlg Then %>
			       <td class="cell_center cell_Meisai <%cwStr(xBG)%>">
				       <a href="#" title="シフト入力" onsubmit="return false;" 
						  onclick="asjDateLinkOnClick('<%cwStr(apMeisaiData(P_CON_COL_URI_DATE, xIdx)) %>');">
						  <%cwStr(apMeisaiData(P_CON_COL_DATE, xIdx))%>
					   </a>
				   </td>
				   <td class="cell_center cell_Meisai <%cwStr(xBG & " " & apMeisaiData(P_CON_COL_DATE_CSS, xIdx))%>">
				       <% '曜日
				          cwStr(apMeisaiData(P_CON_COL_YOUBI, xIdx)) %>
				   </td>
		<%     Else %>
			       <td class="cell_center cell_Meisai <%cwStr(xBG)%>">
                       <%cwStr(apMeisaiData(P_CON_COL_DATE, xIdx))%>
				   </td>
				   <td class="cell_center cell_Meisai <%cwStr(xBG & " " & apMeisaiData(P_CON_COL_DATE_CSS, xIdx))%>">
				       <% '曜日
				          cwStr( apMeisaiData(P_CON_COL_YOUBI, xIdx)) %>
				   </td>

		<%     End If %>


			<td class="cell_right <%cwStr(xBG)%>">
				<% '予算売上
				   cwStr( FormatNumber(apMeisaiData(P_CON_COL_YOSAN_URI, xIdx),0,-1,0,-1)) %> </td>
			<td class="cell_right <%cwStr(xBG)%>">
				<% '売上実績
				   cwStr( FormatNumber(apMeisaiData(P_CON_COL_JISSEKI_URI, xIdx),0,-1,0,-1)) %> </td>
			<td class="cell_right <%cwStr(xBG)%>">
				<% '売上予測
				   cwStr( FormatNumber(apMeisaiData(P_CON_COL_YOSOKU_URI, xIdx),0,-1,0,-1)) %> </td>
			<td class="cell_right <%cwStr(xBG)%>">
				<% '売上達成率
				   cwStr( cfRoundFormatNumber(apMeisaiData(P_CON_COL_TASSEIRITSU_URI, xIdx),1))%> %</td>
			<td class="cell_right <%cwStr(xBG)%>">
				<% '予測差異
				   cwStr( FormatNumber(apMeisaiData(P_CON_COL_YOSOKU_SAI_URI, xIdx),0,-1,0,-1))%> </td>
			<% '総人件費率が総人件費閾値を超えている場合、赤文字表示
			   xFontColor1 = "black"
			   xFontColor2 = "black"
			   xFontColor3 = "black"
			   
			   xVal1 = cfRoundFormatNumber(apMeisaiData(P_CON_COL_YOSAN_RITSU_JIN, xIdx),1)    '総人件費率予算
			   xVal2 = cfRoundFormatNumber(apMeisaiData(P_CON_COL_JISSEKI_RITSU_JIN, xIdx),1)  '総人件費率実績
			   xVal3 = cfRoundFormatNumber(apMeisaiData(P_CON_COL_YOSOKU_RITSU_JIN, xIdx),1)   '総人件費率予測
			   
			   '総人件費率閾値がNOT NULLの場合のみ文字色を変更
			   If Not IsNull(apMeisaiData(P_CON_COL_JIN_HIRITSU_M ,xIdx)) and _
			      apMeisaiData(P_CON_COL_JIN_HIRITSU_M ,xIdx) <> "" Then
			       xBorderVal = cfRoundFormatNumber(apMeisaiData(P_CON_COL_JIN_HIRITSU_M ,xIdx),1)
			   
				   If CCur(xBorderVal) < CCur(xVal1) Then
				       xFontColor1 = "red"
				   End If
			   
				   If CCur(xBorderVal) < CCur(xVal2) Then
				       xFontColor2 = "red"
				   End If
			   
				   If CCur(xBorderVal) < CCur(xVal3) Then
				       xFontColor3 = "red"
				   End If
			   End if
			%>
   		<%     '総人件費率計算方法
		       If aplngPersonalCostRateCalculateMethod = P_CON_TOTAL_PERSONAL_COST Then %>
			<td class="cell_right <%cwStr(xBG)%>">
				<% '人件費予算
				   cwStr( FormatNumber(apMeisaiData(P_CON_COL_YOSAN_JIN, xIdx),0,-1,0,-1))%> </td>
			<td class="cell_right <%cwStr(xBG)%>">
				<% '総人件費実績
				   cwStr( FormatNumber(apMeisaiData(P_CON_COL_JISSEKI_JIN, xIdx),0,-1,0,-1))%> </td>		   
			<td class="cell_right cell_ColClose9 <%cwStr(xBG)%>" style="color:<%cwStr(xFontColor1)%>;">
				<% '総人件費率予算
				   cwStr( xVal1)%> %</td>
			<td class="cell_right cell_ColClose10 <%cwStr(xBG)%>" style="color:<%cwStr(xFontColor2)%>;">
				<% '総人件費率実績
				   cwStr( xVal2)%> %</td>
			<td class="cell_right cell_ColClose11 <%cwStr(xBG)%>" style="color:<%cwStr(xFontColor3)%>;">
				<% '総人件費率予測
				   cwStr( xVal3)%> %</td>
		<%     Else %>
			<td class="cell_right <%cwStr(xBG)%>">
				<% '人件費予算
				   cwStr( FormatNumber(apMeisaiData(P_CON_COL_YOSAN_JIN, xIdx),0,-1,0,-1))%> </td>
            <td class="cell_right cell_ColClose8 <%cwStr(xBG)%>" style="color:<%cwStr(xFontColor1)%>;">
				<% '予算人件費率予算
				   cwStr( xVal1)%> %</td>
			<td class="cell_right cell_ColClose9 <%cwStr(xBG)%>" style="color:<%cwStr(xFontColor3)%>;">
				<% '予算人件費率予測
				   cwStr( xVal3)%> %</td>
			<td class="cell_right <%cwStr(xBG)%>">
				<% '総人件費実績
				   cwStr( FormatNumber(apMeisaiData(P_CON_COL_JISSEKI_JIN, xIdx),0,-1,0,-1))%> </td>
			<td class="cell_right cell_ColClose11 <%cwStr(xBG)%>" style="color:<%cwStr(xFontColor2)%>;">
				<% '総人件費率実績
				   cwStr( xVal2)%> %</td>
		<%     End If %>
			<td class="cell_right <%cwStr(xBG)%>">
				<% 'PA人件費実績
				   cwStr( FormatNumber(apMeisaiData(P_CON_COL_JISSEKI_PA, xIdx),0,-1,0,-1))%> </td>

			<% 'PA人件費率がPA人件費閾値を超えている場合、赤文字表示
			   xFontColor1 = "black"
			   xFontColor2 = "black"
			   xFontColor3 = "black"
			   
			   xVal1 = cfRoundFormatNumber(apMeisaiData(P_CON_COL_YOSAN_RITSU_PA, xIdx),1)    'PA人件費率予算
			   xVal2 = cfRoundFormatNumber(apMeisaiData(P_CON_COL_JISSEKI_RITSU_PA, xIdx),1)  'PA人件費率実績
			   xVal3 = cfRoundFormatNumber(apMeisaiData(P_CON_COL_YOSOKU_RITSU_PA, xIdx),1)   'PA人件費率予測
			   
			   'PA人件費率閾値がNOT NULLの場合のみ文字色を変更
			   If Not IsNull(apMeisaiData(P_CON_COL_JIN_HIRITSU_M_PA ,xIdx)) and _
			      apMeisaiData(P_CON_COL_JIN_HIRITSU_M_PA ,xIdx) <> "" Then
			   
			       xBorderVal = cfRoundFormatNumber(apMeisaiData(P_CON_COL_JIN_HIRITSU_M_PA ,xIdx),1)
			   
			       If CCur(xBorderVal) < CCur(xVal1) Then
				       xFontColor1 = "red"
			       End If
			   
			       If CCur(xBorderVal) < CCur(xVal2) Then
				       xFontColor2 = "red"
			       End If
			   
			       If CCur(xBorderVal) < CCur(xVal3) Then
				       xFontColor3 = "red"
			       End If
			   End If
			%>			   
			<td class="cell_right cell_ColClose13 <%cwStr(xBG)%>" style="color:<%cwStr(xFontColor1)%>;">
				<% 'PA人件費率予算
				   cwStr( xVal1)%> %</td>
			<td class="cell_right cell_ColClose14 <%cwStr(xBG)%>" style="color:<%cwStr(xFontColor2)%>;">
				<% 'PA人件費率実績
				   cwStr( xVal2)%> %</td>
			<td class="cell_right cell_ColClose15 <%cwStr(xBG)%>" style="color:<%cwStr(xFontColor3)%>;">
				<% 'PA人件費率予測
				   cwStr( xVal3)%> %</td>

			<td class="cell_right <%cwStr(xBG)%>">
				<% '総シフト人件費実績
				   cwStr( FormatNumber(apMeisaiData(P_CON_COL_JISSEKI_SF, xIdx),0,-1,0,-1))%> </td>
			
			<% '総シフト人件費率が総人件費閾値を超えている場合、赤文字表示
			   xFontColor1 = "black"
			   xFontColor2 = "black"
			   xFontColor3 = "black"
			   
			   xVal1 = cfRoundFormatNumber(apMeisaiData(P_CON_COL_YOSAN_RITSU_SF, xIdx),1)    '総シフト人件費率予算
			   xVal2 = cfRoundFormatNumber(apMeisaiData(P_CON_COL_JISSEKI_RITSU_SF, xIdx),1)  '総シフト人件費率実績
			   xVal3 = cfRoundFormatNumber(apMeisaiData(P_CON_COL_YOSOKU_RITSU_SF, xIdx),1)   '総シフト人件費率予測
			   
			    '総人件費率閾値がNOT NULLの場合のみ文字色を変更
			   If Not IsNull(apMeisaiData(P_CON_COL_JIN_HIRITSU_M ,xIdx)) and _
			      apMeisaiData(P_CON_COL_JIN_HIRITSU_M ,xIdx) <> "" Then
			       
			       xBorderVal = cfRoundFormatNumber(apMeisaiData(P_CON_COL_JIN_HIRITSU_M ,xIdx),1)
			   
			       If CCur(xBorderVal) < CCur(xVal1) Then
				       xFontColor1 = "red"
			       End If
			   
			       If CCur(xBorderVal) < CCur(xVal2) Then
				       xFontColor2 = "red"
			       End If
			   
			       If CCur(xBorderVal) < CCur(xVal3) Then
				       xFontColor3 = "red"
			       End If
			   End If
			%>			   
			<td class="cell_right cell_ColClose17 <%cwStr(xBG)%>" style="color:<%cwStr(xFontColor1)%>;">
				<% '総人件費率予算
				   cwStr( xVal1)%> %</td>
			<td class="cell_right cell_ColClose18 <%cwStr(xBG)%>" style="color:<%cwStr(xFontColor2)%>;">
				<% '総人件費率実績
				   cwStr( xVal2)%> %</td>
			<td class="cell_right cell_ColClose19 <%cwStr(xBG)%>" style="color:<%cwStr(xFontColor3)%>;">
				<% '総人件費率予測
				   cwStr( xVal3)%> %</td>

			<td class="cell_right <%cwStr(xBG)%>">
				<% 'PAシフト人件費実績
				   cwStr( FormatNumber(apMeisaiData(P_CON_COL_JISSEKI_PA_SF, xIdx),0,-1,0,-1))%> </td>
			
			<% 'PAシフト人件費率がPA人件費閾値を超えている場合、赤文字表示
			   xFontColor1 = "black"
			   xFontColor2 = "black"
			   xFontColor3 = "black"
			   
			   xVal1 = cfRoundFormatNumber(apMeisaiData(P_CON_COL_YOSAN_RITSU_PA_SF, xIdx),1)    'PAシフト人件費率予算
			   xVal2 = cfRoundFormatNumber(apMeisaiData(P_CON_COL_JISSEKI_RITSU_PA_SF, xIdx),1)  'PAシフト人件費率実績
			   xVal3 = cfRoundFormatNumber(apMeisaiData(P_CON_COL_YOSOKU_RITSU_PA_SF, xIdx),1)   'PAシフト人件費率予測
			   
			   'PA人件費率閾値がNOT NULLの場合のみ文字色を変更
			   If Not IsNull(apMeisaiData(P_CON_COL_JIN_HIRITSU_M_PA ,xIdx)) and _
			      apMeisaiData(P_CON_COL_JIN_HIRITSU_M_PA ,xIdx) <> "" Then
			   
			       xBorderVal = cfRoundFormatNumber(apMeisaiData(P_CON_COL_JIN_HIRITSU_M_PA ,xIdx),1)
			   
			       If CCur(xBorderVal) < CCur(xVal1) Then
				       xFontColor1 = "red"
			       End If
			   
			       If CCur(xBorderVal) < CCur(xVal2) Then
				       xFontColor2 = "red"
			       End If
			   
			       If CCur(xBorderVal) < CCur(xVal3) Then
				       xFontColor3 = "red"
			       End If
			   End If
			%>			   
			<td class="cell_right cell_ColClose21 <%cwStr(xBG)%>" style="color:<%cwStr(xFontColor1)%>;">
				<% 'PAシフト人件費率予算
				   cwStr( xVal1)%> %</td>
			<td class="cell_right cell_ColClose22 <%cwStr(xBG)%>" style="color:<%cwStr(xFontColor2)%>;">
				<% 'PAシフト人件費率実績
				   cwStr( xVal2)%> %</td>
			<td class="cell_right cell_ColClose23 <%cwStr(xBG)%>" style="color:<%cwStr(xFontColor3)%>;">
				<% 'PAシフト人件費率予測
				   cwStr( xVal3)%> %</td>
            <%If aplngOutputType = P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY Then %>
			    <td class="cell_right cell_ColClose24 <%cwStr(xBG)%>">
				    <% '予算労働時間
				       cwStr( cfRoundFormatNumber(apMeisaiData(P_CON_COL_YOSAN_WORK_TIME, xIdx),2))%> </td>
            <%End If %>
			<td class="cell_right <%cwStr(xBG)%>">
				<% '実労働時間
				   cwStr( cfRoundFormatNumber(apMeisaiData(P_CON_COL_WORK_TIME, xIdx),2))%> </td>
            <%If aplngOutputType = P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY Then %>
			    <td class="cell_right cell_ColClose26 <%cwStr(xBG)%>">
				    <% 'シフト時間
				       cwStr( cfRoundFormatNumber(apMeisaiData(P_CON_COL_SHIFT_TIME, xIdx),2))%> </td>
			    <td class="cell_right cell_ColClose27 <%cwStr(xBG)%>">
				    <% '予実差
				       cwStr( cfRoundFormatNumber(apMeisaiData(P_CON_COL_YOJITSU_DIFFERENCE, xIdx),2))%> </td>
            <%End If %>
			<td class="cell_right <%cwStr(xBG)%>">
				<% '人時売上
				   cwStr( FormatNumber(apMeisaiData(P_CON_COL_NINJI_URI, xIdx),0,-1,0,-1))%> </td>
			<td class="cell_right <%cwStr(xBG)%>">
				<% '原価予算
				   cwStr( FormatNumber(apMeisaiData(P_CON_COL_YOSAN_GEN, xIdx),0,-1,0,-1))%> </td>
			<td class="cell_right <%cwStr(xBG)%>">
				<% '原価実績
				   cwStr( FormatNumber(apMeisaiData(P_CON_COL_JISSEKI_GEN, xIdx),0,-1,0,-1))%> </td>   
			
			<% '原価率が原価率閾値を超えている場合、赤文字表示
			   xFontColor1 = "black"
			   xVal1 = cfRoundFormatNumber(apMeisaiData(P_CON_COL_GENKA_RITSU, xIdx),1)
			   '原価率閾値がNOT NULLの場合のみ文字色を変更
			   If Not IsNull(apMeisaiData(P_CON_COL_GEN_HIRITSU_M ,xIdx)) and _
			      apMeisaiData(P_CON_COL_GEN_HIRITSU_M ,xIdx) <> "" Then
			   
			       xBorderVal = cfRoundFormatNumber(apMeisaiData(P_CON_COL_GEN_HIRITSU_M, xIdx),1) '原価率
			   
				   If CCur(xBorderVal) < CCur(xVal1) Then
				       xFontColor1 = "red"
				   End If
			   End If
			%> 
			<td class="cell_right <%cwStr(xBG)%>" style="color:<%cwStr(xFontColor1)%>;">
				<% '原価率
				   cwStr( xVal1)%> %</td>
		  </tr>
	    <% Next %>
	</tbody>
	</table>
      
    <input type="hidden" id="hidNotDisplayColumnNo" value="<%cwStr(xNotDisplayColumnNo) %>" />
  </form>
  
<script language="javascript">
<!--
	// 選択されている企業CD、店舗CD、Wk作成日時、再計算フラグをfrmKensakuに移送
    frmKensaku.hidSelMeisaiKigyo.value = '<%cwStr(apMeisaiKigyoCd)%>';
    frmKensaku.hidSelMeisaiTenpo.value = '<%cwStr(apMeisaiTenpoCd)%>';
    frmKensaku.hidWkCreateDate.value = '<%cwStr(apstrSelectSysDate)%>';
	
	<% If apintEditFlg = P_CON_HYOJI_RECALC Then %>
		frmKensaku.hidFlgReCalc.value = '1';
	<% Else %>
		frmKensaku.hidFlgReCalc.value = '0';
	<% End If %>
	
	// 検索条件Cookie保存
	asjSetCookieForPageMove();
	
	// ダウンロードボタン表示(検索押下時、データが存在する場合のみ)
	asjSetImgDownLoadDisplay(1);


/** 画面ロード時 **/
$(function () {

	// 再計算処理の場合、アラートメッセージを表示
	if (frmKensaku.hidFlgReCalc.value == "1"){
		setTimeout(function(){ alert('シフト入力での更新内容が反映されました。'); }, 500);
		frmKensaku.hidFlgReCalc.value = "0";
	}
})


-->
</script>
<%
End Sub 


Sub asMakeKensakuInfoHTML(ByVal xErr)
'************************************************************************
'*	関数名			: Sub asMakeKensakuInfoHTML
'*	機能概要		: 明細HTML作成(検索条件表示部)
'*	引数			: ByVal xErr: ｴﾗｰｺｰﾄﾞ
'*	備考			:
'*	更新履歴		: Rev 12.4.4 新勤怠管理3次フェーズ対応  by 池松
'*                  : Rev 16.12.15   No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'************************************************************************
Dim xIdx		  'ﾙｰﾌﾟｶｳﾝﾀ
Dim xSelectIdx	  '明細店舗名ﾘｽﾄ(何番目が選択されているか)
Dim xVal		  '明細店舗ﾘｽﾄのvalue値
Dim xDivHeight    '明細検索条件(赤枠)の高さ(ｼﾞｰ時、企業名分+する)
Dim xDispPDFTbl   'PDFﾎﾞﾀﾝ領域表示切替
Dim xDispPDFAll   'PDF(全店舗)ﾎﾞﾀﾝ表示切替
Dim xDispPDF      'PDF(選択店舗)ﾎﾞﾀﾝ表示切替
Dim xDispPDFTenpo 'PDF(店舗ﾛｸﾞｲﾝ時)ﾎﾞﾀﾝ表示切替
Dim xBackBtn	  '前のﾃﾞｰﾀﾎﾞﾀﾝ表示切替
Dim xNextBtn	  '次のﾃﾞｰﾀﾎﾞﾀﾝ表示切替
Dim xDispBtnTbl	  '前/次 ﾎﾞﾀﾝ表示領域表示切替
	
	'次へ/前へボタン表示制御
	'初期化
	xBackBtn = "hidden"
	xNextBtn = "hidden"
	xDispBtnTbl = "display:none;"

	If apintTenpoKbn = 1 Then
		'店舗セレクトボックスの現在選択されているデータ位置を取得(総合計選択時以外かつ本部ログイン時のみ)
		For xIdx = 0 To Ubound(apstrSelTenpoData, 2)
			xVal = Right("00000000" & apstrSelTenpoData(2,xIdx), 8) & _
			       Right("00000" & apstrSelTenpoData(0,xIdx), 5)
			If CStr(xVal) = CStr(apstrSelectTenpoCd) Then 
				xSelectIdx = xIdx
			End If
		Next
	
		'現在の選択位置が0よりも大きい場合は、「前へ」を表示
		If 0 < xSelectIdx Then
			xBackBtn = "visible"
		End If 
	
		'現在の選択位置が総選択肢件数よりも小さい場合は、「次へ」を表示
		If xSelectIdx < Ubound(apstrSelTenpoData, 2) Then
			xNextBtn = "visible"
		End If
	End If
	
	If xBackBtn = "visible" or xNextBtn = "visible" Then
		xDispBtnTbl = "display:block;"
	End If
	
	'PDF出力ﾎﾞﾀﾝ表示制御
	xDispPDFAll = "display:none;"
	xDispPDF = "display:none;"
	xDispPDFTbl = "display:none;"
	xDispPDFTenpo = "display:none;"
	
	'本部ﾛｸﾞｲﾝ時かつ対象が2店舗以上の場合、「全店舗」ﾎﾞﾀﾝを表示
	If apintTenpoKbn = 1 Then
	    If Ubound(apstrSelTenpoData, 2) > 0 Then
		    xDispPDFAll = "display:block;"
	    End If
	End If
			
	'ｴﾗｰ発生時(検索データ無し)時も、ﾎﾞﾀﾝは表示しない
	If xErr <> SQL_DATA_NONE Then
		If apintTenpoKbn = 1 Then 
			'本部ﾛｸﾞｲﾝ時は「選択店舗PDF」ﾎﾞﾀﾝ
			xDispPDF = "display:block;"
		Else
			'店舗ﾛｸﾞｲﾝ時は「店舗PDF」ﾎﾞﾀﾝ
			xDispPDFTenpo = "display:block;"
		End If
	End If

	'PDF出力ﾎﾞﾀﾝ表示領域の切替
	If xDispPDFAll = "display:block;" or xDispPDF = "display:block;" or xDispPDFTenpo = "display:block;" Then
		xDispPDFTbl = "display:block;"
	End If
	
	'検索情報高さ設定(ｼﾞｰﾛｸﾞｲﾝ時は企業名分高さを取る)
	If CLng(apintFcKbn) = G_CON_FC_MODE_SEE Then
		xDivHeight = "55px"
	Else
		xDivHeight = "35px"
	End If
%>

<!-- ページ遷移用hidden -->
	<input type="hidden" name="hidSelPos" value="<%cwStr(xSelectIdx)%>">
<!-- 前へ / 次へボタン-->
	<br>
    <div class="divMeisaiJouken" style="width:820px;">
	<table style="<%cwStr(xDispBtnTbl)%>">
	  <tr>
	    <td>
	      <img src="<%cwStr(G_CON_IMG_BTN_SUB_PREV_DATA)%>" class="img_button img_left" id="btnPrevData" alt="前のデータ"
	           onclick="asjBtnMovePage('0');" style="visibility:<%cwStr(xBackBtn)%>" /></td>
	    <td>
	      <img src="<%cwStr(G_CON_IMG_BTN_SUB_NEXT_DATA)%>" class="img_button img_left" id="btnNextData" alt="次のデータ"
	           onclick="asjBtnMovePage('1');" style="visibility:<%cwStr(xNextBtn)%>" />
	  </td></tr>
	</table>

<!-- 検索条件表示部 -->
	  <div class="divMeisaiFrame">
		<table>
		  <tr>
		    <td width="60px">対象期間</td>
		    <td width="490px">：&nbsp;&nbsp;<%cwStr(apMeisaiData(P_CON_COL_TAISYOBI, 0))%></td>
		  </tr>
<%  'FCｼﾞｰ時、企業名を表示する
    If CLng(apintFcKbn) = G_CON_FC_MODE_SEE Then %>
		<tr>
		  <td width="60px">企業名(R)</td>
		  <td colspan="3">：&nbsp;&nbsp;<%cwStr(apstrSelTenpoData(3, xSelectIdx))%></td>
		</tr>
<%  End If %>
		  
<% '店舗ログイン時は非表示
	If apintTenpoKbn = 1 Then %>
		  <tr>
			<td width="60px">店舗名</td>
		    <td colspan="3">：&nbsp;&nbsp;
			  <select name="selTenpoMeisai" class="sel_MeisaiTenpo" onchange="asjSelMeisaiTenpoChange(this.value)">
<%  		  For xIdx = 0 To Ubound(apstrSelTenpoData, 2) 
  					xVal = Right("00000000" & apstrSelTenpoData(2,xIdx), 8) & Right("00000" & apstrSelTenpoData(0,xIdx), 5)
  					If CStr(xVal) = CStr(apstrSelectTenpoCd) Then  %>
						<option value="<%cwStr(xVal)%>" selected>
						  <%cwStr(apstrSelTenpoData(1, xIdx))%></option>
<%                  Else %>
				        <option value="<%cwStr(xVal)%>">
				          <%cwStr(apstrSelTenpoData(1, xIdx))%></option>
<%                  End If %>
<%            Next %>
			  </select>
			  
		    </td>
		  </tr>
<%  Else %>
		<% '店舗ログイン時はログイン企業CD+店舗CD %>
		<input type="hidden" name="selTenpoMeisai" value="<%cwStr(Right("00000000" & apstrKigyoCd, 8) & Right("00000" & apstrTenpoCd, 5))%>">
<%  End If %>
		</table>
	</div>

<!-- PDF出力・再計算ボタン-->	
	<br>
	<table style="<%cwStr(xDispPDFTbl)%>">
	  <tr>
	    <td>
		  <img src="<%cwStr(G_CON_IMG_BTN_ALLDATA_PDF)%>" class="img_button img_left" id="btnOutPDFAll" alt="全店舗PDF出力"
	           style="<%cwStr(xDispPDFAll)%>" onclick="asjOutPDFAllOnClick();" /></td>
	    <td>
	      <img src="<%cwStr(G_CON_IMG_BTN_SELECTDATA_PDF)%>" class="img_button img_left" id="btnOutPDF" alt="選択店舗PDF出力"
	           style="<%cwStr(xDispPDF)%>" onclick="asjOutPDFOnClick();" />
	    </td>
	    <td>
	      <img src="<%cwStr(G_CON_IMG_BTN_DATA_PDF)%>" class="img_button img_left" id="btnOutPDFForTenpo" alt="店舗PDF出力"
	           style="<%cwStr(xDispPDFTenpo)%>" onclick="asjOutPDFOnClick();" />
	    </td>
	<% 'シフトからの戻りフラグ=1の場合のみ、表示(再計算ボタン)
		If apintBackFlg = "1" Then %>
			<td width="32px" style="background-color:green;">
			  <img src="<%cwStr(G_CON_IMG_BTN_RECALCULATION)%>" class="img_button img_left" id="btnReCalc" alt="再計算"
			       onclick="asjReCalcOnClick();"  />
			</td>
			<% '店舗ログイン時は非表示
			If apintTenpoKbn = 1 Then %>		
				<td>
					<label class="forMessage">
						他店分(応援)のシフト人件費は再計算では反映されません。<br>
					    反映させる場合は、再度検索を行ってください。
					</label>
				</td>
			<%  End If %>	
	<%  End If %>
	  </tr>
	</table>
  </div>
<%
End Sub



Sub asErrorHTML(ByVal xErrCd)
'************************************************************************
'*	関数名			: Sub asErrorHTML
'*	機能概要		: DBエラー時のHTML文作成
'*	引数			: ByVal xErrCd(IN):SQL_DATA_NONE･･･ﾃﾞｰﾀ無し・SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*	備考			:
'*	更新履歴		: Rev 12.4.6 新勤怠管理3次フェーズ対応 by 池松
'*                  : Rev 16.12.15   No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'************************************************************************
	Dim xMsg  'エラーメッセージ
	
	'エラー分別
	Select Case xErrCd
		Case SQL_DATA_NONE
			'「検索データはありませんでした」
			xMsg = MSG_INF007
		Case SQL_DATA_DEL
			'「"ユーザによりデータが削除されています<br>検索をやり直してください"」
			xMsg = MSG_ERR002
        Case G_CON_RESULT_CODE_NG
		    '「内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスク（0120-453-016）までご連絡ください。」
		    xMsg = MSG_ERR057
	    Case Else
		    '「現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。」
		    xMsg = MSG_ERR001
	End Select
	
	If CLng(xErrCd)<>SQL_NG Then
		'操作監視履歴(検索終了)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False,apstrSysDate)
		End If
	End If
	
	'----------------------------------------------
	'画面出力準備
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	'HTML作成
	'明細表示時、かつ検索ﾃﾞｰﾀ無しの場合のみ検索条件部を表示する
	if apHeaderDispFlg = True Then %>
		<form name="frmMeisai">
<%		Call asMakeKensakuInfoHTML(SQL_DATA_NONE)
	else %>
		<form name="frmMeisaiErr">
<%	end if %>
    <br>
	<table height="50px" width="820px">
	<tr align="center">
		<td nowrap align="center">
			<span class="forMessage"><% = xMsg %></span>
		</td>
	</tr>
	</table>
  </form>
  
<!-- 詳細分析ﾎﾞﾀﾝを表示する(ﾃﾞｰﾀ無し時のみ) -->
<% If CLng(xErrCd)=SQL_DATA_NONE and apintEditFlg = P_CON_HYOJI_KENSAKU Then %>
		<script language="javascript">
		<!--
			// 選択されている店舗CDをfrmKensakuに移送
		    frmKensaku.hidSelMeisaiKigyo.value = '<%cwStr(apMeisaiKigyoCd)%>';
		    frmKensaku.hidSelMeisaiTenpo.value = '<%cwStr(apMeisaiTenpoCd)%>';
			// 検索条件Cookie保存
			asjSetCookieForPageMove();
		-->
		</script>
<%	End If 
End Sub
%>

<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "ShIft_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common/fccommon.asp"-->
<!--#INCLUDE FILE="ter100.css"-->
<!--#INCLUDE FILE="error.asp"-->
<!--#INCLUDE FILE="kensaku.asp"-->
<%
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : レポート表示
'*  備考        : 
'*  更新履歴    : Rev 12.7.11  新勤怠管理4次フェーズ対応 by 江崎
'*              : Rev 13.5.29  日別時間売上データの取得仕様バグ対応 by 土井
'*              : Rev 13.11.29 出勤時間＆休憩開始時間一致時バグの対応 by 吉村
'*              : Rev 13.12.4  出勤時間＆休憩開始時間一致時バグの対応 by 吉村
'*              : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*              : Rev 14.11.17 INCLUDE見直し by 安田
'*              : Rev 15.1.16  勤怠シフト改修５次 by 内田
'*              : Rev 15.9.1   自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.7  【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*              : Rev 15.10.23 開始時間バグ修正(FC店舗判断間違い) by tamura
'*              : Rev 16.4.1  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*              : Rev 16.4.1  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*              : Rev 16.6.2 60進表示の不具合対応 by 福岡
'*              : Rev 17.8.7 【保守対応】乖離時間の表示誤り対応 by 末永
'*              : Rev 17.10.2 No.17_058  シフト予定実績表不具合対応 by 西野
'*              : Rev 18.8.7  No.17_088 勤怠大改修PJ_2次（s-682） by 吉村み
'*              : Rev 21.8.9  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by tamura
'************************************************************************
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True

Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt

Dim apintDispMode           '表示モード【1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ】
Dim apintWkCreate			'Wk作成ﾌﾗｸﾞ【0:作成しない 1:作成する】
Dim apstrSelectSysDate      'Wk作成日時

Dim apstrSessionID			'SESSIONID
Dim apstrSysDate			'システム日付(帳票作成日付)
Dim agstrServerName			'ｻｰﾊﾞｰ名

Dim apintReqJoken			'選択検索条件【0:日付指定 1:期間指定】
Dim apstrReqSelKigyoCd		'選択企業CD【0:選択無し その他:選択企業CD】
Dim apstrReqSelTenpoCd		'選択店舗CD【NOSELECT:選択なし、その他:選択店舗CDのCSV】
Dim apstrReqSelBusyoCd		'選択部署CD【NOSELECT:選択なし、その他:選択部署CD】
Dim apintAddJyoken          '検索条件追加【0:店舗CDを追加しない/1:店舗CDを追加する】
Dim apstrSelectTenpoCd      '明細表示対象店舗CD
Dim apstrSelectTaisyobi		'明細表示対象対象日
Dim apstrTaisyoEmployee     '明細表示対象従業員
Dim apstrReqFromDate		'選択年月日(From)
Dim apstrReqToDate			'選択年月日(To)
Dim apstrReqGetudoDate		'選択年月日(月度)
Dim apstGatudoJ_FromDate	'[月度]従業員年月日(From)
Dim apstGatudoJ_ToDate		'[月度]従業員年月日(To)
Dim apstGatudoP_FromDate	'[月度]パート年月日(From)
Dim apstGatudoP_ToDate		'[月度]パート年月日(To)
Dim apstrReqEmployee		'選択従業員区分
Dim apstrReqOoEndisp		'選択応援元表示区分
Dim apstrReqBudRet			'選択予実検索
Dim apstrReqSaiOn			'選択予実検索(差異対象)・出勤
Dim apstrReqSaiOut			'選択予実検索(差異対象)・退勤
Dim apstrReqWorkTimeDIff	'選択予実検索(分指定)
Dim apintReqHyojiJoken         '表示条件(日別・従業員別)
Dim apintReqChakuchi           '労働時間着地予測を表示する
Dim apintReqKairiTime          '予実の乖離時間を表示する
Dim apintReqJitudoTimeChoka    '実働時間超過データ
Dim apintReqJitudoTimeHusoku   '実働時間不足データ
Dim aplngReqEmployeeCD		   '検索従業員CD
Dim apstrSyainNm               '検索従業員名
Dim apShihutoInputSeniFlg      'ｼﾌﾄ入力遷移フラグ
Dim apWeekShihutoInputSeniFlg  '期間ｼﾌﾄ入力遷移フラグ
Dim xGetsudoYM_Syain		   '月度(社員)
Dim xGetsudoYM_PA 			   '月度(PA)
Dim apstrKintaiJugyoinCD	   '勤怠・シフトデータのある従業員CD(従業員別検索用)

Dim apstrKensakuFromDate    '検索条件のFrom
Dim apstrKensakuToDate		'検索条件のTo

Dim apSelTenpoIndex         '店舗表示順
Dim apYjtTenpoList          '検索店舗Index

Dim apHeaderDispFlg         '明細作成時、ヘッダ部分を表示するか否か

Dim apstrSql                '明細取得用SQL

Dim aplngKigyoCd			'ﾛｸﾞｲﾝ企業ｺｰﾄﾞ
Dim aplngTenpoCd			'ﾛｸﾞｲﾝ店舗ｺｰﾄﾞ
Dim apstrPgID				'プログラムID(TER100;通常 TER101;FCｼﾞｰ TER102;FCｻﾞｰ TER103;SVR)
Dim apintFcKbn				'FC区分:処理IDの末尾(0:通常機能 1:FCｼﾞｰ機能 2:FCｻﾞｰ機能 3SVR機能)
Dim apstrLogonId			'LOGONID
Dim apintKbn				'本部 or 店舗
Dim apstrKiten				'基点日

Dim apstrJyugyoinData()		'対象従業員情報
Dim apstrShiftData()		'対象シフトデータ
Dim apstrKintaiData()		'対象勤怠データ
Dim apstrOuEndata()			'対象応援データ
Dim apstrInsData()			'ﾜｰｸﾃｰﾌﾞﾙ登録用配列
Dim apintChuiMsgFlg         '注意書き表示/非表示判断
Dim apintKensakuFlg			'検索ボタン押下判断
Dim apintReturnbtnFlg		'戻るボタン表示判断
Dim aplnglinkEmployeeCD		'リンク押下時従業員CD

'-- ﾜｰｸﾃｰﾌﾞﾙ作成前編集用-sta
Dim apstrKintaifromTbl()		'勤怠登録Fromﾃﾞｰﾀ一時配列
Dim apstrKintaiToTbl()			'勤怠登録Toﾃﾞｰﾀ一時配列
Dim apstrKintaiDelTbl()			'勤怠ﾃﾞｰﾀ使用しないｲﾝﾃﾞｯｸｽ(redim preserveで途中の値を変更するとエラーとなるため)
Dim apstrKintaiDelIndex
Dim apstrKintaiSortFromTbl()	'勤怠登録Fromﾃﾞｰﾀ並び替え後一時配列 (差異ﾃﾞｰﾀ用)
Dim apstrKintaiSortToTbl()		'勤怠登録Toﾃﾞｰﾀ並び替え後一時配列 (差異ﾃﾞｰﾀ用)
Dim apstrShihutoSortFromTbl()	'ｼﾌﾄ登録Fromﾃﾞｰﾀ並び替え後一時配列 (差異ﾃﾞｰﾀ用)
Dim apstrShihutoSortToTbl()		'ｼﾌﾄ登録Toﾃﾞｰﾀ並び替え後一時配列 (差異ﾃﾞｰﾀ用)
Const CON_CAL_DATE = "2012/01/01"		'日付計算用固定値
Dim apstrShihutofromTbl()		'ｼﾌﾄ登録Fromﾃﾞｰﾀ一時配列(従業員別)
Dim apstrShihutoToTbl()			'ｼﾌﾄ登録Toﾃﾞｰﾀ一時配列(従業員別)
Dim apstrShihutoDelTbl()		'ｼﾌﾄﾃﾞｰﾀ使用しないｲﾝﾃﾞｯｸｽ(redim preserveで途中の値を変更するとエラーとなるため)
'-- ﾜｰｸﾃｰﾌﾞﾙ作成前編集用-end

'-- 帳票表示設定用-sta
Dim apstrJoinSql			'JOIN用SQL(帳票表示設定取得時)
Dim apstrKigyoCD_L
Dim apstrKigyoNM_L
Dim apstrKigyoCD_R
Dim apstrKigyoDisp_R
Dim apstrTenpoNM
'-- 帳票表示設定用-end

Dim apstrSelTaisyobiData()  '対象日セレクトボックス用データ
Dim apintTaisyobiCnt		'対象日件数
Dim apstrSelTenpoData()     '店舗セレクトボックス用データ
Dim apintTenpoCnt			'店舗件数
Dim apstrSelEmployeeData()  '従業員セレクトボックス用データ
Dim aplngEmployeeCnt		'従業員件数

Dim apstrShIftStartTime		'ｼﾌﾄ開始時間
Dim apstrMeisaiData()       '明細表示用取得データ

Dim apstrDispKigyoNm		'企業名表示(ｼﾞｰ・ｻﾞｰ時)

Dim apstrTempTenpoCd		'店舗CSVの結果

Dim apstrTenpoStartTime		'VM_店舗別勤怠設定の開始時間

'■変数宣言(基本必須)
Dim apRequestDataMap    'パラメータリスト取得用'
Dim apPageMoveUtil      '画面遷移用'
Dim apintPageMove       '画面遷移モード'

Dim apstrKigyoCD_Gatudo

Dim apstrKintaiUseKubun '勤怠使用区分

Const P_CON_COL_BUSYONM            = 0	 '部署名称
Const P_CON_COL_JYUGYOINKBN        = 1	 '従区
Const P_CON_COL_JYUGYOINNM         = 2	 '氏名

Const P_CON_COL_SHIFT_SYUKKIN_S    = 3	 'ｼﾌﾄ出勤時間1
Const P_CON_COL_SHIFT_SYUKKIN_E    = 11	 'ｼﾌﾄ出勤時間9

Const P_CON_COL_SHIFT_TAIKIN_S     = 12	 'ｼﾌﾄ退勤時間1
Const P_CON_COL_SHIFT_TAIKIN_E     = 20	 'ｼﾌﾄ退勤時間9

Const P_CON_COL_JISSEKI_SYUKKIN_S  = 21	 '実績出勤時間1
Const P_CON_COL_JISSEKI_SYUKKIN_E  = 29	 '実績出勤時間9

Const P_CON_COL_JISSEKI_TAIKIN_S   = 30	 '実績退勤時間1
Const P_CON_COL_JISSEKI_TAIKIN_E   = 38	 '実績退勤時間9

Const P_CON_COL_SHIFT              = 39	 'ｼﾌﾄ時間
Const P_CON_COL_JISSEKI            = 40	 '実績時間

Const P_CON_COL_SHIFT_NM           = 41	 'ｼﾌﾄ勤務区分名称
Const P_CON_COL_JISSEKI_NM         = 42	 '勤務区分名称

Const P_CON_COL_RAIKYAKU_START     = 43	 '来客人数0
Const P_CON_COL_RAIKYAKU_END       = 66	 '来客人数23

Const P_CON_COL_URIAGE_START       = 67	 '売上実績(千円)0
Const P_CON_COL_URIAGE_END         = 90	 '売上実績(千円)23

Const P_CON_COL_SYOZOKU_TENPO_CD   = 91	 '所属店舗CD
Const P_CON_COL_SYOZOKU_TENPO      = 92	 '所属店舗名称
Const P_CON_COL_SYOZOKU_BUSYO_CD   = 93	 '所属部署CD
Const P_CON_COL_SYOZOKU_BUSYO      = 94	 '所属部署名称

Const P_CON_COL_SHIFT_FUKA         = 95	 'ｼﾌﾄ表示不可ﾌﾗｸﾞ
Const P_CON_COL_JISSEKI_FUKA       = 96	 '実績表示不可ﾌﾗｸﾞ

Const P_CON_COL_TENPO              = 97	 '店舗名称

Const P_CON_COL_KIGYO_CD           = 98	 '企業ｺｰﾄﾞ
Const P_CON_COL_TENPO_CD           = 99	 '店舗ｺｰﾄﾞ
Const P_CON_COL_BUSYO_CD           = 100 '部署ｺｰﾄﾞ

Const P_CON_COL_KINMU_SAI_KEI      = 101 '勤務区分差異⇒全部のﾃﾞｰﾀの中で存在する場合、1
Const P_CON_COL_ERROR_KEI          = 102 '表示不可ﾌﾗｸﾞ(ｼﾌﾄ表示不可ﾌﾗｸﾞ＋実績表示不可ﾌﾗｸﾞ)⇒全部のﾃﾞｰﾀの中で存在する場合、1

Const P_CON_COL_SHIFT_CD           = 103 'ｼﾌﾄ勤務区分
Const P_CON_COL_JISSEKI_CD         = 104 '勤務区分
Const P_CON_COL_START_TIME         = 105 '開始時間
Const P_CON_COL_JYUGYOINCD         = 106 '社員CD
Const P_CON_COL_KAIRI_TIME         = 107 '乖離時間
Const P_CON_COL_WEEK_NAME          = 108 '曜日
Const P_CON_COL_YEAR_MONTH_DAY     = 109 '年月日
Const P_CON_COL_HOLIDAY            = 110 '祝祭日ﾌﾗｸﾞ
Const P_CON_COL_CHAKUCHI_FLG       = 111 '着地予測時間ﾌﾗｸﾞ
Const P_CON_COL_CHAKUCHI_TIME      = 112 '着地予測時間
Const P_CON_COL_OUENHYOJI_FLG      = 113 '応援表示ﾌﾗｸﾞ
Const P_CON_CO_TAISYO_KIKAN        = 114 '対象期間
Const P_CON_COL_SHIFT_60           = 115 'ｼﾌﾄ時間_60
Const P_CON_COL_JISSEKI_60         = 116 '実績時間_60
Const P_CON_COL_KAIRI_60           = 117 '乖離時間_60
Const P_CON_COL_TYAKUTI_60         = 118 '着地予測時間_60
Const P_CON_CO_JIKAN_HYOJI         = 119 '時間表示方法

Const P_CON_TIME_COUNT	    = 23		 '画面表示時間

'時間表示方法
Const P_CON_JIKAN_HYOUKI_10	       = 1	 '1：10進法
Const P_CON_JIKAN_HYOUKI_60	       = 2	 '2：60進法

'勤怠使用区分
Const P_CON_KINTAI_USE_KUBUN_BOTH        = "0"   '勤怠2018以前と勤怠2018移行済みが混在する場合(FCｼﾞｰ, FCｻﾞｰ, SVR)
Const P_CON_KINTAI_USE_KUBUN_BEFORE_2018 = "1"   '勤怠2018以前
Const P_CON_KINTAI_USE_KUBUN_AFTER_2018  = "2"   '勤怠2018移行済み
%>

<%

	'----------------------------------------------
	'　ﾒｲﾝ処理
	'----------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    Set apPageMoveUtil = New PageMoveUtil

	Call asMain

    Set apPageMoveUtil = Nothing
    Set apRequestDataMap = Nothing

	'----------------------------------------------
	'　DB接続解除
	'----------------------------------------------
	Call cfCloseDatabase()

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*            : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*  　　　　　: Rev 15.1.16 勤怠シフト改修５次 by 内田
'*            : Rev15.9.1 自動チェックツールの判定箇所を修正 by 力久
'*            : Rev 16.4.1  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
	'----------------------------------------------
	'　セッションチェック
	'----------------------------------------------
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
	
	'----------------------------------------------
	'　画面情報　取得
	'----------------------------------------------
	apintDispMode      = Request("dispMode")		'表示モード【1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ】
	apintWkCreate      = Request("wkCreateFlg")		'Wk作成ﾌﾗｸﾞ【0:作成しない 1:作成する】
	apstrSelectSysDate = Request("wkCreateDate")	'Wk作成日付
	
	'----------------------------------------------
	'　セッション/システム値を取得、変数初期化
	'----------------------------------------------
	aplngKigyoCd      = CLng(Trim(CStr(Session("Wk_ComCd"))))
	apstrLogonId      = Session("LOGONID")
	apstrSessionID    = Session.SessionID
	apstrSysDate      = cfSetDatetime()
    agstrServerName   = cfGetServerName()
	aplngTenpoCd      = CLng(Trim(CStr(Session("wk_BrcCD"))))

	'----------------------------------------------
	'　前画面からの引継値を取得
	'----------------------------------------------	
	apintReqJoken          = Request("taisyoKikan")						'検索条件(日付/月度指定・期間指定)
	apintKbn               = Request("tenpoKbn")						'店舗区分
	apstrKiten             = Request("kitenbi")							'基点日
	apintFcKbn             = Right(Trim(CStr(SESSION("PROCID"))), 1)	'処理IDの末尾(0:通常機能 1:FCｼﾞｰ機能 2:FCｻﾞｰ機能 3SVR機能)
	apstrPgID              = Trim(CStr(SESSION("PROCID")))				'処理ID
	apstrReqSelKigyoCd     = CStr(Request("selKigyoList"))				'選択企業CD
	apstrReqSelTenpoCd     = CStr(Request("selTenpoList"))				'選択店舗CD
	apstrReqSelBusyoCd     = CStr(Request("selBusyoList"))				'選択部署CD
	apintAddJyoken         = Request("addJyokenTenpo")					'検索条件追加(店舗CD)【0:追加しない/1:追加する】
	apstrSelectTenpoCd     = Request("searchTenpoCd")					'検索対象店舗CD(明細HTML表示時のみ)
	apstrSelectTaisyobi    = Request("searchTaisyobi")					'検索対象対象日(明細HTML表示時のみ)
	apstrTaisyoEmployee    = Request("searchTaisyoEmployee")			'検索対象従業員(明細HTML表示時のみ)
	apstrReqFromDate       = Request("selFromDate")						'選択年月日(From)
	apstrReqToDate         = Request("selToDate")						'選択年月日(To)
	apstrReqGetudoDate     = Request("selGetudoDate")					'選択年月日(月度)
	apstrReqEmployee       = Request("employee")						'選択従業員区分
	apstrReqOoEndisp       = Request("ouEndisp")						'選択応援元表示区分
	apstrReqBudRet         = Request("budRet")							'選択予実検索
	apstrReqSaiOn          = Request("saiOn")							'選択予実検索(差異対象)・出勤
	apstrReqSaiOut         = Request("saiOut")							'選択予実検索(差異対象)・退勤
	apstrReqWorkTimeDIff   = Request("workTimeDIff")                    '選択予実検索(分指定)
	apintReqHyojiJoken      = CLng(Request("hyojiJoken"))				'表示条件(日別・従業員別)
	apintReqChakuchi        = CLng(Request("chakuchi"))					'労働時間着地予測を表示する
	apintReqKairiTime       = CLng(Request("kairiTime"))				'予実の乖離時間を表示する
	apintReqJitudoTimeChoka = CLng(Request("jitudoTimeChoka"))			'実働時間超過データ
	apintReqJitudoTimeHusoku= CLng(Request("jitudoTimeHusoku"))			'実働時間不足データ
	apintReqKairiTime       = CLng(Request("kairiTime"))				'予実の乖離時間を表示する
	aplngReqEmployeeCD      = CStr(Request("txtEmployeeCD"))			'検索条件部従業員CD
	aplnglinkEmployeeCD     = CStr(Request("linkEmployeeCD"))			'リンク押下時従業員CD
	apintKensakuFlg         = CLng(Request("KensakuFlg"))				'検索ボタン押下判断
	apWeekShihutoInputSeniFlg = CLng(Request("ShihutoLinkFlg"))			'期間シフト入力リンク表示制御
	apShihutoInputSeniFlg     = CLng(Request("ShihutoLinkFlg"))			'シフト入力リンク表示制御
	apintReturnbtnFlg   	  = CLng(Request("ReturnbtnFlg"))			'戻るボタン表示判断
    
    apstrKensakuFromDate    = Request("KensakuDateFrom")                '検索条件の年月日(From)
    apstrKensakuToDate      = Request("KensakuDateTo")                  '検索条件の年月日(To)
	apYjtTenpoList          = Request("YjtTenpoList")                   '検索条件の店舗Index
	
	'入力されていない場合、1として計算する
	If (apstrReqWorkTimeDIff = "") Then
		apstrReqWorkTimeDIff = "1"
	End If

	If (apstrReqSelTenpoCd = "0") Or apintKbn <> 1 Then
	'店舗選択なしまたは店舗ログインの場合は基点日は条件に入れない（閉店店舗も表示できるように）
		apstrKiten = ""
	End If
	
	If apShihutoInputSeniFlg = "0" And apShihutoInputSeniFlg = "0" Then
		'ｼﾌﾄ入力遷移可能ﾁｪｯｸ
		apShihutoInputSeniFlg = cfCheckUseFunction_t("tef06" & CLng(Right(Trim(CStr(SESSION("PROCID"))), 1)),True)
	
		'期間ｼﾌﾄ入力遷移可能ﾁｪｯｸ
		apWeekShihutoInputSeniFlg = cfCheckUseFunction_t("tef21" & CLng(Right(Trim(CStr(SESSION("PROCID"))), 1)),True)
	Else
		'ｼﾌﾄ入力遷移可能ﾁｪｯｸ
		apShihutoInputSeniFlg = False

		'期間ｼﾌﾄ入力遷移可能ﾁｪｯｸ
		apWeekShihutoInputSeniFlg = False
	End If
    '----------------------------------------------
	'　データ取得時アクセスログの出力
	'----------------------------------------------
    If CLng(apintWkCreate) = 1 Then
        If CLng(apintDispMode) = 1 Then
            Call csWriteAccessLog("シフト予定実績表")
        Else
            Call csWriteAccessLog("シフト予定実績表（帳票）")
        End If
    End If

	'----------------------------------------------
	'ＤＢ接続
	'----------------------------------------------
	If cfConnectDatabase = False Then Exit Sub
	
	If CStr(apstrSelectSysDate) <> "" Then
		'引継時は引継日付を入れる
		apstrSysDate = apstrSelectSysDate
	End If


	apHeaderDispFlg = False							'明細ヘッダ非表示
	
	'----------------------------------------------
	'画面出力準備
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "ShIft_JIS"


	'操作監視履歴(検索開始)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteLog(False,apstrSysDate)
	End If
	
	'ｼﾌﾄ基本よりﾃﾞｰﾀ取得
	If afGetShiftKihon() = False Then
        Exit Sub
	End If
	
    '[M_勤怠基本].[勤怠使用区分]を取得する
    Dim xstrKigyoCd
	If apintFcKbn = 0 Then
        '本部
        xstrKigyoCd = CStr(aplngKigyoCd)
	Else
        'ジー・ザー
        xstrKigyoCd = apstrReqSelKigyoCd
	End If
    If Not afGetKintaiUseKubun(xstrKigyoCd) Then
        Exit Sub
    End If

	'Wk作成ﾌﾗｸﾞがONの場合のみWk作成処理を実施
	If CLng(apintWkCreate) = 1 Then
        'ワークテーブルのデータ作成
        If afMakeWk_Main() = False Then
            Exit Sub
        End If
	End If


	'----------------------------------------------
	'　結果表示処理(1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ)分岐
	'----------------------------------------------
	If CLng(apintDispMode) = 1 Then
	'明細表示
		If apintReqHyojiJoken = "0" Then
	  '【日別】
			'セレクトボックス用対象日データ取得
			If Not(afGetDateData) Then
				Exit Sub
			End If
		Else
	  '【従業員別】
			'セレクトボックス用従業員データ取得
			If Not(afGetEmployeeData) Then
				Exit Sub
			End If
		End If
		
		'セレクトボックス用店舗データ取得
		If Not(afGetTenpoData) Then
			Exit Sub
		End If

		'明細の検索部表示ﾌﾗｸﾞON
		apHeaderDispFlg = True
	End If	
	
	If apintReqHyojiJoken = "0" Then
	'【日別】
		'注意書き表示判断
		If apstrReqSelBusyoCd <> "0" Or apstrReqEmployee <> "2" Or aplngReqEmployeeCD <> "" Or apstrReqBudRet <> "0" Then
			apintChuiMsgFlg = True
		Else
			apintChuiMsgFlg = False
		End If
	
		'明細取得SQL作成 & 実行
		If Not (afCreateSQL) Then Exit Sub
	Else
	'【従業員別】
		'注意書き表示判断
		If apstrReqBudRet <> "0"  And apintReqChakuchi = "1" Then
			apintChuiMsgFlg = True
		Else
			apintChuiMsgFlg = False
		End If
		
		'明細取得SQL作成 & 実行
		If Not (afCreateSQL_jugyoin) Then Exit Sub
	End If
		
	If CLng(apintDispMode) = 1 Then
	'【1：明細表示】
		'操作監視履歴(検索終了)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(false,apstrSysDate)
		End If
		'VM_店舗別勤怠設定よりﾃﾞｰﾀ取得
		If afGetDispTime() = False Then
		    Exit Sub
		End If
		If apintReqHyojiJoken = "0" Then
		'【日別】
			'明細作成
			Call asMakeMeisaiHTML
		Else
		'【従業員別】
			'明細作成
			Call asMakeMeisaiHTML_jugyoin
		End If
	Else
	'【2：帳票表示】
		If Not(afOpenReportHTML) Then Exit Sub
	End If
    
    '----------------------------------------------
	'　データ取得成功時アクセスログの出力
	'----------------------------------------------
    If CLng(apintWkCreate) = 1 Then
        If CLng(apintDispMode) = 1 Then
            Call csWriteAccessLogSuccess("シフト予定実績表")
        Else
            Call csWriteAccessLogSuccess("シフト予定実績表（帳票）")
        End If
    End If

End Sub


Function afGetShiftKihon()
'************************************************************************
'*  関数名      : Function afGetShiftKihon()
'*  機能概要    : ｼﾌﾄ基本よりﾃﾞｰﾀ取得
'*  引数        : 無し
'*  戻り値      : True:成功 / False:失敗
'*  備考        : 
'*  更新履歴    : Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*              : Rev 13.11.29 出勤時間＆休憩開始時間一致時バグの対応 by 吉村
'************************************************************************
Dim xSql

	afGetShiftKihon = False
	
	'----------------------------------------------
	'　M_ｼﾌﾄ基本より開始時間を取得
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "   開始時間 "
	xSql = xSql & "  FROM M_ｼﾌﾄ基本 "
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
	Call csOutputSqlLogDebug("afGetDispTime(crw.asp)", xSql, apblnConst_DebugMode)
	
	Select Case cfGetSearchData(xSql, apstrShIftStartTime, False)
	Case SQL_DATA_NONE
	'データ無し処理
		Call asEditError(SQL_DATA_NONE)
		Exit Function
	Case SQL_NG
	'Dbエラー時処理
		Call asEditError(SQL_NG)
		Call csOutputLogTxt(Err.Number, "afGetShiftKihon(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		Exit Function
	End Select

	afGetShiftKihon = True

End Function

Function afGetKintaiUseKubun(ByVal vstrKigyoCd)
'************************************************************************
'*  関数名      : Function afGetKintaiUseKubun()
'*  機能概要    : [M_勤怠基本].[勤怠使用区分]を取得する
'*  引数        : ByVal vstrKigyoCd : 企業CD(IN)
'*  戻り値      : True:成功 / False:失敗
'*  備考        : 
'*  更新履歴    : Rev 18.8.7  No.17_088 勤怠大改修PJ_2次（s-682） by 吉村み
'************************************************************************
Dim xSql
Dim xResultCnt
Dim xResultTbl()
Dim xResultCode

	afGetKintaiUseKubun = False

	xSql = ""
	xSql = xSql & " SELECT DISTINCT"
	xSql = xSql & "   勤怠使用区分"
	xSql = xSql & " FROM M_勤怠基本 WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN ("
    xSql = xSql & "   SELECT DISTINCT"
	xSql = xSql & "     企業CD"
	xSql = xSql & "   FROM ("
    xSql = xSql & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrLogonId, 9, apstrKiten, apstrReqSelKigyoCd, apYjtTenpoList)
    xSql = xSql & "   ) 対象店舗"
    xSql = xSql & " ) 対象企業"
    xSql = xSql & " ON 対象企業.企業CD = M_勤怠基本.企業CD"
    If vstrKigyoCd <> "0" Then
	    xSql = xSql & " WHERE M_勤怠基本.企業CD = " & vstrKigyoCd
    End If

    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xResultCnt, xResultTbl, "afGetKintaiUseKubun(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
        If xResultCnt > 1 Then
            apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH
        Else
            apstrKintaiUseKubun = CStr(xResultTbl(0, 0))
        End If
	    Case SQL_DATA_NONE
	    'データ無し処理
		    Call asEditError(SQL_DATA_NONE)
		    Exit Function
	    Case SQL_NG
	    'Dbエラー時処理
		    Call asEditError(SQL_NG)
		    Call csOutputLogTxt(Err.Number, "afGetKintaiUseKubun(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		    Exit Function
    End Select

	afGetKintaiUseKubun = True

End Function
%>

<%
Function afMakeWk_Main()
'************************************************************************
'*  関数名　　: Function afMakeWk_Main()
'*  版数　　　: 001
'*  機能概要　: WKﾃｰﾌﾞﾙ作成ﾒｲﾝ
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*            : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*            : Rev15.9.1 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
	Dim xstrShimeDay			'月度表示(締日)
	Dim xintGatsudoFlg			'月度フラグ
	Dim xFcTenpoFlg				'FCオーナー店舗チェック
	Dim xKigyoCd				'企業CD
	Dim xIdx
	Dim xResult					'リンク押下時検索結果(戻るのみ表示判断用)
	
	afMakeWk_Main = False
	
	If apintKensakuFlg = "1" Then
	' Or apintReqHyojiJoken = "0" 
	'【検索実行ボタン等押下時】【店舗ログイン時】
		'対象店舗の取得
		If Not(afChkTenpo) Then
			Exit Function
		End If
	Else
		If apintFcKbn = 0 Then
			apstrTempTenpoCd = "'" & Right(apstrReqSelTenpoCd,4) & "'"
		Else
			apstrTempTenpoCd ="'" & apstrReqSelTenpoCd & "'"
		End If
	End If
	
	apstrSyainNm = ""
	If aplngReqEmployeeCD <> "" Then
		'社員名を取得
		If Not(afGetDat_SyainName()) Then
			 Exit Function
		End If
	End If
	
	'▼【従業員別】And【月度】
	If apintReqHyojiJoken = "1"  And apintReqJoken = "0" Then
		xFcTenpoFlg = apstrTempTenpoCd
		If apintFcKbn <> 0 Then
			xFcTenpoFlg = MID(apstrTempTenpoCd,10,4)
			apstrKigyoCD_Gatudo = MID(apstrTempTenpoCd,2,8)
		Else
			apstrKigyoCD_Gatudo = CLng(Trim(CStr(Session("wk_ComCD"))))
		End If
		
		If Not afGetFCExistKintaiKihon(xFcTenpoFlg, apstrKigyoCD_Gatudo) Then
			Exit Function
		Else
			If Clng(xFcTenpoFlg) = 0 Then
				apstrKigyoCD_Gatudo = apstrKigyoCD_Gatudo
			Else
				apstrKigyoCD_Gatudo = Clng(xFcTenpoFlg)
			End If
		End If

		'[社員]締日・月度フラグ・月度・月度開始日・月度終了日の取得
		If Not(afGetGatsudoDay(apstrKigyoCD_Gatudo, apstrReqGetudoDate, 0, xstrShimeDay, xintGatsudoFlg, xGetsudoYM_Syain, apstGatudoJ_FromDate, apstGatudoJ_ToDate)) Then
		'	apintErrorCd = SQL_NG
			Exit Function	
		End If
		
		'[パート]締日・月度フラグ・月度・月度開始日・月度終了日の取得
		If Not(afGetGatsudoDay(apstrKigyoCD_Gatudo, apstrReqGetudoDate, 1, xstrShimeDay, xintGatsudoFlg, xGetsudoYM_PA, apstGatudoP_FromDate, apstGatudoP_ToDate)) Then
		'	apintErrorCd = SQL_NG
			Exit Function	
		End If
	End If

	If apintReqHyojiJoken = "0" Then
	'【日別】
		If Not(afGetJyugyoin(xResult)) Then
			If apintKensakuFlg <> "1" And xResult = SQL_DATA_NONE Then %>
				<Form name="frmMeisai">
				<!-- 検索条件部作成 -->
			  <%'
			  	apintReqJoken = "2"
			 	Call asMakeKensakuInfoHTML_NoDate%>
			 	</Form>
		<%	ElseIf xResult = SQL_DATA_NONE Then
			  	asEditError(SQL_DATA_NONE)
			End If		
			Exit Function
		End If

   		'対象データの取得
		If Not(afGetData) Then
			Exit Function
		End If

		'ワーク登録用配列作成/ワーク登録
		If Not(afMakeWorkInsData) Then
			Exit Function
		End If
		
	Else
		'【従業員別】
		If Not(afGetJyugyoin(xResult)) Then
			If xResult = SQL_DATA_NONE Then 
			  	asEditError(SQL_DATA_NONE)
			End If		
			Exit Function
		End If
		
		For xIdx = 0 To Ubound(apstrJyugyoinData,2)
			If xIdx <> 0 Then
				apstrKintaiJugyoinCD = apstrKintaiJugyoinCD & ","
			End If
			apstrKintaiJugyoinCD = apstrKintaiJugyoinCD & apstrJyugyoinData(3,xIdx)
		Next
		
		If Not(afGetJyugyoin_jugyoin) Then
			Exit Function
		End If
	
	'【従業員別】
		'ワーク登録用配列作成/ワーク登録
		If Not(afMakeWorkInsData_jugyoin) Then
			Exit Function
		End If
	End If
	
	If apintReqHyojiJoken = "0" Then
   '【日別】
		'合計フッターの登録
		If Not(afGetTotal) Then
			Exit Function
		End If
	End If
	
	
	afMakeWk_Main = True

End Function
%>

<%
Function afGetDat_SyainName()
'************************************************************************
'*  関数名　　: Function afGetDat_SyainName() 
'*  機能概要　: 社員名の取得
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*            : Rev 21.8.9  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by tamura
'************************************************************************
Dim xSql	'SQL
Dim xResult	'結果

	afGetDat_SyainName = False

	xSql = "SELECT 氏名 FROM M_社員 "
	'本部・店舗ログイン時
	If apintFcKbn = 0 Then
		xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
	Else
		xSql = xSql & "         WHERE RIGHT('00000000' + CONVERT(VARCHAR,企業CD), 8) = ('" & Mid(apstrTempTenpoCd,2,8) & "')"
	End If	
	xSql = xSql & "   AND 表示用社員CD = " & aplngReqEmployeeCD
	Select Case cfGetSearchData(xSql,xResult,False)
		Case SQL_SUCCESS
			apstrSyainNm = xResult
		Case SQL_DATA_NONE
			Call asEditError(6)
			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetDat_SyainName(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asEditError(SQL_NG)
			Exit Function
	End Select
	
	afGetDat_SyainName = True

End Function
%>

<%
Function afMakeWk(ByVal jSysDate_Format, ByVal rSumChakuchiYosoku)
'************************************************************************
'*  関数名　　: Function afMakeWk(jSysDate_Format)
'*  版数　　　: 001
'*  機能概要　: WKﾃｰﾌﾞﾙ作成
'*  引数　　　: jSysDate_Format:日付切替時間
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*            : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*            : Rev 21.8.9  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by tamura
'************************************************************************
Dim xSql
Dim xIdx
Dim xIdx_1
Dim xTemp

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
'On Error Resume Next

	afMakeWk = False

	'帳票用データ抽出 → ワークテーブルへINSERT
	xSql = " INSERT INTO SVE_ｼﾌﾄ予定実績表 "
	xSql = xSql & "      ( "
	xSql = xSql & "        SESSIONID "
	xSql = xSql & "       ,作成日時 "
	xSql = xSql & "       ,ｻｰﾊﾞｰ名 "
	xSql = xSql & "       ,対象日 "
	xSql = xSql & "       ,企業CD "
	xSql = xSql & "       ,企業CDL "
	xSql = xSql & "       ,企業名称L "
	xSql = xSql & "       ,店舗CD "
	xSql = xSql & "       ,店舗名称 "
	xSql = xSql & "       ,所属店舗CD "
	xSql = xSql & "       ,所属店舗名称 "
	xSql = xSql & "       ,企業名称R "
	xSql = xSql & "       ,部署CD "
	xSql = xSql & "       ,部署名称 "
	xSql = xSql & "       ,所属部署CD "
	xSql = xSql & "       ,所属部署名称 "
	xSql = xSql & "       ,社員CD "
	xSql = xSql & "       ,社員名称 "
	If apintReqHyojiJoken = "1" Then
  '【従業員別】
	  xSql = xSql & "     ,対象期間 "
	End If
	xSql = xSql & "       ,年月日 "
	If apintReqHyojiJoken = "1" Then
  '【従業員別】
	  xSql = xSql & "     ,曜日 "
	  xSql = xSql & "     ,祝祭日ﾌﾗｸﾞ "
	End If
	xSql = xSql & "       ,社員区分 "
	xSql = xSql & "       ,ｼﾌﾄ勤務区分 "
	xSql = xSql & "       ,勤務区分 "
	xSql = xSql & "       ,ｼﾌﾄ勤務区分名称 "
	xSql = xSql & "       ,勤務区分名称 "
	
	For xIdx_1 = 1 To 9
		xSql = xSql & "   ,ｼﾌﾄ出勤時間" & xIdx_1
		xSql = xSql & "   ,ｼﾌﾄ退勤時間" & xIdx_1
		xSql = xSql & "   ,実績出勤時間" & xIdx_1
		xSql = xSql & "   ,実績退勤時間" & xIdx_1
	Next

	xSql = xSql & "       ,ｼﾌﾄ表示不可ﾌﾗｸﾞ"
	xSql = xSql & "       ,実績表示不可ﾌﾗｸﾞ"
	xSql = xSql & "       ,応援表示ﾌﾗｸﾞ"
	xSql = xSql & "       ,ｼﾌﾄ時間"
	xSql = xSql & "       ,実績時間"
	xSql = xSql & "       ,乖離時間"
	xSql = xSql & "       ,着地予測時間ﾌﾗｸﾞ"
	xSql = xSql & "       ,着地予測時間"
	xSql = xSql & "       ,開始時間"

	For xIdx_1 = 0 To 23
		xSql = xSql & "   ,来客人数_時間別" & xIdx_1
		xSql = xSql & "   ,売上実績_時間別" & xIdx_1
	Next
	xSql = xSql & "       ,表示用社員CD"
	xSql = xSql & "      ) "
	xSql = xSql & "      VALUES "
	xSql = xSql & "      ( "

	xSql = xSql & "        '" & apstrInsData(0,0) & "'"
	xSql = xSql & "       ,'" & apstrInsData(1,0) & "'"
    xSql = xSql & "       ,'" & agstrServerName & "'"
	xSql = xSql & "       ,'" & apstrInsData(2,0) & "'"
	xSql = xSql & "       ," & apstrInsData(3,0) & ""
	xSql = xSql & "       ," & apstrInsData(4,0) & ""
	xSql = xSql & "       ,'" & apstrInsData(5,0) & "'"
	xSql = xSql & "       ," & cfNullToZero(apstrInsData(6,0)) & ""
	xSql = xSql & "       ,'" & apstrInsData(7,0) & "'"
	xSql = xSql & "       ," & apstrInsData(8,0) & ""
	xSql = xSql & "       ,'" & apstrInsData(9,0) & "'"
	xSql = xSql & "       ,'" & apstrInsData(10,0) & "'"
	xSql = xSql & "       ," & apstrInsData(11,0) & ""
	xSql = xSql & "       ,'" & apstrInsData(12,0) & "'"

	'応援元表示区分が「非表示」の場合、NULLを登録する
	'※検索実行時(日別)、応援ﾃﾞｰﾀ判断にしようするため、所属部署も常に登録する。
	'If apstrReqOoEndisp = "1" Then
	'	xSql = xSql & "       ,0"
	'	xSql = xSql & "       ,NULL"
	'Else
		xSql = xSql & "       ," & apstrInsData(13,0) & ""
		xSql = xSql & "       ,'" & apstrInsData(14,0) & "'"
	'End If
	xSql = xSql & "       ," & apstrInsData(15,0) & ""
	xSql = xSql & "       ,'" & apstrInsData(16,0) & "'"
	If apintReqHyojiJoken = "1" Then
  '【従業員別】
  	  xSql = xSql & "     ,'" & apstrInsData(114,0) & "'"
    End If
	xSql = xSql & "       ,'" & apstrInsData(17,0) & "'"
	If apintReqHyojiJoken = "1" Then
  '【従業員別】
	  xSql = xSql & "     ,'" & apstrInsData(112,0) & "'"
	  xSql = xSql & "     ," & apstrInsData(113,0) & ""
    End If
	xSql = xSql & "       ," & apstrInsData(18,0) & ""
	xSql = xSql & "       ," & cfNullToDefault(apstrInsData(19,0) ,2) & ""
	xSql = xSql & "       ," & cfNullToDefault(apstrInsData(20,0) ,2) & ""

	'ﾃﾞｰﾀが存在しない場合、「公休」	
	If cfNullToDefault(apstrInsData(19,0) ,2) = "2" Then
		xSql = xSql & "       ,'公休'"
	Else
		xSql = xSql & "       ,'" & apstrInsData(21,0) & "'"
	End If
	If cfNullToDefault(apstrInsData(20,0) ,2) = "2" Then
		xSql = xSql & "       ,'公休'"
	Else
		xSql = xSql & "       ,'" & apstrInsData(22,0) & "'"
	End If

	'ｼﾌﾄ出勤/退勤時間・実績出勤/退勤時間
	For xIdx_1 = 23 To 58
		xSql = xSql & "       ,'" & apstrInsData(xIdx_1,0) & "'"
	Next

	xSql = xSql & "       ," & cfNullToZero(apstrInsData(59,0)) & ""
	xSql = xSql & "       ," & cfNullToZero(apstrInsData(60,0)) & ""
	xSql = xSql & "       ," & cfNullToZero(apstrInsData(115,0)) & ""
	xSql = xSql & "       ," & cfNullToZero(apstrInsData(61,0)) & ""
	xSql = xSql & "       ," & cfNullToZero(apstrInsData(62,0)) & ""
	'【乖離時間判断】
	If  apstrInsData(17,0) < jSysDate_Format Then
	'過去日
	  xSql = xSql & "       ," & cfNullToZero(apstrInsData(62,0)) - cfNullToZero(apstrInsData(61,0)) & ""
	  xSql = xSql & "       , 0"     '着地予測時間ﾌﾗｸﾞ
	  xSql = xSql & "       ," & rSumChakuchiYosoku & ""     '着地予測時間
	ElseIf apstrInsData(17,0) = jSysDate_Format Then
	'当日
	 If cfNullToZero(apstrInsData(62,0)) <> 0 Then
		xSql = xSql & "       ," & cfNullToZero(apstrInsData(62,0)) - cfNullToZero(apstrInsData(61,0)) & ""
		xSql = xSql & "       , 0"     '着地予測時間ﾌﾗｸﾞ
		xSql = xSql & "       ," & rSumChakuchiYosoku & ""     '着地予測時間
	  Else
		xSql = xSql & "       , 0 "	
		xSql = xSql & "       , 1"     '着地予測時間ﾌﾗｸﾞ
		xSql = xSql & "       ," & rSumChakuchiYosoku & ""     '着地予測時間
	  End If
	ElseIf apstrInsData(17,0) > jSysDate_Format Then
	'未来日
	  xSql = xSql & "       , 0 "
	  xSql = xSql & "       , 1 "     '着地予測時間ﾌﾗｸﾞ
	  xSql = xSql & "       ," & rSumChakuchiYosoku & ""     '着地予測時間
	End If

	xSql = xSql & "       ," & cfNullToZero(apstrInsData(63,0)) & ""

	'来客人数/売上実績
	For xIdx_1 = 64 To 111
		xSql = xSql & "       ," & cfNullToZero(apstrInsData(xIdx_1,0)) & ""
	Next
	xSql = xSql & "       ,(select 表示用社員CD from M_社員 with(nolock) where 企業CD=" & apstrInsData(4,0) & " and 社員CD=" & apstrInsData(15,0) & ")"

	xSql = xSql & "      ) "
	Call csOutputSqlLogDebug("afMakeWk(crw.asp)", xSql, apblnConst_DebugMode)

	'SQL実行
	If cfExecSql(xSql) = False Then
		Call csOutputLogTxt(Err.Number, "afMakeWk(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		Call asEditError(SQL_NG)
		Exit Function
	End If

	afMakeWk = True

End Function


Function afChkTenpo()
'************************************************************************
'*  関数名      : Function afChkTenpo()
'*  機能概要    : 店舗ﾁｪｯｸ
'*  引数        : 無し
'*  戻り値      : True:成功 / False:失敗
'*  備考        : 
'*  更新履歴    : Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*              : Rev 13.11.29 出勤時間＆休憩開始時間一致時バグの対応 by 吉村
'************************************************************************
	Dim xSql
	Dim xstrResultFlg
	Dim xlngTotalData
	Dim xstrTblData()
	Dim xIdx
	
	afChkTenpo = false

	'全店舗を取得してセットする
	xSql = cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrLogonId, 9, apstrKiten, apstrReqSelKigyoCd, apstrReqSelTenpoCd)
	Call csOutputSqlLogDebug("afChkTenpo(crw.asp)", xSql, apblnConst_DebugMode)
	
	xstrResultFlg = cfMkArraySearchData(xSql,xlngTotalData,xstrTblData,false)
	
	Select Case xstrResultFlg	
	Case SQL_DATA_NONE
		'該当データ無し時
		Call asEditError(SQL_DATA_NONE)
		Exit Function
	Case SQL_NG
		'エラー時
		Call asEditError(SQL_NG)
		Call csOutputLogTxt(Err.Number, "afChkTenpo(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		Exit Function
	Case SQL_SUCCESS
		If (apstrReqSelTenpoCd = "0") Then
			If Not cfGetTenpoCSV(aplngKigyoCd, apstrLogonId, "", apintFcKbn, apstrTempTenpoCd, True, True, "", False) Then
				Call asEditError(SQL_NG)
				Call csOutputLogTxt(Err.Number, "afChkTenpo(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
				Exit Function
			End If
		Else
			For xIdx = 0 To Ubound(xstrTblData,2)
				'本部・店舗ログイン時
				If xIdx <> 0 Then
					apstrTempTenpoCd = apstrTempTenpoCd & ","
				End If
				If apintFcKbn = 0 Then
					apstrTempTenpoCd = apstrTempTenpoCd & "'" & xstrTblData(1, xIdx) & "'"
				Else
					apstrTempTenpoCd = apstrTempTenpoCd & _
							           "'" & Right("00000000" & xstrTblData(0, xIdx), 8) & Right("0000" & xstrTblData(1, xIdx), 4) & "'"
				End If
			Next
		End If
	End select

	afChkTenpo = true

	
End Function
%>


<%
Function afGetJyugyoin(ByRef rResult)
'************************************************************************
'*  関数名　　: Function afGetJyugyoin() 
'*  版数　　　: 001
'*  機能概要　: 従業員情報の取得
'*  引数　　　: 検索結果(SQL_SUCCESS:正常、SQL_DATA_NONE:検索結果なし、SQL_NG:ｴﾗｰ)
'*  戻り値　　: True:正常,False:異常
'*  備考　　　:
'*  更新履歴　: Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*            : Rev 15.9.1 自動チェックツールの判定箇所を修正 by 力久
'*            : Rev 18.8.7 No.17_088 勤怠大改修PJ_2次（s-682） by 吉村み
'*            : Rev 21.8.9  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by tamura
'************************************************************************
Dim xSql
Dim xCnt
Dim xResult
Dim xWhereSql

'帳票表示設定用-sta
Dim xJoinSql
Dim xItemKigyoCD_L
Dim xItemKigyoNM_L
Dim xItemKigyoCD_R
Dim xItemKigyoDisp_R
Dim xItemTenpoNM
'帳票表示設定用-end

	afGetJyugyoin = false

	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Trim(CStr(Session("wk_ComCD"))), Trim(CStr(Session("wk_BrcCD"))), Trim(CStr(Session("wk_ComType"))), "M_店舗", "企業CD", "店舗CD" _
						, xJoinSql, xItemKigyoCD_L, xItemKigyoNM_L, xItemKigyoDisp_R _
						, xItemTenpoNM, false) Then
		'エラー
		Call csOutputLogTxt(Err.Number, "afGetJyugyoin(crw.asp):帳票表示設定取得エラー(" & Err.Description & ")", "Error", Session("PROCID"))
		Call asEditError(SQL_NG)
		Exit Function
	End If

	'SQL作成
	xSql = "SELECT "
	xSql = xSql & "        WK_社員.企業CD"
	xSql = xSql & "       ,WK_社員.店舗CD"
	xSql = xSql & "       ,WK_社員.部署CD"
	xSql = xSql & "       ,WK_社員.社員CD"
	If apintReqHyojiJoken = "0" Then
	xSql = xSql & "       ,WK_社員.年月日"
	xSql = xSql & "       ,M_社員.氏名"
	xSql = xSql & "       ,M_社員.社員区分"
	xSql = xSql & "       ," & xItemTenpoNM
	xSql = xSql & "       ,M_部署.部署名称"
	xSql = xSql & "       ,VM_店舗別勤怠設定.開始時間"
	xSql = xSql & "       ,SUM(WK_社員.ｼﾌﾄﾃﾞｰﾀﾌﾗｸﾞ) "
	xSql = xSql & "       ,SUM(WK_社員.勤怠ﾃﾞｰﾀﾌﾗｸﾞ) "
	xSql = xSql & "       ,SUM(WK_社員.応援ﾃﾞｰﾀﾌﾗｸﾞ) "
	xSql = xSql & "       ,SUM(WK_社員.勤怠ﾃﾞｰﾀ削除ﾌﾗｸﾞ) "

	xSql = xSql & "       ," & xItemKigyoCD_L
	xSql = xSql & "       ," & xItemKigyoNM_L
	xSql = xSql & "       ," & xItemKigyoDisp_R
	End If
	xSql = xSql & "  FROM ( "

	'----------------------------------------------
	'　ｼﾌﾄﾃﾞｰﾀ
	'----------------------------------------------
	xSql = xSql & "        SELECT "
	xSql = xSql & "               E_人員配置F.企業CD "
	xSql = xSql & "              ,E_人員配置F.店舗CD "
	xSql = xSql & "              ,E_人員配置F.部署CD "
	xSql = xSql & "              ,E_人員配置F.社員CD "
	xSql = xSql & "              ,E_人員配置F.年月日 "
	xSql = xSql & "              ,1 AS ｼﾌﾄﾃﾞｰﾀﾌﾗｸﾞ "
	xSql = xSql & "              ,0 AS 勤怠ﾃﾞｰﾀﾌﾗｸﾞ "
	xSql = xSql & "              ,0 AS 応援ﾃﾞｰﾀﾌﾗｸﾞ "
	xSql = xSql & "              ,0 AS 勤怠ﾃﾞｰﾀ削除ﾌﾗｸﾞ "
	xSql = xSql & "          FROM E_人員配置F WITH (NOLOCK)"
	xSql = xSql & "     LEFT JOIN M_社員 WITH (NOLOCK)"
	xSql = xSql & "            ON  E_人員配置F.企業CD   = M_社員.企業CD "
	xSql = xSql & "           AND  E_人員配置F.社員CD   = M_社員.社員CD "
	
	If apintReqHyojiJoken = "1" Then
	'【従業員別】
		'選択店舗で実績のある従業員のみ表示するため以下の処理を行う
		xSql = xSql & " INNER JOIN ( "
		xSql = xSql & "            SELECT "
		xSql = xSql & "                   E_勤怠F.企業CD "
		xSql = xSql & "                  ,E_勤怠F.社員CD "
		xSql = xSql & "                  ,E_勤怠F.年月日 "
		xSql = xSql & "                  ,E_勤怠F.店舗CD "
		xSql = xSql & "              FROM E_勤怠F WITH (NOLOCK)"
		'本部・店舗ログイン時
		If apintFcKbn = 0 Then
			xSql = xSql & "         WHERE E_勤怠F.企業CD = " & aplngKigyoCd
			xSql = xSql & "           AND E_勤怠F.店舗CD IN (" & apstrTempTenpoCd & ")"
		Else
			xSql = xSql & "         WHERE RIGHT('00000000' + CONVERT(VARCHAR,E_勤怠F.企業CD), 8) + RIGHT('0000' + CONVERT(VARCHAR,E_勤怠F.店舗CD), 4) IN (" & apstrTempTenpoCd & ")"
		End If	
		xSql = xSql & "           ) E_勤怠 "
		xSql = xSql & "        ON E_人員配置F.企業CD   = E_勤怠.企業CD "
		xSql = xSql & "       AND E_人員配置F.社員CD   = E_勤怠.社員CD "
		xSql = xSql & "       AND E_人員配置F.年月日   = E_勤怠.年月日 "
	
	End If
	
	'差異があるデータ
	xSql = xSql & afGetDIfferenceSql(apstrReqBudRet,apstrReqSaiOn,apstrReqSaiOut,apstrReqWorkTimeDIff,"E_人員配置F")

	'本部・店舗ログイン時
	If apintFcKbn = 0 Then
		xSql = xSql & "         WHERE E_人員配置F.企業CD = " & aplngKigyoCd
		xSql = xSql & "           AND E_人員配置F.店舗CD IN (" & apstrTempTenpoCd & ")"
	Else
		xSql = xSql & "         WHERE RIGHT('00000000' + CONVERT(VARCHAR,E_人員配置F.企業CD), 8) + RIGHT('0000' + CONVERT(VARCHAR,E_人員配置F.店舗CD), 4) IN (" & apstrTempTenpoCd & ")"
	End If	

	'部署コード
	If apstrReqSelBusyoCd <> "0" Then
		xSql = xSql & " AND RIGHT('00000000' + CONVERT(VARCHAR,E_人員配置F.企業CD), 8) + RIGHT('0000' + CONVERT(VARCHAR,E_人員配置F.部署CD), 4) = '" & apstrReqSelBusyoCd & "' "
	End If

	If apintReqJoken = "0" And apintReqHyojiJoken <> "1" Then
		'日付指定
		xSql = xSql & " AND E_人員配置F.年月日 = '" & apstrReqFromDate & "'"
	ElseIf apintReqJoken = "1" Then
		'期間指定
		xSql = xSql & " AND E_人員配置F.年月日 BETWEEN '" & apstrReqFromDate & "' AND '" & apstrReqToDate & "' "
	Else
		'月度指定
		xSql = xSql & " AND E_人員配置F.年月日 BETWEEN "
		xSql = xSql & "            (CASE WHEN  M_社員.社員区分 = 0 Then '" & apstGatudoJ_FromDate & "' ELSE '" & apstGatudoP_FromDate & "' END)"
		xSql = xSql & "        AND (CASE WHEN  M_社員.社員区分 = 0 Then '" & apstGatudoJ_ToDate & "' ELSE '" & apstGatudoP_ToDate & "' END)"
	End If

	'公休以外のデータ
	xSql = xSql & " AND E_人員配置F.勤務区分 <> 2 "

	xSql = xSql & "        UNION "

	'----------------------------------------------
	'　実績(勤怠)ﾃﾞｰﾀ
	'----------------------------------------------
	xSql = xSql & "        SELECT "
	xSql = xSql & "               TMP_勤怠F.企業CD "
	xSql = xSql & "              ,TMP_勤怠F.店舗CD "
	xSql = xSql & "              ,TMP_勤怠F.部署CD "
	xSql = xSql & "              ,TMP_勤怠F.社員CD "
	xSql = xSql & "              ,TMP_勤怠F.年月日 "
	xSql = xSql & "              ,TMP_勤怠F.ｼﾌﾄﾃﾞｰﾀﾌﾗｸﾞ "
	xSql = xSql & "              ,TMP_勤怠F.勤怠ﾃﾞｰﾀﾌﾗｸﾞ "
	xSql = xSql & "              ,TMP_勤怠F.応援ﾃﾞｰﾀﾌﾗｸﾞ "
	xSql = xSql & "              ,TMP_勤怠F.勤怠ﾃﾞｰﾀ削除ﾌﾗｸﾞ "
	xSql = xSql & "        FROM"
	xSql = xSql & "          ("
    If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BEFORE_2018 Then
        '勤怠2018以前
	    xSql = xSql & "            SELECT"
	    xSql = xSql & "              B_勤怠F.企業CD"
	    xSql = xSql & "              , B_勤怠F.店舗CD"
	    xSql = xSql & "              , B_勤怠F.部署CD"
	    xSql = xSql & "              , B_勤怠F.社員CD"
	    xSql = xSql & "              , B_勤怠F.年月日"
	    xSql = xSql & "              , 0 AS ｼﾌﾄﾃﾞｰﾀﾌﾗｸﾞ"
	    xSql = xSql & "              , 1 AS 勤怠ﾃﾞｰﾀﾌﾗｸﾞ"
	    xSql = xSql & "              , 0 AS 応援ﾃﾞｰﾀﾌﾗｸﾞ"
	    xSql = xSql & "              , (CASE WHEN 応援F.企業CD IS NULL THEN 0 ELSE 1 END) AS 勤怠ﾃﾞｰﾀ削除ﾌﾗｸﾞ"
	    xSql = xSql & "              , B_勤怠F.勤務区分"
	    xSql = xSql & "              , B_勤怠F.実労働時間"
	    xSql = xSql & "              , 応援F.実労働時間 AS 実労働時間_応援F"
	    xSql = xSql & "            FROM"
	    xSql = xSql & "              B_勤怠F WITH (NOLOCK)"
	    xSql = xSql & "              LEFT JOIN ("
	    xSql = xSql & "                SELECT"
	    xSql = xSql & "                  企業CD"
	    xSql = xSql & "                  , 社員CD"
	    xSql = xSql & "                  , 年月日"
	    xSql = xSql & "                  , SUM(B_応援F.実労働時間) AS 実労働時間" 
	    xSql = xSql & "                FROM"
	    xSql = xSql & "                  B_応援F WITH (NOLOCK)"
	    xSql = xSql & "                GROUP BY"
	    xSql = xSql & "                  企業CD"
	    xSql = xSql & "                  , 社員CD"
	    xSql = xSql & "                  , 年月日"
	    xSql = xSql & "              ) 応援F"
	    xSql = xSql & "                ON B_勤怠F.企業CD = 応援F.企業CD"
	    xSql = xSql & "                AND B_勤怠F.社員CD = 応援F.社員CD" 
	    xSql = xSql & "                AND B_勤怠F.年月日 = 応援F.年月日" 
	    xSql = xSql & "              INNER JOIN M_勤怠基本 WITH (NOLOCK)"
	    xSql = xSql & "                ON M_勤怠基本.企業CD = B_勤怠F.企業CD"
	    xSql = xSql & "                AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_BEFORE_2018
    End If
    If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Then
	    xSql = xSql & "            UNION"
    End If
    If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then
        '勤怠2018移行済み
	    xSql = xSql & "            SELECT"
	    xSql = xSql & "              B_勤怠実績F.企業CD"
	    xSql = xSql & "              , B_勤怠実績F.店舗CD"
	    xSql = xSql & "              , B_勤怠実績F.部署CD"
	    xSql = xSql & "              , B_勤怠実績F.社員CD"
	    xSql = xSql & "              , B_勤怠実績F.年月日"
	    xSql = xSql & "              , 0 AS ｼﾌﾄﾃﾞｰﾀﾌﾗｸﾞ"
	    xSql = xSql & "              , 1 AS 勤怠ﾃﾞｰﾀﾌﾗｸﾞ"
	    xSql = xSql & "              , 0 AS 応援ﾃﾞｰﾀﾌﾗｸﾞ"
	    xSql = xSql & "              , (CASE WHEN 応援F.企業CD IS NULL THEN 0 ELSE 1 END) AS 勤怠ﾃﾞｰﾀ削除ﾌﾗｸﾞ"
	    xSql = xSql & "              , B_勤怠実績F.勤務区分"
	    xSql = xSql & "              , B_勤怠実績F.実労働時間"
	    xSql = xSql & "              , 応援F.実労働時間 AS 実労働時間_応援F"
	    xSql = xSql & "            FROM"
	    xSql = xSql & "              B_勤怠実績F WITH (NOLOCK)"
	    xSql = xSql & "              LEFT JOIN ("
	    xSql = xSql & "                SELECT"
	    xSql = xSql & "                  企業CD"
	    xSql = xSql & "                  , 社員CD"
	    xSql = xSql & "                  , 年月日"
	    xSql = xSql & "                  , SUM(B_応援実績F.実労働時間) AS 実労働時間"
	    xSql = xSql & "                FROM"
	    xSql = xSql & "                  B_応援実績F WITH (NOLOCK)"
	    xSql = xSql & "                GROUP BY"
	    xSql = xSql & "                  企業CD"
	    xSql = xSql & "                  , 社員CD"
	    xSql = xSql & "                  , 年月日"
	    xSql = xSql & "              ) 応援F" 
	    xSql = xSql & "                ON B_勤怠実績F.企業CD = 応援F.企業CD" 
	    xSql = xSql & "                AND B_勤怠実績F.社員CD = 応援F.社員CD"
	    xSql = xSql & "                AND B_勤怠実績F.年月日 = 応援F.年月日" 
	    xSql = xSql & "              INNER JOIN M_勤怠基本 WITH (NOLOCK)"
	    xSql = xSql & "                ON M_勤怠基本.企業CD = B_勤怠実績F.企業CD"
	    xSql = xSql & "                AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_AFTER_2018
    End If
	xSql = xSql & "          ) AS TMP_勤怠F"
	xSql = xSql & "     LEFT JOIN VM_勤怠基本勤務区分設定 WITH (NOLOCK)"
	xSql = xSql & "            ON TMP_勤怠F.企業CD   = VM_勤怠基本勤務区分設定.企業CD "
	xSql = xSql & "           AND TMP_勤怠F.店舗CD   = VM_勤怠基本勤務区分設定.店舗CD "
	xSql = xSql & "           AND TMP_勤怠F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
	xSql = xSql & "     LEFT JOIN M_社員 WITH (NOLOCK)"
	xSql = xSql & "            ON TMP_勤怠F.企業CD   = M_社員.企業CD "
	xSql = xSql & "           AND TMP_勤怠F.社員CD   = M_社員.社員CD "

	'差異があるデータ
	xSql = xSql & afGetDIfferenceSql(apstrReqBudRet,apstrReqSaiOn,apstrReqSaiOut,apstrReqWorkTimeDIff,"TMP_勤怠F")
	
	'本部・店舗ログイン時
	If apintFcKbn = 0 Then
		xSql = xSql & "         WHERE TMP_勤怠F.企業CD = " & aplngKigyoCd
		xSql = xSql & "           AND TMP_勤怠F.店舗CD IN (" & apstrTempTenpoCd & ")"
	Else
		xSql = xSql & "         WHERE RIGHT('00000000' + CONVERT(VARCHAR,TMP_勤怠F.企業CD), 8) + RIGHT('0000' + CONVERT(VARCHAR,TMP_勤怠F.店舗CD), 4) IN (" & apstrTempTenpoCd & ")"
	End If	

	'部署コード
	If apstrReqSelBusyoCd <> "0" Then
		xSql = xSql & " AND RIGHT('00000000' + CONVERT(VARCHAR,TMP_勤怠F.企業CD), 8) + RIGHT('0000' + CONVERT(VARCHAR,TMP_勤怠F.部署CD), 4) = '" & apstrReqSelBusyoCd & "' "
	End If

	If apintReqJoken = "0" And apintReqHyojiJoken <> "1" Then
		'日付指定
		xSql = xSql & " AND TMP_勤怠F.年月日 = '" & apstrReqFromDate & "'"
	ElseIf apintReqJoken = "1" Then
		'期間指定
		xSql = xSql & " AND TMP_勤怠F.年月日 BETWEEN '" & apstrReqFromDate & "' AND '" & apstrReqToDate & "' "
	Else
		'月度指定
		xSql = xSql & " AND TMP_勤怠F.年月日 BETWEEN "
		xSql = xSql & "            (CASE WHEN  M_社員.社員区分 = 0 Then '" & apstGatudoJ_FromDate & "' ELSE '" & apstGatudoP_FromDate & "' END)"
		xSql = xSql & "        AND (CASE WHEN  M_社員.社員区分 = 0 Then '" & apstGatudoJ_ToDate & "' ELSE '" & apstGatudoP_ToDate & "' END)"
	End If

	xSql = xSql & "         AND NOT ( TMP_勤怠F.勤務区分 = 2 "
	If apintReqHyojiJoken = "0" Then
	'【日別】
		xSql = xSql & "                     OR (    TMP_勤怠F.実労働時間 <> 0 "
		xSql = xSql & "                         AND TMP_勤怠F.実労働時間 = ISNULL(TMP_勤怠F.実労働時間_応援F,0) "
		xSql = xSql & "                        ) "
	End If
	xSql = xSql & "                     OR (    TMP_勤怠F.実労働時間 = 0 "
	xSql = xSql & "                         AND VM_勤怠基本勤務区分設定.種別 = 0 "
	xSql = xSql & "                        ) "
	xSql = xSql & "                   ) "
	
	If apintReqHyojiJoken = "0" Then
	'【日別】
	'*従業員別の場合、応援先に実績ありでも応援先では従業員情報を表示させないため、
	' 日別のときのみ以下の処理を行う
		xSql = xSql & "        UNION "
		'----------------------------------------------
		'　実績(応援)ﾃﾞｰﾀ
		'----------------------------------------------
		xSql = xSql & "        SELECT "
		xSql = xSql & "               TMP_応援F.企業CD "
		xSql = xSql & "              ,TMP_応援F.店舗CD "
		xSql = xSql & "              ,TMP_応援F.部署CD "
		xSql = xSql & "              ,TMP_応援F.社員CD "
		xSql = xSql & "              ,TMP_応援F.年月日 "
		xSql = xSql & "              ,TMP_応援F.ｼﾌﾄﾃﾞｰﾀﾌﾗｸﾞ "
		xSql = xSql & "              ,TMP_応援F.勤怠ﾃﾞｰﾀﾌﾗｸﾞ "
		xSql = xSql & "              ,TMP_応援F.応援ﾃﾞｰﾀﾌﾗｸﾞ "
		xSql = xSql & "              ,TMP_応援F.勤怠ﾃﾞｰﾀ削除ﾌﾗｸﾞ "
		xSql = xSql & "        FROM"
		xSql = xSql & "          ( "
        If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BEFORE_2018 Then
            '勤怠2018以前
		    xSql = xSql & "            SELECT"
		    xSql = xSql & "              B_応援F.企業CD"
		    xSql = xSql & "              , B_応援F.店舗CD"
		    xSql = xSql & "              , B_応援F.部署CD"
		    xSql = xSql & "              , B_応援F.社員CD"
		    xSql = xSql & "              , B_応援F.年月日"
		    xSql = xSql & "              , 0 AS ｼﾌﾄﾃﾞｰﾀﾌﾗｸﾞ"
		    xSql = xSql & "              , 0 AS 勤怠ﾃﾞｰﾀﾌﾗｸﾞ"
		    xSql = xSql & "              , 1 AS 応援ﾃﾞｰﾀﾌﾗｸﾞ"
		    xSql = xSql & "              , 0 AS 勤怠ﾃﾞｰﾀ削除ﾌﾗｸﾞ"
		    xSql = xSql & "              , B_応援F.実労働時間 "
		    xSql = xSql & "            FROM"
		    xSql = xSql & "              B_応援F WITH (NOLOCK)"
		    xSql = xSql & "              LEFT JOIN B_勤怠F WITH (NOLOCK)"
		    xSql = xSql & "                ON B_応援F.企業CD = B_勤怠F.企業CD "
		    xSql = xSql & "                AND B_応援F.社員CD = B_勤怠F.社員CD "
		    xSql = xSql & "                AND B_応援F.年月日 = B_勤怠F.年月日 "
		    xSql = xSql & "              INNER JOIN M_勤怠基本 WITH (NOLOCK) "
		    xSql = xSql & "                ON M_勤怠基本.企業CD = B_応援F.企業CD "
		    xSql = xSql & "                AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_BEFORE_2018
        End If
        If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Then
            xSql = xSql & "            UNION "
        End If
        If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then
            '勤怠2018移行済み
		    xSql = xSql & "            SELECT"
		    xSql = xSql & "              B_応援実績F.企業CD"
		    xSql = xSql & "              , B_応援実績F.店舗CD"
		    xSql = xSql & "              , B_応援実績F.部署CD"
		    xSql = xSql & "              , B_応援実績F.社員CD"
		    xSql = xSql & "              , B_応援実績F.年月日"
		    xSql = xSql & "              , 0 AS ｼﾌﾄﾃﾞｰﾀﾌﾗｸﾞ"
		    xSql = xSql & "              , 0 AS 勤怠ﾃﾞｰﾀﾌﾗｸﾞ"
		    xSql = xSql & "              , 1 AS 応援ﾃﾞｰﾀﾌﾗｸﾞ"
		    xSql = xSql & "              , 0 AS 勤怠ﾃﾞｰﾀ削除ﾌﾗｸﾞ"
		    xSql = xSql & "              , B_応援実績F.実労働時間 "
		    xSql = xSql & "            FROM"
		    xSql = xSql & "              B_応援実績F WITH (NOLOCK)"
		    xSql = xSql & "              LEFT JOIN B_勤怠実績F WITH (NOLOCK)"
		    xSql = xSql & "                ON B_応援実績F.企業CD = B_勤怠実績F.企業CD "
		    xSql = xSql & "                AND B_応援実績F.社員CD = B_勤怠実績F.社員CD "
		    xSql = xSql & "                AND B_応援実績F.年月日 = B_勤怠実績F.年月日 "
		    xSql = xSql & "              INNER JOIN M_勤怠基本 WITH (NOLOCK) "
		    xSql = xSql & "                ON M_勤怠基本.企業CD = B_応援実績F.企業CD" 
		    xSql = xSql & "                AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_AFTER_2018
        End If
		xSql = xSql & "          ) AS TMP_応援F "
		xSql = xSql & "     LEFT JOIN M_社員 WITH (NOLOCK)"
		xSql = xSql & "            ON TMP_応援F.企業CD   = M_社員.企業CD "
		xSql = xSql & "           AND TMP_応援F.社員CD   = M_社員.社員CD "
		
		'差異があるデータ
		xSql = xSql & afGetDIfferenceSql(apstrReqBudRet,apstrReqSaiOn,apstrReqSaiOut,apstrReqWorkTimeDIff,"TMP_応援F")
		
		'「選択なし」の場合、店舗は条件に加えない
		'店舗選択ありの場合
		'本部・店舗ログイン時
		If apintFcKbn = 0 Then
			If apstrTempTenpoCd <> "0" Then
				xSql = xSql & "         WHERE TMP_応援F.企業CD = " & aplngKigyoCd
				xSql = xSql & "           AND TMP_応援F.店舗CD IN (" & apstrTempTenpoCd & ")"
			End If
		Else
			xSql = xSql & "             WHERE RIGHT('00000000' + CONVERT(VARCHAR,TMP_応援F.企業CD), 8) + RIGHT('0000' + CONVERT(VARCHAR,TMP_応援F.店舗CD), 4) IN (" & apstrTempTenpoCd & ")"
		End If

		'部署コード
		If apstrReqSelBusyoCd <> "0" Then
			xSql = xSql & " AND RIGHT('00000000' + CONVERT(VARCHAR,TMP_応援F.企業CD), 8) + RIGHT('0000' + CONVERT(VARCHAR,TMP_応援F.部署CD), 4) = '" & apstrReqSelBusyoCd & "' "
		End If

		If apintReqJoken = "0" And apintReqHyojiJoken <> "1" Then
			'日付指定
			xSql = xSql & " AND TMP_応援F.年月日 = '" & apstrReqFromDate & "'"	
		ElseIf apintReqJoken = "1" Then
			'期間指定
			xSql = xSql & " AND TMP_応援F.年月日 BETWEEN '" & apstrReqFromDate & "' AND '" & apstrReqToDate & "' "
		Else
			'月度指定
			xSql = xSql & " AND TMP_応援F.年月日 BETWEEN "
			xSql = xSql & "            (CASE WHEN  M_社員.社員区分 = 0 Then '" & apstGatudoJ_FromDate & "' ELSE '" & apstGatudoP_FromDate & "' END)"
			xSql = xSql & "        AND (CASE WHEN  M_社員.社員区分 = 0 Then '" & apstGatudoJ_ToDate & "' ELSE '" & apstGatudoP_ToDate & "' END)"
		End If
		
		xSql = xSql & " AND TMP_応援F.実労働時間 <> 0 "
	End If
	xSql = xSql & "        ) WK_社員 "
	xSql = xSql & " LEFT JOIN M_社員 WITH (NOLOCK) "
	xSql = xSql & "        ON M_社員.企業CD = WK_社員.企業CD "
	xSql = xSql & "       AND M_社員.社員CD = WK_社員.社員CD "
	xSql = xSql & " LEFT JOIN M_店舗 WITH (NOLOCK) "
	xSql = xSql & "        ON M_店舗.企業CD = WK_社員.企業CD "
	xSql = xSql & "       AND M_店舗.店舗CD = WK_社員.店舗CD "
	xSql = xSql & " LEFT JOIN M_部署 WITH (NOLOCK) "
	xSql = xSql & "        ON M_部署.企業CD = WK_社員.企業CD "
	xSql = xSql & "       AND M_部署.部署CD = WK_社員.部署CD "
	xSql = xSql & " LEFT JOIN VM_店舗別勤怠設定 WITH (NOLOCK)  "
	xSql = xSql & "        ON VM_店舗別勤怠設定.企業CD = WK_社員.企業CD "
	xSql = xSql & "       AND VM_店舗別勤怠設定.店舗CD = WK_社員.店舗CD "
	xSql = xSql & xJoinSql

	'条件
	xWhereSql = ""
	If apstrReqEmployee <> "2" Then
		xWhereSql = " WHERE "
		If apstrReqEmployee = "0" Then
			'社員
			xWhereSql = xWhereSql & " M_社員.社員区分 = 0 "
		Else
			'PA	
			xWhereSql = xWhereSql & " M_社員.社員区分 <> 0 "
		End If
	End If

	'ｼﾞｰ・ｻﾞｰログイン時
	If apintFcKbn <> 0 Then
		'企業選択時
		If apstrReqSelKigyoCd <> "0" Then
			If xWhereSql = "" Then
				xWhereSql = " WHERE "
			Else
				xWhereSql = xWhereSql & " AND "
			End If
			xWhereSql = xWhereSql & " WK_社員.企業CD = " & apstrReqSelKigyoCd & " "
		End If
	End If
	
	'従業員CD指定時
	If aplngReqEmployeeCD <> "" Then
		If xWhereSql = "" Then
			xWhereSql = " WHERE "
		Else
			xWhereSql = xWhereSql & " AND "
		End If
		xWhereSql = xWhereSql & " M_社員.表示用社員CD = " & aplngReqEmployeeCD & " "
	ElseIf aplnglinkEmployeeCD <> "" Then
		If xWhereSql = "" Then
			xWhereSql = " WHERE "
		Else
			xWhereSql = xWhereSql & " AND "
		End If
		xWhereSql = xWhereSql & " M_社員.表示用社員CD = " & aplnglinkEmployeeCD & " "
	End If

	xSql = xSql & xWhereSql

	xSql = xSql & " GROUP BY "
	xSql = xSql & "        WK_社員.企業CD"
	xSql = xSql & "       ,WK_社員.店舗CD"
	xSql = xSql & "       ,WK_社員.部署CD"
	xSql = xSql & "       ,WK_社員.社員CD"
	If apintReqHyojiJoken = "0" Then
	xSql = xSql & "       ,WK_社員.年月日"
	xSql = xSql & "       ,M_社員.氏名"
	xSql = xSql & "       ,M_社員.社員区分"
	xSql = xSql & "       ,M_店舗.店舗名称"
	xSql = xSql & "       ,M_部署.部署名称"
	xSql = xSql & "       ,VM_店舗別勤怠設定.開始時間"
	xSql = xSql & "       " & cfIIf(xItemTenpoNM = "NULL" ,"", "," & xItemTenpoNM)
	xSql = xSql & "       " & cfIIf(xItemKigyoCD_L = "NULL" ,"", "," & xItemKigyoCD_L)
	xSql = xSql & "       " & cfIIf(xItemKigyoNM_L = "NULL" ,"", "," & xItemKigyoNM_L)
	xSql = xSql & "       " & cfIIf(xItemKigyoDisp_R = "NULL" ,"", "," & xItemKigyoDisp_R)
	End If
	Call csOutputSqlLogDebug("afGetJyugyoin(crw.asp)", xSql, apblnConst_DebugMode)

	'SQL実行
	xResult = cfMkArraySearchData(xSql,xCnt,apstrJyugyoinData,False)
	Select Case xResult
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetJyugyoin(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			asEditError(SQL_NG)
			rResult = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
		'	asEditError(SQL_DATA_NONE)
			rResult = SQL_DATA_NONE
			Exit Function
		Case Else
			rResult = SQL_SUCCESS
	End Select

	afGetJyugyoin = true

End Function
%>

<%
Function afGetData()
'************************************************************************
'*  関数名　　: Function afGetData() 
'*  版数　　　: 001
'*  機能概要　: シフト・勤怠データの取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常,False:異常
'*  備考　　　:
'*  更新履歴　: Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*            : Rev 15.9.1 自動チェックツールの判定箇所を修正 by 力久
'*            : Rev 18.8.7 No.17_088 勤怠大改修PJ_2次（s-682） by 吉村み
'************************************************************************
Dim xSql
Dim xCnt
Dim xResult
Dim xIdx
Dim xKigyoArray
Dim xKigyoCsv

	afGetData = false

	'----------------------------------------------
	'　ｼﾌﾄﾃﾞｰﾀ
	'----------------------------------------------
	xSql = "SELECT "
	xSql = xSql & "           E_人員配置F.企業CD "
	xSql = xSql & "          ,E_人員配置F.店舗CD "
	xSql = xSql & "          ,E_人員配置F.部署CD "
	xSql = xSql & "          ,E_人員配置F.社員CD "
	xSql = xSql & "          ,E_人員配置F.年月日 "
	xSql = xSql & "          ,E_人員配置F.勤務区分 "
	xSql = xSql & "          ,E_人員配置F.出勤時間 "
	xSql = xSql & "          ,E_人員配置F.退勤時間 "
	'  24時間勤務の場合、労働時間=0で登録されているので、労働時間を再度計算して取得
	xSql = xSql & "          ,CASE WHEN ISNULL(E_勤怠.出勤時間,'') <> '' AND ISNULL(E_勤怠.退勤時間,'') <> '' "
	xSql = xSql & "                     AND "
	xSql = xSql & "                     E_勤怠.出勤時間 = E_勤怠.退勤時間 "
	xSql = xSql & "                THEN CASE WHEN E_人員配置F.出勤時間 < E_人員配置F.退勤時間 "
	xSql = xSql & "                          THEN ((LEFT(E_人員配置F.退勤時間,2)*60 + RIGHT(E_人員配置F.退勤時間,2)) - (LEFT(E_人員配置F.出勤時間,2)*60 + RIGHT(E_人員配置F.出勤時間,2))) / CONVERT(NUMERIC(4,0),60) "
	xSql = xSql & "                          ELSE 24 + ((LEFT(E_人員配置F.退勤時間,2)*60 + RIGHT(E_人員配置F.退勤時間,2)) - (LEFT(E_人員配置F.出勤時間,2)*60 + RIGHT(E_人員配置F.出勤時間,2))) / CONVERT(NUMERIC(4,0),60) "
	xSql = xSql & "                     END "
	xSql = xSql & "                ELSE E_人員配置F.労働時間 "
	xSql = xSql & "           END AS 労働時間 "
	xSql = xSql & "          ,E_人員配置F.人件費 "
	xSql = xSql & "          ,VM_勤怠基本勤務区分設定.種別 "
	xSql = xSql & "          ,VM_勤怠基本勤務区分設定.名称 "
	xSql = xSql & "          ,名称取得.店舗CD "
	xSql = xSql & "          ,名称取得.部署CD "
	xSql = xSql & "          ,名称取得.店舗名称 "
	xSql = xSql & "          ,名称取得.部署名称 "
	xSql = xSql & "          ,M_店舗.店舗名称 "
	xSql = xSql & "          ,M_部署.部署名称 "
		'出勤時間並べ替え用ダミー項目
	xSql = xSql & " , CASE WHEN CONVERT(int,left(E_人員配置F.出勤時間,2)) < CONVERT(int,left(VM_店舗別勤怠設定.開始時間,2)) "
	xSql = xSql & "        THEN CONVERT(varchar,CONVERT(int,left(E_人員配置F.出勤時間,2)) + 24) + CONVERT(varchar,right(E_人員配置F.出勤時間,2)) "
	xSql = xSql & "        ELSE replace(E_人員配置F.出勤時間,':','') "
	xSql = xSql & "   END AS 昇順用 "
	xSql = xSql & "      FROM E_人員配置F WITH (NOLOCK)"

	xSql = xSql & " LEFT JOIN ( "
	xSql = xSql & "            SELECT "
	xSql = xSql & "                   E_勤怠F.企業CD "
	xSql = xSql & "                  ,E_勤怠F.社員CD "
	xSql = xSql & "                  ,E_勤怠F.年月日 "
	xSql = xSql & "                  ,E_勤怠F.店舗CD "
	xSql = xSql & "                  ,M_店舗.店舗名称 "
	xSql = xSql & "                  ,E_勤怠F.部署CD "
	xSql = xSql & "                  ,M_部署.部署名称 "
	xSql = xSql & "                  ,E_勤怠F.出勤時間 "
	xSql = xSql & "                  ,E_勤怠F.退勤時間 "
	xSql = xSql & "              FROM E_勤怠F WITH (NOLOCK)"
	xSql = xSql & "         LEFT JOIN M_店舗 WITH (NOLOCK)"
	xSql = xSql & "                ON E_勤怠F.企業CD = M_店舗.企業CD "
	xSql = xSql & "               AND E_勤怠F.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "         LEFT JOIN M_部署 WITH (NOLOCK)"
	xSql = xSql & "                ON E_勤怠F.企業CD = M_部署.企業CD "
	xSql = xSql & "               AND E_勤怠F.部署CD = M_部署.部署CD "
	xSql = xSql & "           ) E_勤怠 "
	xSql = xSql & "        ON E_人員配置F.企業CD   = E_勤怠.企業CD "
	xSql = xSql & "       AND E_人員配置F.社員CD   = E_勤怠.社員CD "
	xSql = xSql & "       AND E_人員配置F.年月日   = E_勤怠.年月日 "

	'店舗名・部署名取得
	xSql = xSql & "     LEFT JOIN ( "
	xSql = xSql & "               SELECT "
	xSql = xSql & "                       E_勤怠情報.企業CD AS 企業CD "
	xSql = xSql & "                      ,E_勤怠情報.社員CD AS 社員CD "
	xSql = xSql & "                      ,E_勤怠情報.年月日 AS 年月日 "
	xSql = xSql & "                      ,E_勤怠情報.選択店舗CD AS 店舗CD "
	xSql = xSql & "                      ,M_店舗.店舗名称 AS 店舗名称 "
	xSql = xSql & "                      ,E_勤怠情報.選択部署CD AS 部署CD "
	xSql = xSql & "                      ,M_部署.部署名称 AS 部署名称 "
	xSql = xSql & "                  FROM ( "
	xSql = xSql & "                      SELECT "
	xSql = xSql & "                              E_人員配置F.企業CD AS 企業CD "
	xSql = xSql & "                             ,E_人員配置F.社員CD AS 社員CD "
	xSql = xSql & "                             ,E_人員配置F.年月日 AS 年月日 "
	xSql = xSql & "                             ,CASE WHEN MAX(E_勤怠F.企業CD) IS NULL THEN "
	xSql = xSql & "                                   CASE WHEN MAX(M_社員.新店舗開始日) <= MAX(E_人員配置F.年月日) THEN "
	xSql = xSql & "                                             MAX(M_社員.新店舗CD) "
	xSql = xSql & "                                        ELSE MAX(E_人員配置F.店舗CD) "
	xSql = xSql & "                                   END "
	xSql = xSql & "                              ELSE MAX(E_勤怠F.店舗CD) "
	xSql = xSql & "                               END AS 選択店舗CD "
	xSql = xSql & "                             ,CASE WHEN MAX(E_勤怠F.企業CD) IS NULL THEN "
	xSql = xSql & "                                   CASE WHEN MAX(M_社員.新店舗開始日) <= MAX(E_人員配置F.年月日) THEN "
	xSql = xSql & "                                             MAX(M_社員.新部署CD) "
	xSql = xSql & "                                        ELSE MAX(E_人員配置F.部署CD) "
	xSql = xSql & "                                    END "
	xSql = xSql & "                              ELSE MAX(E_勤怠F.部署CD) "
	xSql = xSql & "                               END AS 選択部署CD "
	xSql = xSql & "                         FROM E_人員配置F WITH (NOLOCK)"
	xSql = xSql & "                    LEFT JOIN E_勤怠F WITH (NOLOCK)"
	xSql = xSql & "                           ON E_人員配置F.企業CD = E_勤怠F.企業CD "
	xSql = xSql & "                          AND E_人員配置F.社員CD = E_勤怠F.社員CD "
	xSql = xSql & "                          AND E_人員配置F.年月日 = E_勤怠F.年月日 "
	xSql = xSql & "                    LEFT JOIN M_社員 WITH (NOLOCK)"
	xSql = xSql & "                           ON E_人員配置F.企業CD = M_社員.企業CD "
	xSql = xSql & "                          AND E_人員配置F.社員CD = M_社員.社員CD "
	xSql = xSql & "                     GROUP BY E_人員配置F.企業CD "
	xSql = xSql & "                             ,E_人員配置F.社員CD "
	xSql = xSql & "                             ,E_人員配置F.年月日 "
	xSql = xSql & "                      ) E_勤怠情報 "
	xSql = xSql & "            INNER JOIN M_店舗 WITH (NOLOCK)"
	xSql = xSql & "                    ON E_勤怠情報.企業CD = M_店舗.企業CD "
	xSql = xSql & "                   AND E_勤怠情報.選択店舗CD = M_店舗.店舗CD "
	xSql = xSql & "            INNER JOIN M_部署 WITH (NOLOCK)"
	xSql = xSql & "                    ON E_勤怠情報.企業CD = M_部署.企業CD "
	xSql = xSql & "                   AND E_勤怠情報.選択部署CD = M_部署.部署CD "
	xSql = xSql & "               ) 名称取得 "
	xSql = xSql & "            ON E_人員配置F.企業CD   = 名称取得.企業CD "
	xSql = xSql & "           AND E_人員配置F.社員CD   = 名称取得.社員CD "
	xSql = xSql & "           AND E_人員配置F.年月日   = 名称取得.年月日 "
	
	xSql = xSql & " LEFT JOIN M_社員 WITH (NOLOCK) "
	xSql = xSql & "        ON E_人員配置F.企業CD   = M_社員.企業CD "
	xSql = xSql & "       AND E_人員配置F.社員CD   = M_社員.社員CD "
	xSql = xSql & " LEFT JOIN VM_勤怠基本勤務区分設定 WITH (NOLOCK)"
	xSql = xSql & "        ON E_人員配置F.企業CD   = VM_勤怠基本勤務区分設定.企業CD "
	xSql = xSql & "       AND 名称取得.店舗CD      = VM_勤怠基本勤務区分設定.店舗CD "
	xSql = xSql & "       AND E_人員配置F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
	xSql = xSql & " LEFT JOIN M_店舗 WITH (NOLOCK) "
	xSql = xSql & "        ON E_人員配置F.企業CD   = M_店舗.企業CD "
	xSql = xSql & "       AND E_人員配置F.店舗CD   = M_店舗.店舗CD "
	xSql = xSql & " LEFT JOIN M_部署  WITH (NOLOCK)"
	xSql = xSql & "        ON E_人員配置F.企業CD   = M_部署.企業CD "
	xSql = xSql & "       AND E_人員配置F.部署CD   = M_部署.部署CD "
	xSql = xSql & " LEFT JOIN VM_店舗別勤怠設定 WITH (NOLOCK)"
	xSql = xSql & "        ON E_人員配置F.企業CD = VM_店舗別勤怠設定.企業CD "
	xSql = xSql & "       AND E_人員配置F.店舗CD = VM_店舗別勤怠設定.店舗CD "

	'差異があるデータ
	xSql = xSql & afGetDIfferenceSql(apstrReqBudRet,apstrReqSaiOn,apstrReqSaiOut,apstrReqWorkTimeDIff,"E_人員配置F")

	'本部・店舗ログイン時
	If apintFcKbn = 0 Then
		xSql = xSql & "         WHERE E_人員配置F.企業CD = " & aplngKigyoCd
		xSql = xSql & "           AND E_人員配置F.店舗CD IN (" & apstrTempTenpoCd & ")"
	Else
		xSql = xSql & "         WHERE RIGHT('00000000' + CONVERT(VARCHAR,E_人員配置F.企業CD), 8) + RIGHT('0000' + CONVERT(VARCHAR,E_人員配置F.店舗CD), 4) IN (" & apstrTempTenpoCd & ")"
	End If	

	'部署コード
	If apstrReqSelBusyoCd <> "0" Then
		xSql = xSql & " AND RIGHT('00000000' + CONVERT(VARCHAR,E_人員配置F.企業CD), 8) + RIGHT('0000' + CONVERT(VARCHAR,E_人員配置F.部署CD), 4) = '" & apstrReqSelBusyoCd & "' "
	End If
	
	If apintReqJoken = "0" And apintReqHyojiJoken <> "1" Then
		'日付指定
		xSql = xSql & " AND E_人員配置F.年月日 = '" & apstrReqFromDate & "'"
	Else
		'期間指定・月度指定
		xSql = xSql & " AND E_人員配置F.年月日 BETWEEN '" & apstrReqFromDate & "' AND '" & apstrReqToDate & "' "
	End If
	'公休以外のデータ
	xSql = xSql & " AND E_人員配置F.勤務区分 <> 2 "
	
	'並び順(企業CD,店舗CD,部署CD,社員CD)
	xSql = xSql & " ORDER BY "
	xSql = xSql & "          E_人員配置F.企業CD"
	xSql = xSql & "         ,E_人員配置F.店舗CD"
	xSql = xSql & "         ,E_人員配置F.部署CD"
	xSql = xSql & "         ,E_人員配置F.社員CD"
	xSql = xSql & "         ,E_人員配置F.年月日"
	xSql = xSql & "         ,昇順用"
	Call csOutputSqlLogDebug("afGetData(crw.asp)", xSql, apblnConst_DebugMode)

	'SQL実行
	xResult = cfMkArraySearchData(xSql,xCnt,apstrShiftData,False)
	Select Case xResult
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetData(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			asEditError(SQL_NG)
			Exit Function
	End Select

	'----------------------------------------------
	'　実績(勤怠)ﾃﾞｰﾀ
	'----------------------------------------------
	xSql = "SELECT "
	xSql = xSql & "           TMP_勤怠F.企業CD "
	xSql = xSql & "          ,TMP_勤怠F.店舗CD "
	xSql = xSql & "          ,TMP_勤怠F.部署CD "
	xSql = xSql & "          ,TMP_勤怠F.社員CD "
	xSql = xSql & "          ,TMP_勤怠F.年月日 "
	xSql = xSql & "          ,TMP_勤怠F.出勤時間 "
	xSql = xSql & "          ,TMP_勤怠F.退勤時間 "
	xSql = xSql & "          ,TMP_勤怠F.休憩1開始時間 "
	xSql = xSql & "          ,TMP_勤怠F.休憩1終了時間 "
	xSql = xSql & "          ,TMP_勤怠F.休憩2開始時間 "
	xSql = xSql & "          ,TMP_勤怠F.休憩2終了時間 "
	xSql = xSql & "          ,TMP_勤怠F.休憩3開始時間 "
	xSql = xSql & "          ,TMP_勤怠F.休憩3終了時間 "
	xSql = xSql & "          ,TMP_勤怠F.勤務区分 "
	xSql = xSql & "          ,VM_勤怠基本勤務区分設定.種別 "
	xSql = xSql & "          ,VM_勤怠基本勤務区分設定.名称 "
	xSql = xSql & "          ,M_店舗.店舗名称 "
	xSql = xSql & "          ,M_部署.部署名称 "
	xSql = xSql & "      FROM"
	xSql = xSql & "        ( "
    If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BEFORE_2018 Then
        '勤怠2018以前
	    xSql = xSql & "          SELECT"
	    xSql = xSql & "            B_勤怠F.企業CD"
	    xSql = xSql & "            , B_勤怠F.店舗CD"
	    xSql = xSql & "            , B_勤怠F.部署CD"
	    xSql = xSql & "            , B_勤怠F.社員CD"
	    xSql = xSql & "            , B_勤怠F.年月日"
	    xSql = xSql & "            , B_勤怠F.出勤時間"
	    xSql = xSql & "            , B_勤怠F.退勤時間"
	    xSql = xSql & "            , B_勤怠F.休憩1開始時間"
	    xSql = xSql & "            , B_勤怠F.休憩1終了時間"
	    xSql = xSql & "            , B_勤怠F.休憩2開始時間"
	    xSql = xSql & "            , B_勤怠F.休憩2終了時間"
	    xSql = xSql & "            , B_勤怠F.休憩3開始時間"
	    xSql = xSql & "            , B_勤怠F.休憩3終了時間"
	    xSql = xSql & "            , B_勤怠F.勤務区分"
	    xSql = xSql & "            , B_勤怠F.実労働時間"
	    xSql = xSql & "            , 応援F.実労働時間 AS 実労働時間_応援F "
	    xSql = xSql & "          FROM"
	    xSql = xSql & "            B_勤怠F WITH (NOLOCK)"
	    xSql = xSql & "            LEFT JOIN ( "
	    xSql = xSql & "              SELECT"
	    xSql = xSql & "                企業CD"
	    xSql = xSql & "                , 社員CD"
	    xSql = xSql & "                , 年月日"
	    xSql = xSql & "                , SUM(B_応援F.実労働時間) AS 実労働時間 "
	    xSql = xSql & "              FROM"
	    xSql = xSql & "                B_応援F WITH (NOLOCK)"

	    '本部・店舗ログイン時
	    If apintFcKbn = 0 Then
		    '「選択なし」の場合、店舗は条件に加えない
		    '店舗選択ありの場合
		    If apstrTempTenpoCd <> "0" Then
			    xSql = xSql & "         WHERE B_応援F.企業CD = " & aplngKigyoCd
			    xSql = xSql & "           AND B_応援F.店舗CD IN (" & apstrTempTenpoCd & ")"
		    End If
	    Else
		    xSql = xSql & "      WHERE RIGHT('00000000' + CONVERT(VARCHAR,B_応援F.企業CD), 8) + RIGHT('0000' + CONVERT(VARCHAR,B_応援F.店舗CD), 4) IN (" & apstrTempTenpoCd & ")"
	    End If
    
	    xSql = xSql & "              GROUP BY"
	    xSql = xSql & "                企業CD"
	    xSql = xSql & "                , 社員CD"
	    xSql = xSql & "                , 年月日"
	    xSql = xSql & "            ) 応援F "
	    xSql = xSql & "              ON B_勤怠F.企業CD = 応援F.企業CD "
	    xSql = xSql & "              AND B_勤怠F.社員CD = 応援F.社員CD "
	    xSql = xSql & "              AND B_勤怠F.年月日 = 応援F.年月日 "
	    xSql = xSql & "            INNER JOIN M_勤怠基本 WITH (NOLOCK) "
	    xSql = xSql & "              ON M_勤怠基本.企業CD = B_勤怠F.企業CD "
	    xSql = xSql & "              AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_BEFORE_2018
    End If
    If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Then
        xSql = xSql & "          UNION "
    End If
    If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then
        '勤怠2018移行済み
	    xSql = xSql & "          SELECT"
	    xSql = xSql & "            B_勤怠実績F.企業CD"
	    xSql = xSql & "            , B_勤怠実績F.店舗CD"
	    xSql = xSql & "            , B_勤怠実績F.部署CD"
	    xSql = xSql & "            , B_勤怠実績F.社員CD"
	    xSql = xSql & "            , B_勤怠実績F.年月日"
	    xSql = xSql & "            , B_勤怠実績F.出勤時間"
	    xSql = xSql & "            , B_勤怠実績F.退勤時間"
	    xSql = xSql & "            , B_勤怠実績F.休憩1開始時間"
	    xSql = xSql & "            , B_勤怠実績F.休憩1終了時間"
	    xSql = xSql & "            , B_勤怠実績F.休憩2開始時間"
	    xSql = xSql & "            , B_勤怠実績F.休憩2終了時間"
	    xSql = xSql & "            , B_勤怠実績F.休憩3開始時間"
	    xSql = xSql & "            , B_勤怠実績F.休憩3終了時間"
	    xSql = xSql & "            , B_勤怠実績F.勤務区分"
	    xSql = xSql & "            , B_勤怠実績F.実労働時間"
	    xSql = xSql & "            , 応援F.実労働時間 AS 実労働時間_応援F "
	    xSql = xSql & "          FROM"
	    xSql = xSql & "            B_勤怠実績F WITH (NOLOCK)"
	    xSql = xSql & "            LEFT JOIN ( "
	    xSql = xSql & "              SELECT"
	    xSql = xSql & "                企業CD"
	    xSql = xSql & "                , 社員CD"
	    xSql = xSql & "                , 年月日"
	    xSql = xSql & "                , SUM(B_応援実績F.実労働時間) AS 実労働時間 "
	    xSql = xSql & "              FROM"
	    xSql = xSql & "                B_応援実績F WITH (NOLOCK)"

	    '本部・店舗ログイン時
	    If apintFcKbn = 0 Then
		    '「選択なし」の場合、店舗は条件に加えない
		    '店舗選択ありの場合
		    If apstrTempTenpoCd <> "0" Then
			    xSql = xSql & "         WHERE B_応援実績F.企業CD = " & aplngKigyoCd
			    xSql = xSql & "           AND B_応援実績F.店舗CD IN (" & apstrTempTenpoCd & ")"
		    End If
	    Else
		    xSql = xSql & "      WHERE RIGHT('00000000' + CONVERT(VARCHAR,B_応援実績F.企業CD), 8) + RIGHT('0000' + CONVERT(VARCHAR,B_応援実績F.店舗CD), 4) IN (" & apstrTempTenpoCd & ")"
	    End If

	    xSql = xSql & "              GROUP BY"
	    xSql = xSql & "                企業CD"
	    xSql = xSql & "                , 社員CD"
	    xSql = xSql & "                , 年月日"
	    xSql = xSql & "            ) 応援F "
	    xSql = xSql & "              ON B_勤怠実績F.企業CD = 応援F.企業CD "
	    xSql = xSql & "              AND B_勤怠実績F.社員CD = 応援F.社員CD "
	    xSql = xSql & "              AND B_勤怠実績F.年月日 = 応援F.年月日 "
	    xSql = xSql & "            INNER JOIN M_勤怠基本 WITH (NOLOCK) "
	    xSql = xSql & "              ON M_勤怠基本.企業CD = B_勤怠実績F.企業CD "
	    xSql = xSql & "              AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_AFTER_2018
    End If
	xSql = xSql & "        ) AS TMP_勤怠F "
	xSql = xSql & " LEFT JOIN M_社員  WITH (NOLOCK)"
	xSql = xSql & "        ON TMP_勤怠F.企業CD   = M_社員.企業CD "
	xSql = xSql & "       AND TMP_勤怠F.社員CD   = M_社員.社員CD "
	xSql = xSql & " LEFT JOIN VM_勤怠基本勤務区分設定 WITH (NOLOCK)"
	xSql = xSql & "        ON TMP_勤怠F.企業CD   = VM_勤怠基本勤務区分設定.企業CD "
	xSql = xSql & "       AND TMP_勤怠F.店舗CD   = VM_勤怠基本勤務区分設定.店舗CD "
	xSql = xSql & "       AND TMP_勤怠F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
	xSql = xSql & " LEFT JOIN M_店舗 WITH (NOLOCK) "
	xSql = xSql & "        ON TMP_勤怠F.企業CD   = M_店舗.企業CD "
	xSql = xSql & "       AND TMP_勤怠F.店舗CD   = M_店舗.店舗CD "
	xSql = xSql & " LEFT JOIN M_部署 WITH (NOLOCK) "
	xSql = xSql & "        ON TMP_勤怠F.企業CD   = M_部署.企業CD "
	xSql = xSql & "       AND TMP_勤怠F.部署CD   = M_部署.部署CD "

	'差異があるデータ
	xSql = xSql & afGetDIfferenceSql(apstrReqBudRet,apstrReqSaiOn,apstrReqSaiOut,apstrReqWorkTimeDIff,"TMP_勤怠F")

	'本部・店舗ログイン時
	If apintFcKbn = 0 Then
		xSql = xSql & "     WHERE TMP_勤怠F.企業CD = " & aplngKigyoCd
		xSql = xSql & "       AND TMP_勤怠F.店舗CD IN (" & apstrTempTenpoCd & ")"
	Else
		xSql = xSql & "     WHERE RIGHT('00000000' + CONVERT(VARCHAR,TMP_勤怠F.企業CD), 8) + RIGHT('0000' + CONVERT(VARCHAR,TMP_勤怠F.店舗CD), 4) IN (" & apstrTempTenpoCd & ")"
	End If	

	'部署コード
	If apstrReqSelBusyoCd <> "0" Then
		xSql = xSql & " AND RIGHT('00000000' + CONVERT(VARCHAR,TMP_勤怠F.企業CD), 8) + RIGHT('0000' + CONVERT(VARCHAR,TMP_勤怠F.部署CD), 4) = '" & apstrReqSelBusyoCd & "' "
	End If

	If apintReqJoken = "0" And apintReqHyojiJoken <> "1" Then
		'日付指定
		xSql = xSql & " AND TMP_勤怠F.年月日 = '" & apstrReqFromDate & "'"
	Else
		'期間指定・月度指定
		xSql = xSql & " AND TMP_勤怠F.年月日 BETWEEN '" & apstrReqFromDate & "' AND '" & apstrReqToDate & "' "
	End If

	xSql = xSql & "         AND NOT ( TMP_勤怠F.勤務区分 = 2 "
	xSql = xSql & "                     OR (    TMP_勤怠F.実労働時間 <> 0 "
	xSql = xSql & "                         AND TMP_勤怠F.実労働時間 = ISNULL(TMP_勤怠F.実労働時間_応援F,0) "
	xSql = xSql & "                        ) "
	xSql = xSql & "                     OR (    TMP_勤怠F.実労働時間 = 0 "
	xSql = xSql & "                         AND VM_勤怠基本勤務区分設定.種別 = 0 "
	xSql = xSql & "                        ) "
	xSql = xSql & "                 ) "

	'並び順(企業CD,店舗CD,部署CD,社員CD)
	xSql = xSql & " ORDER BY "
	xSql = xSql & "          TMP_勤怠F.企業CD"
	xSql = xSql & "         ,TMP_勤怠F.店舗CD"
	xSql = xSql & "         ,TMP_勤怠F.部署CD"
	xSql = xSql & "         ,TMP_勤怠F.社員CD"
	xSql = xSql & "         ,TMP_勤怠F.年月日"
	Call csOutputSqlLogDebug("afGetData(crw.asp)", xSql, apblnConst_DebugMode)

	'SQL実行
	xResult = cfMkArraySearchData(xSql,xCnt,apstrKintaiData,False)
	Select Case xResult
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetData(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			asEditError(SQL_NG)
			Exit Function
	End Select

	'----------------------------------------------
	'　実績(応援)ﾃﾞｰﾀ
	'----------------------------------------------
	xSql = "SELECT "
	xSql = xSql & "            TMP_応援F.企業CD "
	xSql = xSql & "           ,TMP_応援F.店舗CD "
	xSql = xSql & "           ,TMP_応援F.部署CD "
	xSql = xSql & "           ,TMP_応援F.社員CD "
	xSql = xSql & "           ,TMP_応援F.年月日 "
	xSql = xSql & "           ,TMP_応援F.応援開始時間 "
	xSql = xSql & "           ,TMP_応援F.応援終了時間 "
	xSql = xSql & "           ,TMP_応援F.休憩1開始時間 "
	xSql = xSql & "           ,TMP_応援F.休憩1終了時間 "
	xSql = xSql & "           ,TMP_応援F.休憩2開始時間 "
	xSql = xSql & "           ,TMP_応援F.休憩2終了時間 "
	xSql = xSql & "           ,TMP_応援F.休憩3開始時間 "
	xSql = xSql & "           ,TMP_応援F.休憩3終了時間 "
	xSql = xSql & "           ,TMP_応援F.勤務区分 "
	xSql = xSql & "           ,TMP_応援F.勤怠基本区分 "
	xSql = xSql & "           ,TMP_応援F.勤務区分名称 "
	xSql = xSql & "           ,TMP_応援F.店舗CD_B_勤怠 "
	xSql = xSql & "           ,TMP_応援F.部署CD_B_勤怠 "
	xSql = xSql & "           ,M_店舗.店舗名称 "
	xSql = xSql & "           ,M_部署.部署名称 "
    xSql = xSql & "       FROM"
    xSql = xSql & "         ( "
    If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BEFORE_2018 Then
        '勤怠2018以前
        xSql = xSql & "           SELECT"
        xSql = xSql & "             B_応援F.企業CD"
        xSql = xSql & "             , B_応援F.店舗CD"
        xSql = xSql & "             , B_応援F.部署CD"
        xSql = xSql & "             , B_応援F.社員CD"
        xSql = xSql & "             , B_応援F.年月日"
        xSql = xSql & "             , B_応援F.応援開始時間"
        xSql = xSql & "             , B_応援F.応援終了時間"
        xSql = xSql & "             , B_勤怠.休憩1開始時間"
        xSql = xSql & "             , B_勤怠.休憩1終了時間"
        xSql = xSql & "             , B_勤怠.休憩2開始時間"
        xSql = xSql & "             , B_勤怠.休憩2終了時間"
        xSql = xSql & "             , B_勤怠.休憩3開始時間"
        xSql = xSql & "             , B_勤怠.休憩3終了時間"
        xSql = xSql & "             , B_勤怠.勤務区分"
        xSql = xSql & "             , B_勤怠.勤怠基本区分"
        xSql = xSql & "             , B_勤怠.勤務区分名称"
        xSql = xSql & "             , B_勤怠.店舗CD AS 店舗CD_B_勤怠"
        xSql = xSql & "             , B_勤怠.部署CD AS 部署CD_B_勤怠 "
        xSql = xSql & "           FROM"
        xSql = xSql & "             B_応援F WITH (NOLOCK)"
        xSql = xSql & "             INNER JOIN ( "
        xSql = xSql & "               SELECT"
        xSql = xSql & "                 B_勤怠F.企業CD"
        xSql = xSql & "                 , B_勤怠F.社員CD"
        xSql = xSql & "                 , B_勤怠F.年月日"
        xSql = xSql & "                 , B_勤怠F.勤務区分"
        xSql = xSql & "                 , B_勤怠F.店舗CD"
        xSql = xSql & "                 , B_勤怠F.部署CD"
        xSql = xSql & "                 , ISNULL(B_勤怠F.休憩1開始時間, '') AS 休憩1開始時間"
        xSql = xSql & "                 , ISNULL(B_勤怠F.休憩1終了時間, '') AS 休憩1終了時間"
        xSql = xSql & "                 , ISNULL(B_勤怠F.休憩2開始時間, '') AS 休憩2開始時間"
        xSql = xSql & "                 , ISNULL(B_勤怠F.休憩2終了時間, '') AS 休憩2終了時間"
        xSql = xSql & "                 , ISNULL(B_勤怠F.休憩3開始時間, '') AS 休憩3開始時間"
        xSql = xSql & "                 , ISNULL(B_勤怠F.休憩3終了時間, '') AS 休憩3終了時間"
        xSql = xSql & "                 , VM_勤怠基本勤務区分設定.種別 AS 勤怠基本区分"
        xSql = xSql & "                 , VM_勤怠基本勤務区分設定.名称 AS 勤務区分名称 "
        xSql = xSql & "               FROM"
        xSql = xSql & "                 B_勤怠F WITH (NOLOCK)"
        xSql = xSql & "                 LEFT JOIN VM_勤怠基本勤務区分設定 WITH (NOLOCK)"
        xSql = xSql & "                   ON B_勤怠F.企業CD = VM_勤怠基本勤務区分設定.企業CD "
        xSql = xSql & "                   AND B_勤怠F.店舗CD = VM_勤怠基本勤務区分設定.店舗CD "
        xSql = xSql & "                   AND B_勤怠F.勤務区分 = VM_勤怠基本勤務区分設定.区分"
        xSql = xSql & "             ) B_勤怠 "
        xSql = xSql & "               ON B_応援F.企業CD = B_勤怠.企業CD "
        xSql = xSql & "               AND B_応援F.社員CD = B_勤怠.社員CD "
        xSql = xSql & "               AND B_応援F.年月日 = B_勤怠.年月日 "
        xSql = xSql & "             INNER JOIN M_勤怠基本 WITH (NOLOCK) "
        xSql = xSql & "               ON M_勤怠基本.企業CD = B_応援F.企業CD "
        xSql = xSql & "               AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_BEFORE_2018
    End If
    If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Then
        xSql = xSql & "           UNION "
    End If
    If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then
        '勤怠2018移行済み
        xSql = xSql & "           SELECT"
        xSql = xSql & "             B_応援実績F.企業CD"
        xSql = xSql & "             , B_応援実績F.店舗CD"
        xSql = xSql & "             , B_応援実績F.部署CD"
        xSql = xSql & "             , B_応援実績F.社員CD"
        xSql = xSql & "             , B_応援実績F.年月日"
        xSql = xSql & "             , B_応援実績F.応援開始時間"
        xSql = xSql & "             , B_応援実績F.応援終了時間"
        xSql = xSql & "             , B_勤怠.休憩1開始時間"
        xSql = xSql & "             , B_勤怠.休憩1終了時間"
        xSql = xSql & "             , B_勤怠.休憩2開始時間"
        xSql = xSql & "             , B_勤怠.休憩2終了時間"
        xSql = xSql & "             , B_勤怠.休憩3開始時間"
        xSql = xSql & "             , B_勤怠.休憩3終了時間"
        xSql = xSql & "             , B_勤怠.勤務区分"
        xSql = xSql & "             , B_勤怠.勤怠基本区分"
        xSql = xSql & "             , B_勤怠.勤務区分名称"
        xSql = xSql & "             , B_勤怠.店舗CD AS 店舗CD_B_勤怠"
        xSql = xSql & "             , B_勤怠.部署CD AS 部署CD_B_勤怠 "
        xSql = xSql & "           FROM"
        xSql = xSql & "             B_応援実績F WITH (NOLOCK)"
        xSql = xSql & "             INNER JOIN ( "
        xSql = xSql & "               SELECT"
        xSql = xSql & "                 B_勤怠実績F.企業CD"
        xSql = xSql & "                 , B_勤怠実績F.社員CD"
        xSql = xSql & "                 , B_勤怠実績F.年月日"
        xSql = xSql & "                 , B_勤怠実績F.勤務区分"
        xSql = xSql & "                 , B_勤怠実績F.店舗CD"
        xSql = xSql & "                 , B_勤怠実績F.部署CD"
        xSql = xSql & "                 , ISNULL(B_勤怠実績F.休憩1開始時間, '') AS 休憩1開始時間"
        xSql = xSql & "                 , ISNULL(B_勤怠実績F.休憩1終了時間, '') AS 休憩1終了時間"
        xSql = xSql & "                 , ISNULL(B_勤怠実績F.休憩2開始時間, '') AS 休憩2開始時間"
        xSql = xSql & "                 , ISNULL(B_勤怠実績F.休憩2終了時間, '') AS 休憩2終了時間"
        xSql = xSql & "                 , ISNULL(B_勤怠実績F.休憩3開始時間, '') AS 休憩3開始時間"
        xSql = xSql & "                 , ISNULL(B_勤怠実績F.休憩3終了時間, '') AS 休憩3終了時間"
        xSql = xSql & "                 , VM_勤怠基本勤務区分設定.種別 AS 勤怠基本区分"
        xSql = xSql & "                 , VM_勤怠基本勤務区分設定.名称 AS 勤務区分名称 "
        xSql = xSql & "               FROM"
        xSql = xSql & "                 B_勤怠実績F WITH (NOLOCK)"
        xSql = xSql & "                 LEFT JOIN VM_勤怠基本勤務区分設定 WITH (NOLOCK)"
        xSql = xSql & "                   ON B_勤怠実績F.企業CD = VM_勤怠基本勤務区分設定.企業CD "
        xSql = xSql & "                   AND B_勤怠実績F.店舗CD = VM_勤怠基本勤務区分設定.店舗CD "
        xSql = xSql & "                   AND B_勤怠実績F.勤務区分 = VM_勤怠基本勤務区分設定.区分"
        xSql = xSql & "             ) B_勤怠 "
        xSql = xSql & "               ON B_応援実績F.企業CD = B_勤怠.企業CD "
        xSql = xSql & "               AND B_応援実績F.社員CD = B_勤怠.社員CD "
        xSql = xSql & "               AND B_応援実績F.年月日 = B_勤怠.年月日 "
        xSql = xSql & "             INNER JOIN M_勤怠基本 WITH (NOLOCK) "
        xSql = xSql & "               ON M_勤怠基本.企業CD = B_応援実績F.企業CD "
        xSql = xSql & "               AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_AFTER_2018
    End If
    xSql = xSql & "         ) AS TMP_応援F "
	xSql = xSql & "  LEFT JOIN M_社員 WITH (NOLOCK) "
	xSql = xSql & "         ON TMP_応援F.企業CD = M_社員.企業CD "
	xSql = xSql & "        AND TMP_応援F.社員CD = M_社員.社員CD "
	xSql = xSql & "  LEFT JOIN M_店舗 WITH (NOLOCK) "
	xSql = xSql & "         ON TMP_応援F.企業CD = M_店舗.企業CD "
	xSql = xSql & "        AND TMP_応援F.店舗CD_B_勤怠 = M_店舗.店舗CD "
	xSql = xSql & "  LEFT JOIN M_部署 WITH (NOLOCK) "
	xSql = xSql & "         ON TMP_応援F.企業CD = M_部署.企業CD "
	xSql = xSql & "        AND TMP_応援F.部署CD_B_勤怠 = M_部署.部署CD "

	'差異があるデータ
	xSql = xSql & afGetDIfferenceSql(apstrReqBudRet,apstrReqSaiOn,apstrReqSaiOut,apstrReqWorkTimeDIff,"TMP_応援F")

	'本部・店舗ログイン時
	If apintFcKbn = 0 Then
		xSql = xSql & "     WHERE TMP_応援F.企業CD = " & aplngKigyoCd
	Else
		'企業CDだけのCSVを作成する ←検索対象店舗以外の店舗に応援に行った場合のデータが取得できないと、勤怠実績データ配列が作成出来ないため
		xKigyoCsv = ""
		xKigyoArray = Split(apstrTempTenpoCd,",")
		If apstrTempTenpoCd <> "" Then
			For xIdx = 0 To Ubound(xKigyoArray)
				If xIdx <> 0 Then
					xKigyoCsv = xKigyoCsv & ","
				End If
				xKigyoCsv = xKigyoCsv & "'" & Left(Replace(Trim(xKigyoArray(xIdx)),"'",""),8) & "'"
			Next
		End If
		xSql = xSql & "     WHERE RIGHT('00000000' + CONVERT(VARCHAR,TMP_応援F.企業CD), 8) IN (" & xKigyoCsv & ")"
	End If

	If apintReqJoken = "0" And apintReqHyojiJoken <> "1" Then
		'日付指定
		xSql = xSql & " AND TMP_応援F.年月日 = '" & apstrReqFromDate & "'"
	Else
		'期間指定・月度指定
		xSql = xSql & " AND TMP_応援F.年月日 BETWEEN '" & apstrReqFromDate & "' AND '" & apstrReqToDate & "' "
	End If

	'並び順(企業CD,社員CD,店舗CD,部署CD)
	xSql = xSql & " ORDER BY "
	xSql = xSql & "          TMP_応援F.企業CD"
	xSql = xSql & "         ,TMP_応援F.社員CD"
	xSql = xSql & "         ,TMP_応援F.店舗CD"
	xSql = xSql & "         ,TMP_応援F.部署CD"
	Call csOutputSqlLogDebug("afGetData(crw.asp)", xSql, apblnConst_DebugMode)

	'SQL実行
	xResult = cfMkArraySearchData(xSql,xCnt,apstrOuEndata,False)
	Select Case xResult
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetData(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			asEditError(SQL_NG)
			Exit Function
	End Select

	afGetData = true

End Function
%>

<%
Function afGetDIfferenceSql(pBudRet ,pSaiOn ,pSaiOut, pWorkTimeDIff, pTable)
'************************************************************************
'*  関数名　　: Function afGetDIfferenceSql() 
'*  版数　　　: 001
'*  機能概要　: 「差異有り」を選択した場合のSQL作成
'*  引数　　　: pBudRet        : 予実検索
'*  　　　　　: pSaiOn         : 予実検索(差異対象)・出勤
'*  　　　　　: pSaiOut        : 予実検索(差異対象)・退勤
'*  　　　　　: pWorkTimeDIff  : 予実検索(分指定)
'*  　　　　　: pTable         : JOINするテーブル
'*  戻り値　　: SQL文字列
'*  備考　　　:
'*  更新履歴　: Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*            : Rev 14.7.24 勤怠シフト改善１次対応 by 安田
'*            : Rev 18.8.7  No.17_088 勤怠大改修PJ_2次（s-682） by 吉村み
'************************************************************************
Dim xSql

	'pBudRet(0：全て、1：合計時間差異、2：出退勤時間差異、3：差異有り)

	'全ての場合は条件を付与しない
	If pBudRet = 0 Then
		Exit Function
	End If

	xSql = " LEFT JOIN ( "
	
	Select Case pBudRet
	Case "1"
		'合計時間差異
		xSql = xSql & "SELECT "
		xSql = xSql & "           ISNULL(WK_ｼﾌﾄ.企業CD, WK_実績.企業CD) AS 企業CD "
		xSql = xSql & "          ,ISNULL(WK_ｼﾌﾄ.店舗CD, WK_実績.店舗CD) AS 店舗CD "
		xSql = xSql & "          ,ISNULL(WK_ｼﾌﾄ.部署CD, WK_実績.部署CD) AS 部署CD "
		xSql = xSql & "          ,ISNULL(WK_ｼﾌﾄ.社員CD, WK_実績.社員CD) AS 社員CD "
		xSql = xSql & "          ,ISNULL(WK_ｼﾌﾄ.年月日, WK_実績.年月日) AS 年月日 "
		xSql = xSql & "          ,ISNULL(WK_ｼﾌﾄ.労働時間の合計, 0) AS 労働時間の合計 "
		xSql = xSql & "          ,ISNULL(WK_実績.応援省労働時間, 0) AS 応援省労働時間 "
		xSql = xSql & "          ,M_社員.社員区分 "
		
		xSql = xSql & " FROM ( "

		xSql = xSql & "  SELECT "
		xSql = xSql & "           E_人員配置F.企業CD "
		xSql = xSql & "          ,E_人員配置F.店舗CD "
		xSql = xSql & "          ,E_人員配置F.部署CD "
		xSql = xSql & "          ,E_人員配置F.社員CD "
		xSql = xSql & "          ,E_人員配置F.年月日 "
		xSql = xSql & "          ,SUM(E_人員配置F.労働時間) AS 労働時間の合計 "
		xSql = xSql & "      FROM E_人員配置F WITH (NOLOCK)"
		xSql = xSql & "     WHERE E_人員配置F.企業CD = " & aplngKigyoCd
		'公休以外のデータ
		xSql = xSql & "       AND E_人員配置F.勤務区分 <> 2 "
		xSql = xSql & "  GROUP BY "
		xSql = xSql & "           E_人員配置F.企業CD"
		xSql = xSql & "          ,E_人員配置F.店舗CD"
		xSql = xSql & "          ,E_人員配置F.部署CD"
		xSql = xSql & "          ,E_人員配置F.社員CD"
		xSql = xSql & "          ,E_人員配置F.年月日"
		xSql = xSql & " ) WK_ｼﾌﾄ "

		xSql = xSql & " FULL OUTER JOIN ( "

		xSql = xSql & "    SELECT "
		xSql = xSql & "           WK_勤怠F.企業CD "
		xSql = xSql & "          ,WK_勤怠F.店舗CD "
		xSql = xSql & "          ,WK_勤怠F.部署CD "
		xSql = xSql & "          ,WK_勤怠F.社員CD "
		xSql = xSql & "          ,WK_勤怠F.年月日 "
		xSql = xSql & "          ,WK_勤怠F.実労働時間 - ISNULL(WK_応援F.実労働時間, 0) AS 応援省労働時間 "
		xSql = xSql & "      FROM ( "
        If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BEFORE_2018 Then
            '勤怠2018以前
		    xSql = xSql & "            SELECT"
		    xSql = xSql & "              B_勤怠F.企業CD"
		    xSql = xSql & "              , B_勤怠F.店舗CD"
		    xSql = xSql & "              , B_勤怠F.部署CD"
		    xSql = xSql & "              , B_勤怠F.社員CD"
		    xSql = xSql & "              , B_勤怠F.年月日"
		    xSql = xSql & "              , SUM(B_勤怠F.実労働時間) AS 実労働時間 "
		    xSql = xSql & "            FROM"
		    xSql = xSql & "              B_勤怠F WITH (NOLOCK)"
		    xSql = xSql & "              INNER JOIN M_勤怠基本 WITH (NOLOCK) "
		    xSql = xSql & "                ON M_勤怠基本.企業CD = B_勤怠F.企業CD "
		    xSql = xSql & "                AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_BEFORE_2018
		    xSql = xSql & "            GROUP BY"
		    xSql = xSql & "              B_勤怠F.企業CD"
		    xSql = xSql & "              , B_勤怠F.店舗CD"
		    xSql = xSql & "              , B_勤怠F.部署CD"
		    xSql = xSql & "              , B_勤怠F.社員CD"
		    xSql = xSql & "              , B_勤怠F.年月日 "
        End If
        If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Then
            xSql = xSql & "            UNION "
        End If
        If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then
            '勤怠2018移行済み
		    xSql = xSql & "            SELECT"
		    xSql = xSql & "              B_勤怠実績F.企業CD"
		    xSql = xSql & "              , B_勤怠実績F.店舗CD"
		    xSql = xSql & "              , B_勤怠実績F.部署CD"
		    xSql = xSql & "              , B_勤怠実績F.社員CD"
		    xSql = xSql & "              , B_勤怠実績F.年月日"
		    xSql = xSql & "              , SUM(B_勤怠実績F.実労働時間) AS 実労働時間 "
		    xSql = xSql & "            FROM"
		    xSql = xSql & "              B_勤怠実績F WITH (NOLOCK)"
		    xSql = xSql & "              INNER JOIN M_勤怠基本 WITH (NOLOCK) "
		    xSql = xSql & "                ON M_勤怠基本.企業CD = B_勤怠実績F.企業CD "
		    xSql = xSql & "                AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_AFTER_2018
		    xSql = xSql & "            GROUP BY"
		    xSql = xSql & "              B_勤怠実績F.企業CD"
		    xSql = xSql & "              , B_勤怠実績F.店舗CD"
		    xSql = xSql & "              , B_勤怠実績F.部署CD"
		    xSql = xSql & "              , B_勤怠実績F.社員CD"
		    xSql = xSql & "              , B_勤怠実績F.年月日"
        End If
		xSql = xSql & "           ) WK_勤怠F "
		xSql = xSql & "           LEFT JOIN ( "
        If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BEFORE_2018 Then
            '勤怠2018以前
		    xSql = xSql & "             SELECT "
		    xSql = xSql & "                     B_応援F.企業CD "
		    xSql = xSql & "                    ,B_応援F.社員CD "
		    xSql = xSql & "                    ,B_応援F.年月日 "
		    xSql = xSql & "                    ,SUM(B_応援F.実労働時間) AS 実労働時間 "
		    xSql = xSql & "                FROM B_応援F WITH (NOLOCK)"
		    xSql = xSql & "              INNER JOIN M_勤怠基本 WITH (NOLOCK) "
		    xSql = xSql & "                ON M_勤怠基本.企業CD = B_応援F.企業CD "
		    xSql = xSql & "                AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_BEFORE_2018
		    xSql = xSql & "            GROUP BY "
		    xSql = xSql & "                     B_応援F.企業CD"
		    xSql = xSql & "                    ,B_応援F.社員CD"
		    xSql = xSql & "                    ,B_応援F.年月日"
        End If
        If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Then
            xSql = xSql & "             UNION "
        End If
        If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then
            '勤怠2018移行済み
		    xSql = xSql & "             SELECT "
		    xSql = xSql & "                     B_応援実績F.企業CD "
		    xSql = xSql & "                    ,B_応援実績F.社員CD "
		    xSql = xSql & "                    ,B_応援実績F.年月日 "
		    xSql = xSql & "                    ,SUM(B_応援実績F.実労働時間) AS 実労働時間 "
		    xSql = xSql & "                FROM B_応援実績F "
		    xSql = xSql & "              INNER JOIN M_勤怠基本 WITH (NOLOCK) "
		    xSql = xSql & "                ON M_勤怠基本.企業CD = B_応援実績F.企業CD "
		    xSql = xSql & "                AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_AFTER_2018
		    xSql = xSql & "            GROUP BY "
		    xSql = xSql & "                     B_応援実績F.企業CD"
		    xSql = xSql & "                    ,B_応援実績F.社員CD"
		    xSql = xSql & "                    ,B_応援実績F.年月日"
        End If
		xSql = xSql & "           ) WK_応援F "
		xSql = xSql & "           ON "
		xSql = xSql & "              WK_勤怠F.企業CD = WK_応援F.企業CD "
		xSql = xSql & "          AND WK_勤怠F.社員CD = WK_応援F.社員CD "
		xSql = xSql & "          AND WK_勤怠F.年月日 = WK_応援F.年月日 "
		xSql = xSql & "        WHERE WK_勤怠F.企業CD = " & aplngKigyoCd

		xSql = xSql & "  UNION "
        If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BEFORE_2018 Then
            '勤怠2018以前
		    xSql = xSql & "  SELECT "
		    xSql = xSql & "           B_応援F.企業CD "
		    xSql = xSql & "          ,B_応援F.店舗CD "
		    xSql = xSql & "          ,B_応援F.部署CD "
		    xSql = xSql & "          ,B_応援F.社員CD "
		    xSql = xSql & "          ,B_応援F.年月日 "
		    xSql = xSql & "          ,SUM(B_応援F.実労働時間) "
		    xSql = xSql & "      FROM B_応援F WITH (NOLOCK)"
		    xSql = xSql & "      INNER JOIN M_勤怠基本 WITH (NOLOCK) "
		    xSql = xSql & "        ON M_勤怠基本.企業CD = B_応援F.企業CD "
		    xSql = xSql & "        AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_BEFORE_2018
		    xSql = xSql & "     WHERE B_応援F.企業CD = " & aplngKigyoCd
		    xSql = xSql & "  GROUP BY "
		    xSql = xSql & "           B_応援F.企業CD "
		    xSql = xSql & "          ,B_応援F.店舗CD "
		    xSql = xSql & "          ,B_応援F.部署CD "
		    xSql = xSql & "          ,B_応援F.社員CD "
		    xSql = xSql & "          ,B_応援F.年月日 "
        End If
        If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Then
            xSql = xSql & "  UNION "
        End If
        If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then
            '勤怠2018移行済み
		    xSql = xSql & "  SELECT "
		    xSql = xSql & "           B_応援実績F.企業CD "
		    xSql = xSql & "          ,B_応援実績F.店舗CD "
		    xSql = xSql & "          ,B_応援実績F.部署CD "
		    xSql = xSql & "          ,B_応援実績F.社員CD "
		    xSql = xSql & "          ,B_応援実績F.年月日 "
		    xSql = xSql & "          ,SUM(B_応援実績F.実労働時間) "
		    xSql = xSql & "      FROM B_応援実績F WITH (NOLOCK)"
		    xSql = xSql & "      INNER JOIN M_勤怠基本 WITH (NOLOCK) "
		    xSql = xSql & "        ON M_勤怠基本.企業CD = B_応援実績F.企業CD "
		    xSql = xSql & "        AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_AFTER_2018
		    xSql = xSql & "     WHERE B_応援実績F.企業CD = " & aplngKigyoCd
		    xSql = xSql & "  GROUP BY "
		    xSql = xSql & "           B_応援実績F.企業CD "
		    xSql = xSql & "          ,B_応援実績F.店舗CD "
		    xSql = xSql & "          ,B_応援実績F.部署CD "
		    xSql = xSql & "          ,B_応援実績F.社員CD "
		    xSql = xSql & "          ,B_応援実績F.年月日 "
        End If
		xSql = xSql & " ) WK_実績 "

		xSql = xSql & "    ON "
		xSql = xSql & "           WK_ｼﾌﾄ.企業CD = WK_実績.企業CD "
		xSql = xSql & "       AND WK_ｼﾌﾄ.店舗CD = WK_実績.店舗CD "
		xSql = xSql & "       AND WK_ｼﾌﾄ.部署CD = WK_実績.部署CD "
		xSql = xSql & "       AND WK_ｼﾌﾄ.社員CD = WK_実績.社員CD "
		xSql = xSql & "       AND WK_ｼﾌﾄ.年月日 = WK_実績.年月日 "
		xSql = xSql & "    LEFT JOIN M_社員 WITH (NOLOCK)"
		xSql = xSql & "    ON "
		xSql = xSql & "           ISNULL(WK_ｼﾌﾄ.企業CD, WK_実績.企業CD) = M_社員.企業CD "
		xSql = xSql & "       AND ISNULL(WK_ｼﾌﾄ.社員CD, WK_実績.社員CD) = M_社員.社員CD "

		'本部・店舗ログイン時
		If apintFcKbn = 0 Then
			xSql = xSql & "         WHERE ISNULL(WK_ｼﾌﾄ.企業CD, WK_実績.企業CD) = " & aplngKigyoCd
			xSql = xSql & "           AND ISNULL(WK_ｼﾌﾄ.店舗CD, WK_実績.店舗CD) IN (" & apstrTempTenpoCd & ")"
		Else
			xSql = xSql & "         WHERE RIGHT('00000000' + CONVERT(VARCHAR,ISNULL(WK_ｼﾌﾄ.企業CD, WK_実績.企業CD)), 8) + RIGHT('0000' + CONVERT(VARCHAR,ISNULL(WK_ｼﾌﾄ.店舗CD, WK_実績.店舗CD)), 4) IN (" & apstrTempTenpoCd & ")"
		End If	
	
		If apintReqJoken = "0" And apintReqHyojiJoken <> "1" Then
			'日付指定
			xSql = xSql & " AND ISNULL(WK_ｼﾌﾄ.年月日, WK_実績.年月日) = '" & apstrReqFromDate & "'"
		ElseIf apintReqJoken = "1" Then
			'期間指定
			xSql = xSql & " AND ISNULL(WK_ｼﾌﾄ.年月日, WK_実績.年月日) BETWEEN '" & apstrReqFromDate & "' AND '" & apstrReqToDate & "' "
		Else
			'月度指定
			xSql = xSql & " AND ISNULL(WK_ｼﾌﾄ.年月日, WK_実績.年月日) BETWEEN "
			xSql = xSql & "            (CASE WHEN  M_社員.社員区分 = 0 Then '" & apstGatudoJ_FromDate & "' ELSE '" & apstGatudoP_FromDate & "' END)"
			xSql = xSql & "        AND (CASE WHEN  M_社員.社員区分 = 0 Then '" & apstGatudoJ_ToDate & "' ELSE '" & apstGatudoP_ToDate & "' END)"
		End If
		xSql = xSql & "   AND ABS(ISNULL(WK_ｼﾌﾄ.労働時間の合計,0) - ISNULL(WK_実績.応援省労働時間,0)) * 60 >= " & pWorkTimeDIff
		
		If apintReqJitudoTimeChoka = 1 And apintReqJitudoTimeHusoku = 1 Then
			'超過分・不足分をチェックの場合
			xSql = xSql & "   AND ((ISNULL(WK_実績.応援省労働時間,0) - ISNULL(WK_ｼﾌﾄ.労働時間の合計,0)) * 60  >= " & pWorkTimeDIff
			xSql = xSql & "   OR  (ISNULL(WK_ｼﾌﾄ.労働時間の合計,0) - ISNULL(WK_実績.応援省労働時間,0)) * 60  >= " & pWorkTimeDIff & ") "
		ElseIf apintReqJitudoTimeChoka = 1 Then
			'超過分をチェックの場合
			xSql = xSql & "   AND (ISNULL(WK_実績.応援省労働時間,0) - ISNULL(WK_ｼﾌﾄ.労働時間の合計,0)) * 60  >= " & pWorkTimeDIff
		ElseIf apintReqJitudoTimeHusoku = "1" Then
			'不足分をチェックの場合
			xSql = xSql & "   AND (ISNULL(WK_ｼﾌﾄ.労働時間の合計,0) - ISNULL(WK_実績.応援省労働時間,0)) * 60  >= " & pWorkTimeDIff
		End If 
		
	Case "2","3"
		'出退勤時間差異、差異有り
		
		'応援データが無く、差異が有る従業員データ(B_勤怠Fを元に取得)
		xSql = xSql & afMakeSql_Sai("1", pBudRet ,pSaiOn ,pSaiOut, pWorkTimeDIff)

		xSql = xSql & " UNION "

		'応援データが無く、差異が有る従業員データ(E_勤怠Fを元に取得)
		xSql = xSql & afMakeSql_Sai("2", pBudRet ,pSaiOn ,pSaiOut, pWorkTimeDIff)

		xSql = xSql & "      UNION "

		'応援データが有る従業員データ
		xSql = xSql & "      ( " 
		xSql = xSql & "       SELECT " 
		xSql = xSql & "              人員配置F1.企業CD " 
		xSql = xSql & "             ,人員配置F1.店舗CD " 
		xSql = xSql & "             ,人員配置F1.部署CD " 
		xSql = xSql & "             ,人員配置F1.社員CD " 
		xSql = xSql & "             ,人員配置F1.年月日 " 
		xSql = xSql & "             ,M_社員.社員区分 "
		xSql = xSql & "         FROM E_人員配置F 人員配置F1 WITH (NOLOCK)"
		xSql = xSql & "   INNER JOIN E_人員配置F 人員配置F2 WITH (NOLOCK)"
		xSql = xSql & "           ON 人員配置F1.企業CD = 人員配置F2.企業CD "
		xSql = xSql & "          AND 人員配置F1.社員CD = 人員配置F2.社員CD "
		xSql = xSql & "          AND 人員配置F1.年月日 = 人員配置F2.年月日 "
		xSql = xSql & "          AND ("
		xSql = xSql & "                  人員配置F1.店舗CD <> 人員配置F2.店舗CD "
		xSql = xSql & "               OR 人員配置F1.部署CD <> 人員配置F2.部署CD "
		xSql = xSql & "              )"	
		xSql = xSql & "    LEFT JOIN M_社員 WITH (NOLOCK)"
		xSql = xSql & "    ON "
		xSql = xSql & "           人員配置F1.企業CD = M_社員.企業CD "
		xSql = xSql & "       AND 人員配置F1.社員CD = M_社員.社員CD "
				
		xSql = xSql & "        UNION " 
        If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BEFORE_2018 Then
            '勤怠2018以前
		    xSql = xSql & "       SELECT " 
		    xSql = xSql & "              B_勤怠F.企業CD " 
		    xSql = xSql & "             ,B_勤怠F.店舗CD " 
		    xSql = xSql & "             ,B_勤怠F.部署CD " 
		    xSql = xSql & "             ,B_勤怠F.社員CD " 
		    xSql = xSql & "             ,B_勤怠F.年月日 " 
		    xSql = xSql & "             ,M_社員.社員区分 "
		    xSql = xSql & "         FROM B_勤怠F WITH (NOLOCK)"
		    xSql = xSql & "         INNER JOIN M_勤怠基本 WITH (NOLOCK) "
		    xSql = xSql & "           ON M_勤怠基本.企業CD = B_勤怠F.企業CD "
		    xSql = xSql & "           AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_BEFORE_2018
		    xSql = xSql & "    LEFT JOIN ( "
		    xSql = xSql & "              SELECT "
		    xSql = xSql & "                       企業CD "
		    xSql = xSql & "                      ,社員CD "
		    xSql = xSql & "                      ,年月日 "
		    xSql = xSql & "                 FROM B_応援F WITH (NOLOCK)"
		    xSql = xSql & "             GROUP BY 企業CD "
		    xSql = xSql & "                     ,社員CD "
		    xSql = xSql & "                     ,年月日 "
		    xSql = xSql & "              ) 応援F "
		    xSql = xSql & "           ON B_勤怠F.企業CD = 応援F.企業CD "
		    xSql = xSql & "          AND B_勤怠F.社員CD = 応援F.社員CD "
		    xSql = xSql & "          AND B_勤怠F.年月日 = 応援F.年月日 "
		    xSql = xSql & "    LEFT JOIN M_社員 WITH (NOLOCK)"
		    xSql = xSql & "    ON "
		    xSql = xSql & "           B_勤怠F.企業CD = M_社員.企業CD "
		    xSql = xSql & "       AND B_勤怠F.社員CD = M_社員.社員CD "
 		    xSql = xSql & "        WHERE 応援F.企業CD IS NOT NULL "
        End If
        If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Then
            xSql = xSql & "        UNION "
        End If
        If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then
            '勤怠2018移行済み
		    xSql = xSql & "       SELECT " 
		    xSql = xSql & "              B_勤怠実績F.企業CD " 
		    xSql = xSql & "             ,B_勤怠実績F.店舗CD " 
		    xSql = xSql & "             ,B_勤怠実績F.部署CD " 
		    xSql = xSql & "             ,B_勤怠実績F.社員CD " 
		    xSql = xSql & "             ,B_勤怠実績F.年月日 " 
		    xSql = xSql & "             ,M_社員.社員区分 "
		    xSql = xSql & "         FROM B_勤怠実績F WITH (NOLOCK)"
		    xSql = xSql & "         INNER JOIN M_勤怠基本 WITH (NOLOCK) "
		    xSql = xSql & "           ON M_勤怠基本.企業CD = B_勤怠実績F.企業CD "
		    xSql = xSql & "           AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_AFTER_2018
		    xSql = xSql & "    LEFT JOIN ( "
		    xSql = xSql & "              SELECT "
		    xSql = xSql & "                       企業CD "
		    xSql = xSql & "                      ,社員CD "
		    xSql = xSql & "                      ,年月日 "
		    xSql = xSql & "                 FROM B_応援実績F WITH (NOLOCK)"
		    xSql = xSql & "             GROUP BY 企業CD "
		    xSql = xSql & "                     ,社員CD "
		    xSql = xSql & "                     ,年月日 "
		    xSql = xSql & "              ) 応援F "
		    xSql = xSql & "           ON B_勤怠実績F.企業CD = 応援F.企業CD "
		    xSql = xSql & "          AND B_勤怠実績F.社員CD = 応援F.社員CD "
		    xSql = xSql & "          AND B_勤怠実績F.年月日 = 応援F.年月日 "
		    xSql = xSql & "    LEFT JOIN M_社員 WITH (NOLOCK)"
		    xSql = xSql & "    ON "
		    xSql = xSql & "           B_勤怠実績F.企業CD = M_社員.企業CD "
		    xSql = xSql & "       AND B_勤怠実績F.社員CD = M_社員.社員CD "
 		    xSql = xSql & "        WHERE 応援F.企業CD IS NOT NULL "
        End If
		xSql = xSql & "      ) " 
	Case Else
	End Select

	xSql = xSql & "            ) 差異対象 "
	xSql = xSql & "             ON 差異対象.企業CD = " & pTable & ".企業CD "
	xSql = xSql & "            AND 差異対象.店舗CD = " & pTable & ".店舗CD "
	xSql = xSql & "            AND 差異対象.部署CD = " & pTable & ".部署CD "
	xSql = xSql & "            AND 差異対象.社員CD = " & pTable & ".社員CD "
	xSql = xSql & "            AND 差異対象.年月日 = " & pTable & ".年月日 "

	afGetDIfferenceSql = xSql
	
End Function
%>

<%
Function afMakeSql_Sai(pMode ,pBudRet ,pSaiOn ,pSaiOut, pWorkTimeDIff)
'************************************************************************
'*  関数名　　: Function afMakeSql_Sai() 
'*  版数　　　: 001
'*  機能概要　: 出退勤時間差異、差異有りの場合のSQL作成
'*  引数　　　: pMode          : 【1:B_勤怠がメイン/2:E_勤怠がメイン】 
'*  引数　　　: pBudRet        : 予実検索
'*  　　　　　: pSaiOn         : 予実検索(差異対象)・出勤
'*  　　　　　: pSaiOut        : 予実検索(差異対象)・退勤
'*  　　　　　: pWorkTimeDIff  : 予実検索(分指定)
'*  戻り値　　: SQL文字列
'*  備考　　　:
'*  更新履歴　: Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*            : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*            : Rev 15.9.1 自動チェックツールの判定箇所を修正 by 力久
'*            : Rev 18.8.7 No.17_088 勤怠大改修PJ_2次（s-682） by 吉村み
'************************************************************************
Dim xSql
Dim xSaiSql				'予実検索(差異対象)用SQL
Dim xTmpKintaiF         '勤怠使用区分による参照テーブルのサブクエリ

	xTmpKintaiF = xTmpKintaiF & " ("
    If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BEFORE_2018 Then
        '勤怠2018以前
	    xTmpKintaiF = xTmpKintaiF & "   SELECT"
	    xTmpKintaiF = xTmpKintaiF & "     B_勤怠F.企業CD"
	    xTmpKintaiF = xTmpKintaiF & "     , B_勤怠F.店舗CD"
	    xTmpKintaiF = xTmpKintaiF & "     , B_勤怠F.部署CD"
	    xTmpKintaiF = xTmpKintaiF & "     , B_勤怠F.社員CD"
	    xTmpKintaiF = xTmpKintaiF & "     , B_勤怠F.年月日"
	    xTmpKintaiF = xTmpKintaiF & "     , B_勤怠F.出勤時間"
	    xTmpKintaiF = xTmpKintaiF & "     , B_勤怠F.退勤時間 "    
	    xTmpKintaiF = xTmpKintaiF & "     , B_勤怠F.休憩1開始時間"
	    xTmpKintaiF = xTmpKintaiF & "     , B_勤怠F.休憩1終了時間"
	    xTmpKintaiF = xTmpKintaiF & "     , B_勤怠F.休憩2開始時間"
	    xTmpKintaiF = xTmpKintaiF & "     , B_勤怠F.休憩2終了時間"
	    xTmpKintaiF = xTmpKintaiF & "     , B_勤怠F.休憩3開始時間"
	    xTmpKintaiF = xTmpKintaiF & "     , B_勤怠F.休憩3終了時間"
	    xTmpKintaiF = xTmpKintaiF & "     , B_勤怠F.勤務区分"
        xTmpKintaiF = xTmpKintaiF & "     , B_勤怠F.実労働時間"
	    xTmpKintaiF = xTmpKintaiF & "   FROM"
	    xTmpKintaiF = xTmpKintaiF & "     B_勤怠F WITH (NOLOCK)"
	    xTmpKintaiF = xTmpKintaiF & "     INNER JOIN M_勤怠基本 WITH (NOLOCK)"
	    xTmpKintaiF = xTmpKintaiF & "     ON M_勤怠基本.企業CD = B_勤怠F.企業CD"
	    xTmpKintaiF = xTmpKintaiF & "     AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_BEFORE_2018
    End If
    If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Then
        xTmpKintaiF = xTmpKintaiF & "   UNION"
    End If
    If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then
        '勤怠2018移行済み
	    xTmpKintaiF = xTmpKintaiF & "   SELECT"
	    xTmpKintaiF = xTmpKintaiF & "     B_勤怠実績F.企業CD"
	    xTmpKintaiF = xTmpKintaiF & "     , B_勤怠実績F.店舗CD"
	    xTmpKintaiF = xTmpKintaiF & "     , B_勤怠実績F.部署CD"
	    xTmpKintaiF = xTmpKintaiF & "     , B_勤怠実績F.社員CD"
	    xTmpKintaiF = xTmpKintaiF & "     , B_勤怠実績F.年月日"
	    xTmpKintaiF = xTmpKintaiF & "     , B_勤怠実績F.出勤時間"
	    xTmpKintaiF = xTmpKintaiF & "     , B_勤怠実績F.退勤時間  "   
	    xTmpKintaiF = xTmpKintaiF & "     , B_勤怠実績F.休憩1開始時間"
	    xTmpKintaiF = xTmpKintaiF & "     , B_勤怠実績F.休憩1終了時間"
	    xTmpKintaiF = xTmpKintaiF & "     , B_勤怠実績F.休憩2開始時間"
	    xTmpKintaiF = xTmpKintaiF & "     , B_勤怠実績F.休憩2終了時間"
	    xTmpKintaiF = xTmpKintaiF & "     , B_勤怠実績F.休憩3開始時間"
	    xTmpKintaiF = xTmpKintaiF & "     , B_勤怠実績F.休憩3終了時間"
	    xTmpKintaiF = xTmpKintaiF & "     , B_勤怠実績F.勤務区分"
        xTmpKintaiF = xTmpKintaiF & "     , B_勤怠実績F.実労働時間"
	    xTmpKintaiF = xTmpKintaiF & "   FROM"
	    xTmpKintaiF = xTmpKintaiF & "     B_勤怠実績F WITH (NOLOCK)"
	    xTmpKintaiF = xTmpKintaiF & "     INNER JOIN M_勤怠基本 WITH (NOLOCK)"
	    xTmpKintaiF = xTmpKintaiF & "     ON M_勤怠基本.企業CD = B_勤怠実績F.企業CD"
	    xTmpKintaiF = xTmpKintaiF & "     AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_AFTER_2018
    End If
	xTmpKintaiF = xTmpKintaiF & " )"


	xSql = xSql & "    SELECT "
	xSql = xSql & "           TBL_MAIN.企業CD "
	xSql = xSql & "          ,TBL_MAIN.店舗CD "
	xSql = xSql & "          ,TBL_MAIN.部署CD "
	xSql = xSql & "          ,TBL_MAIN.社員CD "
	xSql = xSql & "          ,TBL_MAIN.年月日 "
	xSql = xSql & "          , M_社員.社員区分 "
	If pMode = "1" Then
        xSql = xSql & "      FROM " & xTmpKintaiF & " AS TBL_MAIN"
        xSql = xSql & " LEFT JOIN E_勤怠F AS TBL_SUB WITH (NOLOCK)"
	Else
        xSql = xSql & "      FROM E_勤怠F AS TBL_MAIN WITH (NOLOCK)"
        xSql = xSql & " LEFT JOIN " & xTmpKintaiF & " AS TBL_SUB"
	End If
	xSql = xSql & "        ON TBL_MAIN.企業CD = TBL_SUB.企業CD "
	xSql = xSql & "       AND TBL_MAIN.社員CD = TBL_SUB.社員CD "
	xSql = xSql & "       AND TBL_MAIN.年月日 = TBL_SUB.年月日 "
	xSql = xSql & " LEFT JOIN ( "
    If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BEFORE_2018 Then
        '勤怠2018以前
	    xSql = xSql & "           SELECT "
	    xSql = xSql & "                   B_応援F.企業CD "
	    xSql = xSql & "                  ,社員CD "
	    xSql = xSql & "                  ,年月日 "
	    xSql = xSql & "                  ,SUM(B_応援F.実労働時間) AS 実労働時間 "
	    xSql = xSql & "              FROM B_応援F WITH (NOLOCK)"
	    xSql = xSql & "                INNER JOIN M_勤怠基本 WITH (NOLOCK)"
	    xSql = xSql & "                ON M_勤怠基本.企業CD = B_応援F.企業CD"
	    xSql = xSql & "                AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_BEFORE_2018
	    xSql = xSql & "         GROUP BY  B_応援F.企業CD "
	    xSql = xSql & "                  ,社員CD "
	    xSql = xSql & "                  ,年月日 "
    End If
    If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Then
        xSql = xSql & "   UNION"
    End If
    If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then
        '勤怠2018移行済み
	    xSql = xSql & "           SELECT "
	    xSql = xSql & "                   B_応援実績F.企業CD "
	    xSql = xSql & "                  ,社員CD "
	    xSql = xSql & "                  ,年月日 "
	    xSql = xSql & "                  ,SUM(B_応援実績F.実労働時間) AS 実労働時間 "
	    xSql = xSql & "              FROM B_応援実績F WITH (NOLOCK)"
	    xSql = xSql & "                INNER JOIN M_勤怠基本 WITH (NOLOCK)"
	    xSql = xSql & "                ON M_勤怠基本.企業CD = B_応援実績F.企業CD"
	    xSql = xSql & "                AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_AFTER_2018
	    xSql = xSql & "         GROUP BY  B_応援実績F.企業CD "
	    xSql = xSql & "                  ,社員CD "
	    xSql = xSql & "                  ,年月日 "
    End If
	xSql = xSql & "           ) 応援F "
	xSql = xSql & "        ON TBL_MAIN.企業CD = 応援F.企業CD "
	xSql = xSql & "       AND TBL_MAIN.社員CD = 応援F.社員CD "
	xSql = xSql & "       AND TBL_MAIN.年月日 = 応援F.年月日 "
	xSql = xSql & " LEFT JOIN VM_勤怠基本勤務区分設定 WITH (NOLOCK)"
	xSql = xSql & "        ON TBL_MAIN.企業CD   = VM_勤怠基本勤務区分設定.企業CD "
	xSql = xSql & "       AND TBL_MAIN.店舗CD   = VM_勤怠基本勤務区分設定.店舗CD "
	xSql = xSql & "       AND TBL_MAIN.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
	xSql = xSql & " LEFT JOIN M_社員 WITH (NOLOCK)"
	xSql = xSql & "        ON TBL_MAIN.企業CD = M_社員.企業CD "
	xSql = xSql & "       AND TBL_MAIN.社員CD = M_社員.社員CD "

	'本部・店舗ログイン時
	If apintFcKbn = 0 Then
		xSql = xSql & "     WHERE TBL_MAIN.企業CD = " & aplngKigyoCd
	Else
		xSql = xSql & "     WHERE RIGHT('00000000' + CONVERT(VARCHAR,TBL_MAIN.企業CD), 8) + RIGHT('0000' + CONVERT(VARCHAR,TBL_MAIN.店舗CD), 4) IN (" & apstrTempTenpoCd & ")"
	End If	

	If apintReqJoken = "0" And apintReqHyojiJoken <> "1" Then
		'日付指定
		xSql = xSql & " AND TBL_MAIN.年月日 = '" & apstrReqFromDate & "'"
	ElseIf apintReqJoken = "1"Then
		'期間指定
		xSql = xSql & " AND TBL_MAIN.年月日 BETWEEN '" & apstrReqFromDate & "' AND '" & apstrReqToDate & "' "
	Else
		'月度指定
		xSql = xSql & " AND TBL_MAIN.年月日 BETWEEN "
		xSql = xSql & "            (CASE WHEN  M_社員.社員区分 = 0 Then '" & apstGatudoJ_FromDate & "' ELSE '" & apstGatudoP_FromDate & "' END)"
		xSql = xSql & "        AND (CASE WHEN  M_社員.社員区分 = 0 Then '" & apstGatudoJ_ToDate & "' ELSE '" & apstGatudoP_ToDate & "' END)"
	End If

	xSql = xSql & "     AND NOT (   TBL_MAIN.勤務区分 = 2 "
	xSql = xSql & "              OR (    TBL_MAIN.実労働時間 <> 0 "
	xSql = xSql & "                  AND TBL_MAIN.実労働時間 = ISNULL(応援F.実労働時間,0) "
	xSql = xSql & "                 ) "
	xSql = xSql & "              OR (    TBL_MAIN.実労働時間 = 0 "
	xSql = xSql & "                  AND VM_勤怠基本勤務区分設定.種別 = 0 "
	xSql = xSql & "                 ) "
	xSql = xSql & "             ) "

	xSql = xSql & "     AND NOT ( "

	xSaiSql = ""
	If pBudRet = "2" Then
		'出退勤時間差異
		If pSaiOn = "1" Then
			'出勤
			xSaiSql = xSaiSql & " CASE "
			xSaiSql = xSaiSql & " WHEN    (TBL_MAIN.出勤時間 IS NULL AND TBL_SUB.出勤時間 IS NOT NULL) "
			xSaiSql = xSaiSql & "      OR (TBL_SUB.出勤時間 IS NULL AND TBL_MAIN.出勤時間 IS NOT NULL) THEN 1000 "
			xSaiSql = xSaiSql & " WHEN TBL_MAIN.出勤時間 IS NOT NULL AND TBL_SUB.出勤時間 IS NOT NULL THEN "
			xSaiSql = xSaiSql & "      CASE WHEN "
			xSaiSql = xSaiSql & "                ABS(DATEDIFF(MINUTE,TBL_MAIN.出勤時間,TBL_SUB.出勤時間)) < " & pWorkTimeDIff & " THEN 0 "
			xSaiSql = xSaiSql & "           ELSE 1000 "
			xSaiSql = xSaiSql & "      END "
			xSaiSql = xSaiSql & "  END "
		End If
		If pSaiOut = "1" Then
			'退勤
			If pSaiOn = "1" Then
				xSaiSql = xSaiSql & " + "
			End If
			xSaiSql = xSaiSql & " CASE "
			xSaiSql = xSaiSql & " WHEN    (TBL_MAIN.退勤時間 IS NULL AND TBL_SUB.退勤時間 IS NOT NULL) "
			xSaiSql = xSaiSql & "      OR (TBL_SUB.退勤時間 IS NULL AND TBL_MAIN.退勤時間 IS NOT NULL) THEN 1000 "
			xSaiSql = xSaiSql & " WHEN TBL_MAIN.退勤時間 IS NOT NULL AND TBL_SUB.退勤時間 IS NOT NULL THEN "
			xSaiSql = xSaiSql & "      CASE WHEN "
			xSaiSql = xSaiSql & "                ABS(DATEDIFF(MINUTE,TBL_MAIN.退勤時間,TBL_SUB.退勤時間)) < " & pWorkTimeDIff & " THEN 0 "
			xSaiSql = xSaiSql & "           ELSE 1000 "
			xSaiSql = xSaiSql & "      END "
			xSaiSql = xSaiSql & "  END "
		End If
		xSaiSql = xSaiSql & " < " & pWorkTimeDIff
	Else
		'差異有り
		xSaiSql = " TBL_MAIN.出勤時間 = ISNULL(TBL_SUB.出勤時間,'') "
		xSaiSql = xSaiSql & " AND TBL_MAIN.退勤時間      = ISNULL(TBL_SUB.退勤時間,'') "
		xSaiSql = xSaiSql & " AND TBL_MAIN.休憩1開始時間 = ISNULL(TBL_SUB.休憩1開始時間,'') "
		xSaiSql = xSaiSql & " AND TBL_MAIN.休憩1終了時間 = ISNULL(TBL_SUB.休憩1終了時間,'') "
		xSaiSql = xSaiSql & " AND TBL_MAIN.休憩2開始時間 = ISNULL(TBL_SUB.休憩2開始時間,'') "
		xSaiSql = xSaiSql & " AND TBL_MAIN.休憩2終了時間 = ISNULL(TBL_SUB.休憩2終了時間,'') "
		xSaiSql = xSaiSql & " AND TBL_MAIN.休憩3開始時間 = ISNULL(TBL_SUB.休憩3開始時間,'') "
		xSaiSql = xSaiSql & " AND TBL_MAIN.休憩3終了時間 = ISNULL(TBL_SUB.休憩3終了時間,'') "
		xSaiSql = xSaiSql & " AND TBL_MAIN.勤務区分      = ISNULL(TBL_SUB.勤務区分,-1) "

	End If

	xSql = xSql & xSaiSql & "      ) "

	xSql = xSql & "     AND EXISTS ( "
		
	xSql = xSql & "                 SELECT " 
	xSql = xSql & "                        人員配置F1.企業CD " 
	xSql = xSql & "                       ,人員配置F1.社員CD " 
	xSql = xSql & "                       ,人員配置F1.年月日 " 
	xSql = xSql & "                   FROM E_人員配置F 人員配置F1 WITH (NOLOCK)"
	xSql = xSql & "             INNER JOIN E_人員配置F 人員配置F2 WITH (NOLOCK)"
	xSql = xSql & "                     ON 人員配置F1.企業CD = 人員配置F2.企業CD "
	xSql = xSql & "                    AND 人員配置F1.社員CD = 人員配置F2.社員CD "
	xSql = xSql & "                    AND 人員配置F1.年月日 = 人員配置F2.年月日 "
	xSql = xSql & "                    AND 人員配置F1.店舗CD = 人員配置F2.店舗CD "
	xSql = xSql & "                    AND 人員配置F1.部署CD = 人員配置F2.部署CD "
		
	xSql = xSql & "                 UNION " 

	xSql = xSql & "                 SELECT " 
	xSql = xSql & "                        TMP_勤怠F.企業CD " 
	xSql = xSql & "                       ,TMP_勤怠F.社員CD " 
	xSql = xSql & "                       ,TMP_勤怠F.年月日 " 
	xSql = xSql & "                 FROM ( "
    If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BEFORE_2018 Then
        '勤怠2018以前
	    xSql = xSql & "                     SELECT " 
	    xSql = xSql & "                            B_勤怠F.企業CD " 
	    xSql = xSql & "                           ,B_勤怠F.社員CD " 
	    xSql = xSql & "                           ,B_勤怠F.年月日 "
	    xSql = xSql & "                           ,B_勤怠F.店舗CD "
        xSql = xSql & "                           ,B_勤怠F.勤務区分 "
        xSql = xSql & "                           ,B_勤怠F.実労働時間 "
        xSql = xSql & "                           ,応援F.実労働時間 AS 実労働時間_応援F"
	    xSql = xSql & "                       FROM B_勤怠F WITH (NOLOCK)"
	    xSql = xSql & "                       INNER JOIN M_勤怠基本 WITH (NOLOCK)"
        xSql = xSql & "                         ON M_勤怠基本.企業CD = B_勤怠F.企業CD"
        xSql = xSql & "                         AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_BEFORE_2018
        xSql = xSql & "                  LEFT JOIN ( "
	    xSql = xSql & "                            SELECT "
	    xSql = xSql & "                                    企業CD "
	    xSql = xSql & "                                   ,社員CD "
	    xSql = xSql & "                                   ,年月日 "
	    xSql = xSql & "                                   ,SUM(B_応援F.実労働時間) AS 実労働時間 "
	    xSql = xSql & "                               FROM B_応援F WITH (NOLOCK)"
	    xSql = xSql & "                           GROUP BY 企業CD "
	    xSql = xSql & "                                   ,社員CD "
	    xSql = xSql & "                                   ,年月日 "
	    xSql = xSql & "                            ) 応援F "
	    xSql = xSql & "                         ON B_勤怠F.企業CD = 応援F.企業CD "
	    xSql = xSql & "                        AND B_勤怠F.社員CD = 応援F.社員CD "
	    xSql = xSql & "                        AND B_勤怠F.年月日 = 応援F.年月日 "
    End If
    If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Then
        xSql = xSql & "                     UNION "
    End If
    If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then
        '勤怠2018移行済み
	    xSql = xSql & "                     SELECT " 
	    xSql = xSql & "                            B_勤怠実績F.企業CD " 
	    xSql = xSql & "                           ,B_勤怠実績F.社員CD " 
	    xSql = xSql & "                           ,B_勤怠実績F.年月日 " 
        xSql = xSql & "                           ,B_勤怠実績F.店舗CD "
        xSql = xSql & "                           ,B_勤怠実績F.勤務区分 "
        xSql = xSql & "                           ,B_勤怠実績F.実労働時間 "
        xSql = xSql & "                           ,応援F.実労働時間 AS 実労働時間_応援F"
	    xSql = xSql & "                       FROM B_勤怠実績F WITH (NOLOCK)"
	    xSql = xSql & "                       INNER JOIN M_勤怠基本 WITH (NOLOCK)"
        xSql = xSql & "                         ON M_勤怠基本.企業CD = B_勤怠実績F.企業CD"
        xSql = xSql & "                         AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_AFTER_2018
	    xSql = xSql & "                  LEFT JOIN ( "
	    xSql = xSql & "                            SELECT "
	    xSql = xSql & "                                    企業CD "
	    xSql = xSql & "                                   ,社員CD "
	    xSql = xSql & "                                   ,年月日 "
	    xSql = xSql & "                                   ,SUM(B_応援実績F.実労働時間) AS 実労働時間 "
	    xSql = xSql & "                               FROM B_応援実績F WITH (NOLOCK)"
	    xSql = xSql & "                           GROUP BY 企業CD "
	    xSql = xSql & "                                   ,社員CD "
	    xSql = xSql & "                                   ,年月日 "
	    xSql = xSql & "                            ) 応援F "
	    xSql = xSql & "                         ON B_勤怠実績F.企業CD = 応援F.企業CD "
	    xSql = xSql & "                        AND B_勤怠実績F.社員CD = 応援F.社員CD "
	    xSql = xSql & "                        AND B_勤怠実績F.年月日 = 応援F.年月日 "
    End If
    xSql = xSql & "                      ) AS TMP_勤怠F"
	xSql = xSql & "              LEFT JOIN VM_勤怠基本勤務区分設定 WITH (NOLOCK)"
	xSql = xSql & "                     ON TMP_勤怠F.企業CD   = VM_勤怠基本勤務区分設定.企業CD "
	xSql = xSql & "                    AND TMP_勤怠F.店舗CD   = VM_勤怠基本勤務区分設定.店舗CD "
	xSql = xSql & "                    AND TMP_勤怠F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
 	xSql = xSql & "                  WHERE 応援F.企業CD IS NULL "
   	xSql = xSql & "                    AND NOT (   TMP_勤怠F.勤務区分 = 2 "
	xSql = xSql & "                             OR (    TMP_勤怠F.実労働時間 <> 0 "
	xSql = xSql & "                                 AND TMP_勤怠F.実労働時間 = ISNULL(TMP_勤怠F.実労働時間_応援F,0) "
	xSql = xSql & "                                ) "
	xSql = xSql & "                             OR (    TMP_勤怠F.実労働時間 = 0 "
	xSql = xSql & "                                 AND VM_勤怠基本勤務区分設定.種別 = 0 "
	xSql = xSql & "                                ) "
	xSql = xSql & "                            ) "

	xSql = xSql & "                 ) "
	
	afMakeSql_Sai = xSql
	
End Function
%>

<%
Function afMakeWorkInsData()
'************************************************************************
'*  関数名      : Function afMakeWorkInsData()
'*  機能概要    : ﾜｰｸﾃｰﾌﾞﾙ登録用配列作成
'*  引数        : 無し
'*  戻り値      : True:正常,False:異常
'*  備考        : 
'*  更新履歴    : Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*              : Rev 13.11.29 出勤時間＆休憩開始時間一致時バグの対応 by 吉村
'*              : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*              : Rev15.9.1 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xIdx_Jyugyoin
Dim xIdx

Dim xKaisiTime				'勤怠開始時間(HHNN)(判断用)

Dim xSetFromTime			'出勤時間-開始時間 (HHNN)(配列セット用)
Dim xSetToTime				'退勤時間-開始時間 (HHNN)(配列セット用)
Dim xKFromTime1				'休憩1開始時間-開始時間 (HHNN)(配列セット用)
Dim xKToTime1				'休憩1終了時間-開始時間 (HHNN)(配列セット用)
Dim xKFromTime2				'休憩2開始時間-開始時間 (HHNN)(配列セット用)
Dim xKToTime2				'休憩2終了時間-開始時間 (HHNN)(配列セット用)
Dim xKFromTime3				'休憩3開始時間-開始時間 (HHNN)(配列セット用)
Dim xKToTime3				'休憩3終了時間-開始時間 (HHNN)(配列セット用)
Dim xCnt					'カウント同企業・店舗・社員が同じ場合カウントされる(同年月日、複数シフト有時用)
Dim xShIftJikanKei_Disp		'シフト時間計(表示用)
Dim xShIftJikanKei			'シフト時間計
Dim xTaisyoCnt
Dim xKarIfrom				'一時使用変数(From) apstrKintaifromTbl(xTaisyoCnt)を引数で渡し、関数の中でredimするとエラーとなるため
Dim xKariTo					'一時使用変数(To) apstrKintaiToTbl(xTaisyoCnt)を引数で渡し、関数の中でredimするとエラーとなるため

Dim xOenIndex
Dim xShiftDataSonyuSumIflg	'ﾚｽﾎﾟﾝｽのため一度trueとなった後ﾌﾞﾚｲｸするとexit Forする
Dim xOenDataSonyuSumIflg	'ﾚｽﾎﾟﾝｽのため一度trueとなった後ﾌﾞﾚｲｸするとexit Forする

Dim xTaisyoDate				'対象日(yyyy年mm月dd日(aaa)

'------- 出退勤差異あり　比較用----------
Dim xShiftSyukkin			'ｼﾌﾄ出勤時間
Dim xJissekiSyukkin			'実績出勤時間
Dim xShiftTaikin			'ｼﾌﾄ退勤時間
Dim xJissekiTaikin			'実績退勤時間

Dim xShiftComp				'ｼﾌﾄ比較用(出勤)
Dim xJissekiComp			'実績比較用(出勤)
Dim xShiftKbnComp			'ｼﾌﾄ区分(出勤/休暇)
Dim xJissekiKbnComp			'実績区分(出勤/休暇)
Dim xOenKbnComp				'応援区分(出勤/休暇)
'------- 出退勤差異あり　比較用----------

Dim xSaiInsFlg				'差異対象登録フラグ

Dim xInsTaisyoFlg			'登録対象フラグ(True：登録/False：登録しない)
Dim xFirstKintaiIdx			'勤怠ﾃﾞｰﾀ最初のﾏｯﾁﾝｸﾞﾋｯﾄｲﾝﾃﾞｯｸｽ

Dim xTaishoKikan
Dim xKintaiKihonCnt			'勤怠基本データ数
Dim xKintaiKihonTbl()		'勤怠基本データ(8:日付切替時刻、9:日付切替区分)
Dim xSysDate_Format
Dim xTenIdx
Dim xKeepSyainCD			'社員CD
Dim xSumChakuchiYosoku      '着地予測

	afMakeWorkInsData = false
	
	For xIdx_Jyugyoin = 0 To Ubound(apstrJyugyoinData,2)
		Redim apstrInsData(115, 0)
		'比較ﾁｪｯｸ用変数ｸﾘｱ
		xShiftKbnComp = ""
		xJissekiKbnComp = ""
		xOenKbnComp = ""
		xShiftComp = ""
		xJissekiComp = ""
		xShiftSyukkin = ""
		xJissekiSyukkin = ""
		xShiftTaikin = ""
		xJissekiTaikin = ""
		
		'勤怠基本マスタが存在しない(VM_店舗別勤怠設定.開始時間が存在しない)
		If apstrJyugyoinData(9, xIdx_Jyugyoin) = "" Then
			asEditError(5)
			Exit Function
		End If
		xKaisiTime = Right("0000" & CLng(Left(CStr(apstrJyugyoinData(9, xIdx_Jyugyoin)),2)) * 100,4)
		
		apstrInsData(0,0) = apstrSessionID                       'SESSIONID
		apstrInsData(1,0) = apstrSysDate                         '作成日時
		xTaisyoDate = left(apstrJyugyoinData(4,xIdx_Jyugyoin),4) & "年" & mid(apstrJyugyoinData(4,xIdx_Jyugyoin),6,2) & "月" & right(apstrJyugyoinData(4,xIdx_Jyugyoin),2) & "日" & _
					 " (" & Format(apstrJyugyoinData(4,xIdx_Jyugyoin),"aaa") & ")"
		apstrInsData(2,0) = xTaisyoDate   '対象日
		
		apstrInsData(3,0) = apstrJyugyoinData(0,xIdx_Jyugyoin)	 '企業CD
		apstrInsData(4,0) = apstrJyugyoinData(14,xIdx_Jyugyoin)	 '企業CDL
		apstrInsData(5,0) = apstrJyugyoinData(15,xIdx_Jyugyoin)	 '企業名称L
		apstrInsData(6,0) = apstrJyugyoinData(1,xIdx_Jyugyoin)   '店舗CD
		apstrInsData(7,0) = apstrJyugyoinData(7,xIdx_Jyugyoin)   '店舗名称
		apstrInsData(8,0) = apstrJyugyoinData(1,xIdx_Jyugyoin)   '所属店舗CD
		apstrInsData(9,0) = apstrJyugyoinData(7,xIdx_Jyugyoin)   '所属店舗名称
		apstrInsData(10,0) = apstrJyugyoinData(16,xIdx_Jyugyoin) '企業名称R
		apstrInsData(11,0) = apstrJyugyoinData(2,xIdx_Jyugyoin)  '部署CD
		apstrInsData(12,0) = apstrJyugyoinData(8,xIdx_Jyugyoin)  '部署名称
		apstrInsData(13,0) = apstrJyugyoinData(2,xIdx_Jyugyoin)  '所属部署CD
		apstrInsData(14,0) = apstrJyugyoinData(8,xIdx_Jyugyoin)  '所属部署名称
		apstrInsData(15,0) = apstrJyugyoinData(3,xIdx_Jyugyoin)  '社員CD
		apstrInsData(16,0) = apstrJyugyoinData(5,xIdx_Jyugyoin)  '社員名称
		apstrInsData(17,0) = Replace(apstrJyugyoinData(4,xIdx_Jyugyoin),"/","")  '年月日
		apstrInsData(63,0) = CLng(Left(apstrJyugyoinData(9,xIdx_Jyugyoin),2))	 '開始時間
		apstrInsData(112,0) =  ""	 '曜日
		apstrInsData(113,0) =  0     '祝祭日ﾌﾗｸﾞ
		apstrInsData(114,0) =  0     '対象期間ﾞ
		apstrInsData(115,0) =  0     '応援表示ﾌﾗｸﾞﾞ
		
		'勤怠基本マスタ取得
		If Not(afGetKintaiKihon(apstrJyugyoinData(0,xIdx_Jyugyoin), apstrJyugyoinData(1,xIdx_Jyugyoin), xKintaiKihonCnt, xKintaiKihonTbl)) Then
			Exit Function
		End If

		'社員CD・着地予測初期値設定
		xKeepSyainCD = 0
		xSumChakuchiYosoku = 0
		
		'■本日日付を取得（※日付切替区分対応） 
	    If xKintaiKihonTbl(8,0) = "00:00" Then
	        xSysDate_Format = Format(apstrSysDate,"YYYYMMDD")
	    Else        
	        If xKintaiKihonTbl(9,0) = "0" Then
	            If Format(apstrSysDate,"HH:NN") < xKintaiKihonTbl(8,0) Then
	                xSysDate_Format = Format(DateAdd("d", -1, apstrSysDate),"YYYYMMDD")
	            Else                
	                xSysDate_Format = Format(apstrSysDate,"YYYYMMDD")
	            End If            
	        Else
	            If Format(apstrSysDate,"HH:NN") < xKintaiKihonTbl(8,0) Then
	                xSysDate_Format = Format(apstrSysDate,"YYYYMMDD")
	            Else
	                xSysDate_Format = Format(DateAdd("d", 1, apstrSysDate),"YYYYMMDD")
	            End If            
	        End If    
	    End If
		
		If apstrJyugyoinData(6,xIdx_Jyugyoin) <> "" Then
		'社員区分
			apstrInsData(18,0) = apstrJyugyoinData(6,xIdx_Jyugyoin)
		Else
			apstrInsData(18,0) = -1	'データはあるがM_社員にいない人対応のため 並び順も旧プログラムと合わせるため -1 としている
		End If

		'シフトデータが存在する場合(ｼﾌﾄﾃﾞｰﾀﾌﾗｸﾞが"1")
		If apstrJyugyoinData(10, xIdx_Jyugyoin) = "1" Then
			xSetFromTime = ""
			xSetToTime = ""

			'企業・店舗・社員が同じ場合のカウンタクリア
			xCnt = 0
			xShiftJikanKei = 0
			xShIftJikanKei_Disp = 0
			xShiftDataSonyuSumIflg = false
			
			For xIdx = 0 To Ubound(apstrShiftData,2)
				'企業・店舗・部署・社員・年月日が一致した場合
				If CLng(apstrShiftData(0,xIdx)) = CLng(apstrJyugyoinData(0,xIdx_Jyugyoin)) And _
				   CLng(apstrShiftData(1,xIdx)) = CLng(apstrJyugyoinData(1,xIdx_Jyugyoin)) And _
				   CLng(apstrShiftData(2,xIdx)) = CLng(apstrJyugyoinData(2,xIdx_Jyugyoin)) And _
				   CLng(apstrShiftData(3,xIdx)) = CLng(apstrJyugyoinData(3,xIdx_Jyugyoin)) And _
				   CStr(apstrShiftData(4,xIdx)) = CStr(apstrJyugyoinData(4,xIdx_Jyugyoin)) Then
					
					'ｼﾌﾄ勤務区分
					apstrInsData(19,0) = apstrShiftData(5,xIdx)
					'ｼﾌﾄ勤務区分名称
					apstrInsData(21,0) = apstrShiftData(11,xIdx)
					'ｼﾌﾄ区分(出勤/休暇)
					xShiftKbnComp = apstrShiftData(10,xIdx)
					
					'勤怠データが存在しない場合のみ店舗、部署を設定する(勤怠ﾃﾞｰﾀﾌﾗｸﾞが"1")
					'If apstrJyugyoinData(11, xIdx_Jyugyoin) <> "1" Then
						'所属店舗CD
						apstrInsData(8,0) = apstrShiftData(12,xIdx)
						'所属店舗名称 
						apstrInsData(9,0) = apstrShiftData(14,xIdx)
						'所属部署CD
						apstrInsData(13,0) = apstrShiftData(13,xIdx)
						'所属部署名称 
						apstrInsData(14,0) = apstrShiftData(15,xIdx)
					'End If
					
					'値セット
					If CStr(apstrShiftData(6,xIdx)) <> "" Then
						xSetFromTime = afGetTime(apstrShiftData(6,xIdx),xKaisiTime,true)
					End If
					If CStr(apstrShiftData(7,xIdx)) <> "" Then
						xSetToTime = afGetTime(apstrShiftData(7,xIdx),xKaisiTime,false)
					End If
					
					'差異比較のために時間を取得しておく
					If xShiftDataSonyuSumIflg = false Then
						'ｼﾌﾄ出勤時間
						xShiftSyukkin = apstrShiftData(6,xIdx)
					End If
					'ｼﾌﾄ退勤時間
					xShiftTaikin = apstrShiftData(7,xIdx)
					
					'ｼﾌﾄ出勤時間1 ,ｼﾌﾄ退勤時間1
					If xSetToTime <> "" And xSetFromTime <> "" Then
						If xSetFromTime < xSetToTime Then
							If xCnt > 8 Then
								apstrInsData(59,0) = 1 '表示不可
							Else
								apstrInsData(23 + xCnt*4,0) = xSetFromTime
								apstrInsData(24 + xCnt*4,0) = xSetToTime
							End If
						Else
							If xCnt > 8 Then
								apstrInsData(59,0) = 1 '表示不可
							Else
								apstrInsData(23 + xCnt*4,0) = xSetFromTime
								apstrInsData(24 + xCnt*4,0) = afGetTime(xKaisiTime,xKaisiTime,false)
							End If
							
							xCnt = xCnt + 1
							If xCnt > 8 Then
								apstrInsData(59,0) = 1 '表示不可
							Else
								apstrInsData(23 + xCnt*4,0) = afGetTime(xKaisiTime,xKaisiTime,true)
								apstrInsData(24 + xCnt*4,0) = xSetToTime
							End If
						End If
							
						'シフト時間集計(表示不可の場合は加算を行わない)
						'               ⇒表示不可の場合も加算を行うように仕様変更
						xShiftJikanKei = xShiftJikanKei + CCur(apstrShiftData(8,xIdx))
						'If xCnt <= 8 Then
							xShIftJikanKei_Disp = xShIftJikanKei_Disp + CCur(apstrShiftData(8,xIdx))
						'End If
						xCnt = xCnt + 1
						xShiftDataSonyuSumIflg = true
						
					Else
						If xShiftDataSonyuSumIflg = true Then
							'次の従業員へ
							Exit For
						End If
					End If
				End If
			Next
			
			If apstrInsData(59,0) = 1 Then
				For xCnt = 0 To 8
					apstrInsData(23 + xCnt*4,0) = 0
					apstrInsData(24 + xCnt*4,0) = 0
				Next
			End If
			
			'ｼﾌﾄ時間
			apstrInsData(61,0) = CCur(xShIftJikanKei_Disp)
		End If
		
		'配列ｸﾘｱ
		Redim apstrKintaifromTbl(0)
		Redim apstrKintaiToTbl(0)
		Redim apstrKintaiDelTbl(0)
		Redim apstrKintaiSortFromTbl(0)
		Redim apstrKintaiSortToTbl(0)
		apstrKintaiDelIndex = 0
		xFirstKintaiIdx = false
		
		'勤怠データが存在する場合(勤怠ﾃﾞｰﾀﾌﾗｸﾞが"1")
		If apstrJyugyoinData(11, xIdx_Jyugyoin) = "1" Then
			xSetFromTime = ""
			xSetToTime = ""
			
			'企業・店舗・社員が同じ場合のカウンタクリア
			xCnt = 0
			
			If apblnConst_DebugMode Then
				For xIdx = 0 To UBound(apstrKintaiData, 2)
					Call csOutputLogDebug("afMakeWorkInsData(crw.asp)", "apstrKintaiData(企業CD   , " & xIdx & ")=" & apstrKintaiData(0, xIdx), apblnConst_DebugMode)
					Call csOutputLogDebug("afMakeWorkInsData(crw.asp)", "apstrKintaiData(店舗CD   , " & xIdx & ")=" & apstrKintaiData(1, xIdx), apblnConst_DebugMode)
					Call csOutputLogDebug("afMakeWorkInsData(crw.asp)", "apstrKintaiData(部署CD   , " & xIdx & ")=" & apstrKintaiData(2, xIdx), apblnConst_DebugMode)
					Call csOutputLogDebug("afMakeWorkInsData(crw.asp)", "apstrKintaiData(社員CD   , " & xIdx & ")=" & apstrKintaiData(3, xIdx), apblnConst_DebugMode)
					Call csOutputLogDebug("afMakeWorkInsData(crw.asp)", "apstrKintaiData(年月日   , " & xIdx & ")=" & apstrKintaiData(4, xIdx), apblnConst_DebugMode)
					Call csOutputLogDebug("afMakeWorkInsData(crw.asp)", "apstrKintaiData(出勤時間 , " & xIdx & ")=" & apstrKintaiData(5, xIdx), apblnConst_DebugMode)
					Call csOutputLogDebug("afMakeWorkInsData(crw.asp)", "apstrKintaiData(退勤時間 , " & xIdx & ")=" & apstrKintaiData(6, xIdx), apblnConst_DebugMode)
					Call csOutputLogDebug("afMakeWorkInsData(crw.asp)", "apstrKintaiData(休憩1開始, " & xIdx & ")=" & apstrKintaiData(7, xIdx), apblnConst_DebugMode)
					Call csOutputLogDebug("afMakeWorkInsData(crw.asp)", "apstrKintaiData(休憩1終了, " & xIdx & ")=" & apstrKintaiData(8, xIdx), apblnConst_DebugMode)
					Call csOutputLogDebug("afMakeWorkInsData(crw.asp)", "apstrKintaiData(休憩2開始, " & xIdx & ")=" & apstrKintaiData(9, xIdx), apblnConst_DebugMode)
					Call csOutputLogDebug("afMakeWorkInsData(crw.asp)", "apstrKintaiData(休憩2終了, " & xIdx & ")=" & apstrKintaiData(10, xIdx), apblnConst_DebugMode)
					Call csOutputLogDebug("afMakeWorkInsData(crw.asp)", "apstrKintaiData(休憩3開始, " & xIdx & ")=" & apstrKintaiData(11, xIdx), apblnConst_DebugMode)
					Call csOutputLogDebug("afMakeWorkInsData(crw.asp)", "apstrKintaiData(休憩3終了, " & xIdx & ")=" & apstrKintaiData(12, xIdx), apblnConst_DebugMode)
				Next
			End If
			
			For xIdx = 0 To Ubound(apstrKintaiData,2)
				'企業・店舗・部署・社員・年月日が一致した場合
				If CLng(apstrKintaiData(0,xIdx)) = CLng(apstrJyugyoinData(0,xIdx_Jyugyoin)) And _
				   CLng(apstrKintaiData(1,xIdx)) = CLng(apstrJyugyoinData(1,xIdx_Jyugyoin)) And _
				   CLng(apstrKintaiData(2,xIdx)) = CLng(apstrJyugyoinData(2,xIdx_Jyugyoin)) And _
				   CLng(apstrKintaiData(3,xIdx)) = CLng(apstrJyugyoinData(3,xIdx_Jyugyoin)) And _
				   CStr(apstrKintaiData(4,xIdx)) = CStr(apstrJyugyoinData(4,xIdx_Jyugyoin)) Then
					
					'所属店舗CD
					apstrInsData(8,0) = apstrKintaiData(1,xIdx) 
					'所属店舗名称 
					apstrInsData(9,0) = apstrKintaiData(16,xIdx)
					'勤務区分
					apstrInsData(20,0) = apstrKintaiData(13,xIdx)
					'勤務区分名称
					apstrInsData(22,0) = apstrKintaiData(15,xIdx)
					'所属部署CD
					apstrInsData(13,0) = apstrKintaiData(2,xIdx)
					'所属部署名称 
					apstrInsData(14,0) = apstrKintaiData(17,xIdx)
					'実績区分(出勤/休暇)
					xJissekiKbnComp = apstrKintaiData(14,xIdx)
					
					'値セット
					'出退勤時間
					If apstrKintaiData(5,xIdx) <> "" Then
						xSetFromTime = afGetTime(apstrKintaiData(5,xIdx),xKaisiTime,true)
					End If
					If apstrKintaiData(6,xIdx) <> "" Then
						xSetToTime = afGetTime(apstrKintaiData(6,xIdx),xKaisiTime,false)
					End If
					
					'差異比較のために時間を取得しておく
					If xFirstKintaiIdx = false Then
						'実績出勤時間
						xJissekiSyukkin = apstrKintaiData(5,xIdx)
						xFirstKintaiIdx = true
					End If
					'実績退勤時間
					xJissekiTaikin = apstrKintaiData(6,xIdx)
					
					'休憩1時間
					If apstrKintaiData(7,xIdx) <> "" Then
						xKFromTime1 = afGetTime(apstrKintaiData(7,xIdx),xKaisiTime,true)
						xKToTime1 = afGetTime(apstrKintaiData(8,xIdx),xKaisiTime,false)
					Else
						xKFromTime1 = ""
						xKToTime1 = ""
					End If
					'休憩2時間
					If apstrKintaiData(9,xIdx) <> "" Then
						xKFromTime2 = afGetTime(apstrKintaiData(9,xIdx),xKaisiTime,true)
						xKToTime2 = afGetTime(apstrKintaiData(10,xIdx),xKaisiTime,false)
					Else
						xKFromTime2 = ""
						xKToTime2 = ""
					End If
					'休憩3時間
					If apstrKintaiData(11,xIdx) <> "" Then
						xKFromTime3 = afGetTime(apstrKintaiData(11,xIdx),xKaisiTime,true)
						xKToTime3 = afGetTime(apstrKintaiData(12,xIdx),xKaisiTime,false)
					Else
						xKFromTime3 = ""
						xKToTime3 = ""
					End If
					If apblnConst_DebugMode Then
						Call csOutputLogDebug("afMakeWorkInsData(crw.asp)", "xSetFromTime=" & xSetFromTime, apblnConst_DebugMode)
						Call csOutputLogDebug("afMakeWorkInsData(crw.asp)", "xSetToTime  =" & xSetToTime, apblnConst_DebugMode)
						Call csOutputLogDebug("afMakeWorkInsData(crw.asp)", "xKFromTime1 =" & xKFromTime1, apblnConst_DebugMode)
						Call csOutputLogDebug("afMakeWorkInsData(crw.asp)", "xKToTime1   =" & xKToTime1, apblnConst_DebugMode)
						Call csOutputLogDebug("afMakeWorkInsData(crw.asp)", "xKFromTime2 =" & xKFromTime2, apblnConst_DebugMode)
						Call csOutputLogDebug("afMakeWorkInsData(crw.asp)", "xKToTime2   =" & xKToTime2, apblnConst_DebugMode)
						Call csOutputLogDebug("afMakeWorkInsData(crw.asp)", "xKFromTime3 =" & xKFromTime3, apblnConst_DebugMode)
						Call csOutputLogDebug("afMakeWorkInsData(crw.asp)", "xKToTime3   =" & xKToTime3, apblnConst_DebugMode)
						Call csOutputLogDebug("afMakeWorkInsData(crw.asp)", "xCnt        =" & xCnt, apblnConst_DebugMode)
					End If
					
					'出勤時間～休憩1開始、休憩1終了～休憩2開始、休憩2終了～休憩3開始、休憩3終了～退勤時間
					'となるように、「apstrKintaifromTbl」「apstrKintaiToTbl」に設定。
					'日またぎも考慮。
					'（※既存のソートロジックがダメダメだったので新規ロジックで実装しなおし）
					Call asSetKintaiTime_NewLogic(xSetFromTime, xSetToTime, xKFromTime1, xKToTime1, xKFromTime2, xKToTime2, xKFromTime3, xKToTime3, xCnt)
					
				'---勤怠削除ﾃﾞｰﾀ(応援ﾃﾞｰﾀ)(始)---
					'勤怠データ削除対象(勤怠ﾃﾞｰﾀ削除ﾌﾗｸﾞが"1")
					If apstrJyugyoinData(13, xIdx_Jyugyoin) = "1" Then
						xOenDataSonyuSumIflg = false
						For xOenIndex = 0 To Ubound(apstrOuEndata, 2)
							If CLng(apstrOuEndata(0,xOenIndex)) = CLng(apstrJyugyoinData(0,xIdx_Jyugyoin)) And _
							   CLng(apstrOuEndata(3,xOenIndex)) = CLng(apstrJyugyoinData(3,xIdx_Jyugyoin)) And _
							   CStr(apstrOuEndata(4,xOenIndex)) = CStr(apstrJyugyoinData(4,xIdx_Jyugyoin)) Then
							  	
								xSetFromTime = afGetTime(apstrOuEndata(5,xOenIndex),xKaisiTime,true)
								xSetToTime = afGetTime(apstrOuEndata(6,xOenIndex),xKaisiTime,false)
								
								If xSetFromTime <= xSetToTime Then
									call afSeToEndelData(xSetFromTime,xSetToTime,xCnt)
								Else
								'応援ﾃﾞｰﾀが日またぎの場合 応援ﾃﾞｰﾀ開始～24 ,0～応援ﾃﾞｰﾀ終了 二つのｲﾒｰｼﾞで分別
									call afSeToEndelData(xSetFromTime,"2400",xCnt)
									
									call afSeToEndelData("0000",xSetToTime,xCnt)
								End If
								xOenDataSonyuSumIflg = true
							Else
								If xOenDataSonyuSumIflg = true Then
									Exit For
								End If
							End If
						Next
					End If
				'---応援ﾃﾞｰﾀ(終)---
					'次の従業員へ
					Exit For
				End If
			Next
			'差異チェック有時　
			If apstrReqBudRet <> "0" Then
				If xJissekiSyukkin <> "" And  xJissekiTaikin <> "" Then
					'勤怠ﾃﾞｰﾀ配列並び替え
					Call afGetKintaiSortData
				End If
			End If
			
			If xJissekiSyukkin <> "" And  xJissekiTaikin <> "" Then
				'apstrInsDataに勤怠登録ﾃﾞｰﾀをｾｯﾄする
				Call afSetKintaiDataToapstrInsData()
			End If
		End If
		
		
		'応援ﾃﾞｰﾀ
		If apstrJyugyoinData(12,xIdx_Jyugyoin) = "1" Then
			xCnt = 0
			xOenDataSonyuSumIflg = false
			
			'配列：apstrOuEndata
			For xIdx = 0 To Ubound(apstrOuEndata, 2)
				
				'企業・店舗・部署・社員・年月日が一致した場合
				If CLng(apstrOuEndata(0,xIdx)) = CLng(apstrJyugyoinData(0,xIdx_Jyugyoin)) And _
				   CLng(apstrOuEndata(1,xIdx)) = CLng(apstrJyugyoinData(1,xIdx_Jyugyoin)) And _
				   CLng(apstrOuEndata(2,xIdx)) = CLng(apstrJyugyoinData(2,xIdx_Jyugyoin)) And _
				   CLng(apstrOuEndata(3,xIdx)) = CLng(apstrJyugyoinData(3,xIdx_Jyugyoin)) And _
				   CStr(apstrOuEndata(4,xIdx)) = CStr(apstrJyugyoinData(4,xIdx_Jyugyoin)) Then
					
					'店舗CD
					apstrInsData(8,0) = apstrOuEndata(16,xIdx) 
					'店舗名称 
					apstrInsData(9,0) = apstrOuEndata(18,xIdx)
					'勤務区分
					apstrInsData(20,0) = apstrOuEndata(13,xIdx)
					'勤務区分名称
					apstrInsData(22,0) = apstrOuEndata(15,xIdx)
					'所属部署CD
					apstrInsData(13,0) = apstrOuEndata(17,xIdx)
					'所属部署名称 
					apstrInsData(14,0) = apstrOuEndata(19,xIdx)
					'応援区分(出勤/休暇)
					xOenKbnComp  = apstrOuEndata(14,xIdx)
					
					'値セット
					If apstrOuEndata(5,xIdx) <> "" Then
						xSetFromTime = afGetTime(apstrOuEndata(5,xIdx),xKaisiTime,true)
					End If
					If apstrOuEndata(6,xIdx) <> "" Then
						xSetToTime = afGetTime(apstrOuEndata(6,xIdx),xKaisiTime,false)
					End If
					
					'差異比較のために時間を取得しておく(応援のみの場合)
					If apstrJyugyoinData(11, xIdx_Jyugyoin) <> "1" Then
						If xOenDataSonyuSumIflg = false Then
							'実績出勤時間
							xJissekiSyukkin = apstrOuEndata(5,xIdx)
						End If
					End If
					'実績退勤時間
					xJissekiTaikin = apstrOuEndata(6,xIdx)
					
					'応援出勤時間1 ,応援退勤時間1
					If xSetFromTime < xSetToTime Then
					'	If xCnt > 8 Then
					'		apstrInsData(60,0) = 1 '表示不可
					'	Else
							Redim Preserve apstrKintaifromTbl(xCnt)
							Redim Preserve apstrKintaiToTbl(xCnt)
							apstrKintaifromTbl(xCnt) = xSetFromTime
							apstrKintaiToTbl(xCnt) = xSetToTime
					'	End If
					Else
					'	If xCnt > 8 Then
					'		apstrInsData(60,0) = 1 '表示不可
					'	Else
							Redim Preserve apstrKintaifromTbl(xCnt)
							Redim Preserve apstrKintaiToTbl(xCnt)
							apstrKintaifromTbl(xCnt) = xSetFromTime
							apstrKintaiToTbl(xCnt) = afGetTime(xKaisiTime,xKaisiTime,false)
					'	End If
						
						xCnt = xCnt + 1
					'	If xCnt > 8 Then
					'		apstrInsData(60,0) = 1 '表示不可
					'	Else
							Redim Preserve apstrKintaifromTbl(xCnt)
							Redim Preserve apstrKintaiToTbl(xCnt)
							apstrKintaifromTbl(xCnt) = afGetTime(xKaisiTime,xKaisiTime,true)
							apstrKintaiToTbl(xCnt) = xSetToTime
					'	End If
					End If
					
					'応援時間集計
					xCnt = xCnt +1
					xOenDataSonyuSumIflg = true
				Else
					If xOenDataSonyuSumIflg = true Then
						Exit For
					End If
				End If
			Next
			
			'xCnt最後に余計に足しているので -1
			If xCnt > 0 Then
				xCnt = xCnt -1
			End If
			
			
		'休憩時間排除
			xOenDataSonyuSumIflg = false
			'配列：apstrOuEndata
			For xIdx = 0 To Ubound(apstrOuEndata, 2)
				
				'企業・店舗・部署・社員が一致した場合
				If CLng(apstrOuEndata(0,xIdx)) = CLng(apstrJyugyoinData(0,xIdx_Jyugyoin)) And _
				   CLng(apstrOuEndata(1,xIdx)) = CLng(apstrJyugyoinData(1,xIdx_Jyugyoin)) And _
				   CLng(apstrOuEndata(2,xIdx)) = CLng(apstrJyugyoinData(2,xIdx_Jyugyoin)) And _
				   CLng(apstrOuEndata(3,xIdx)) = CLng(apstrJyugyoinData(3,xIdx_Jyugyoin)) And _
				   CStr(apstrOuEndata(4,xIdx)) = CStr(apstrJyugyoinData(4,xIdx_Jyugyoin)) Then
					
					'休憩1時間
					If apstrOuEndata(7,xIdx) <> "" Then
						xKFromTime1 = afGetTime(apstrOuEndata(7,xIdx),xKaisiTime,true)
						xKToTime1 = afGetTime(apstrOuEndata(8,xIdx),xKaisiTime,false)
					Else
						xKFromTime1 = ""
						xKToTime1 = ""
					End If
					'休憩2時間		
					If apstrOuEndata(9,xIdx) <> "" Then
						xKFromTime2 = afGetTime(apstrOuEndata(9,xIdx),xKaisiTime,true)
						xKToTime2 = afGetTime(apstrOuEndata(10,xIdx),xKaisiTime,false)
					Else
						xKFromTime2 = ""
						xKToTime2 = ""
					End If
					'休憩3時間
					If apstrOuEndata(11,xIdx) <> "" Then
						xKFromTime3 = afGetTime(apstrOuEndata(11,xIdx),xKaisiTime,true)
						xKToTime3 = afGetTime(apstrOuEndata(12,xIdx),xKaisiTime,false)
					Else
						xKFromTime3 = ""
						xKToTime3 = ""
					End If
							
					xTaisyoCnt = 0
					
				'---休憩1処理(始)---
					If xKFromTime1 <> "" Then
						If xKFromTime1 <= xKToTime1 Then
							Call afSeToenDelData(xKFromTime1,xKToTime1,xCnt)
						Else
						'休憩1が日またぎの場合 休憩1開始～24 ,0～休憩1終了 二つのｲﾒｰｼﾞで分別
							'休憩1開始部分
							Call afSeToenDelData(xKFromTime1,"2400",xCnt)
							'休憩1終了部分
							Call afSeToenDelData("0000",xKToTime1,xCnt)
						End If
					End If
				'---休憩1処理(終)---
					
				'---休憩2処理(始)---
					If xKFromTime2 <> "" Then
						If xKFromTime2 <= xKToTime2 Then
							Call afSeToenDelData(xKFromTime2,xKToTime2,xCnt)
						Else
						'休憩2が日またぎの場合 休憩2開始～24 ,0～休憩2終了 二つのｲﾒｰｼﾞで分別
							'休憩2開始部分
							Call afSeToenDelData(xKFromTime2,"2400",xCnt)
							'休憩2終了部分
							Call afSeToenDelData("0000",xKToTime2,xCnt)
						End If
					End If
				'---休憩2処理(終)---
					
				'---休憩3処理(始)---
					If xKFromTime3 <> "" Then
						If xKFromTime3 <= xKToTime3 Then
							Call afSeToenDelData(xKFromTime3,xKToTime3,xCnt)
						Else
						'休憩3が日またぎの場合 休憩3開始～24 ,0～休憩3終了 二つのｲﾒｰｼﾞで分別
							'休憩3開始部分
							Call afSeToenDelData(xKFromTime3,"2400",xCnt)
							'休憩3終了部分
							Call afSeToenDelData("0000",xKToTime3,xCnt)
						End If
					End If
				'---休憩3処理(終)---
				
				Else
					If xOenDataSonyuSumIflg = true Then
						Exit For
					End If
				End If
			Next
			
			'差異チェック有時　
			If apstrReqBudRet <> "0" Then
				'勤怠ﾃﾞｰﾀ配列並び替え
				Call afGetKintaiSortData
			End If
			
			'apstrInsDataに勤怠登録ﾃﾞｰﾀをｾｯﾄする
			Call afSetKintaiDataToapstrInsData()
		End If
		
		'差異データが選択されていない場合、登録
		xInsTaisyoFlg = true
		
		Call csOutputLogDebug("afMakeWorkInsData(crw.asp)", "apstrReqBudRet=" & apstrReqBudRet, apblnConst_DebugMode)
		
		'差異データチェック
		'予実検索で「合計時間差異」を選択した場合
		If (apstrReqBudRet = "1") Then
			'ｼﾌﾄ時間と実績時間に差異がない場合、登録処理を行わない
			If Abs(CCur(cfNullToZero(xShiftJikanKei)) - _
			       CCur(cfNullToZero(apstrInsData(62,0)))) * 60 < CCur(apstrReqWorkTimeDIff) Then
			   xInsTaisyoFlg = false
			End If
			
			If apintReqJitudoTimeChoka = 1 And apintReqJitudoTimeHusoku = 1 Then
			'超過分・不足分をチェックの場合
				If (CCur(cfNullToZero(apstrInsData(62,0))) - CCur(cfNullToZero(xShiftJikanKei))) * 60 < CCur(apstrReqWorkTimeDIff) AND _ 
			       (CCur(cfNullToZero(xShiftJikanKei)) - CCur(cfNullToZero(apstrInsData(62,0)))) * 60 < CCur(apstrReqWorkTimeDIff) Then
			       xInsTaisyoFlg = false
				End If
			ElseIf apintReqJitudoTimeChoka = 1 Then
			'超過分をチェックの場合
				If (CCur(cfNullToZero(apstrInsData(62,0))) - CCur(cfNullToZero(xShiftJikanKei))) * 60 < CCur(apstrReqWorkTimeDIff) Then
			      xInsTaisyoFlg = false
				End If
			ElseIf apintReqJitudoTimeHusoku = "1" Then
			'不足分をチェックの場合
				If (CCur(cfNullToZero(xShiftJikanKei)) - CCur(cfNullToZero(apstrInsData(62,0)))) * 60 < CCur(apstrReqWorkTimeDIff) Then
			      xInsTaisyoFlg = false
				End If
			End If
		End If
		'予実検索で「出退勤時間差異」「差異有り」を選択した場合
		If (apstrReqBudRet = "2") Then
			'初期クリア(登録あり)
			xSaiInsFlg = 0
			'選択予実検索(差異対象)・出勤にチェック
			If apstrReqSaiOn = "1" Then
			   'ｼﾌﾄ、実績ともに「休暇」でない場合
			   If CLng(cfNullToDefault(xShiftKbnComp,"1")) <> "1" And _
			      (CLng(cfNullToDefault(xJissekiKbnComp,"1")) <> "1" Or CLng(cfNullToDefault(xOenKbnComp,"1")) <> "1") Then
			 		xShiftComp = CON_CAL_DATE & " " & xShiftSyukkin
			 		xJissekiComp = CON_CAL_DATE & " " & xJissekiSyukkin
					'ｼﾌﾄ出勤時間-実績出勤時間 < 予実検索(分指定)の場合
					If CLng(Abs(DateDiff("n", xShiftComp, xJissekiComp))) >= CLng(apstrReqWorkTimeDIff) Then
						'登録処理を行う
						xSaiInsFlg = CLng(xSaiInsFlg) + 1
					End If
				Else
					If (CLng(cfNullToDefault(xShiftKbnComp,"1")) <> CLng(cfNullToDefault(xJissekiKbnComp,"1"))) Or _
					   (CLng(cfNullToDefault(xShiftKbnComp,"1")) <> CLng(cfNullToDefault(xOenKbnComp,"1"))) Then
						'登録処理を行う
						xSaiInsFlg = CLng(xSaiInsFlg) + 1
					End If
				End If
			End If
			'選択予実検索(差異対象)・退勤にチェック
			If apstrReqSaiOut = "1" Then
			   'ｼﾌﾄ、実績ともに「休暇」でない場合
			   If CLng(cfNullToDefault(xShiftKbnComp,"1")) <> "1" And _
			      (CLng(cfNullToDefault(xJissekiKbnComp,"1")) <> "1" Or CLng(cfNullToDefault(xOenKbnComp,"1")) <> "1") Then
			 		xShiftComp = CON_CAL_DATE & " " & xShiftTaikin
			 		xJissekiComp = CON_CAL_DATE & " " & xJissekiTaikin
					'ｼﾌﾄ出勤時間-実績出勤時間 < 予実検索(分指定)の場合
					If CLng(Abs(DateDiff("n", xShiftComp, xJissekiComp))) >= CLng(apstrReqWorkTimeDIff) Then
						'登録処理を行う
						xSaiInsFlg = CLng(xSaiInsFlg) + 1
					End If
				Else
					If (CLng(cfNullToDefault(xShiftKbnComp,"1")) <> CLng(cfNullToDefault(xJissekiKbnComp,"1"))) Or _
					   (CLng(cfNullToDefault(xShiftKbnComp,"1")) <> CLng(cfNullToDefault(xOenKbnComp,"1"))) Then
						'登録処理を行う
						xSaiInsFlg = CLng(xSaiInsFlg) + 1
					End If
				End If
			End If
			'対象データが存在しない
			If CLng(xSaiInsFlg) = 0 Then 
				xInsTaisyoFlg = false
			End If
		End If
		'予実検索で「差異有り」を選択した場合
		If (apstrReqBudRet = "3") Then
			'初期クリア(登録あり)
			xInsTaisyoFlg = false
			'ｼﾌﾄ勤務区分<>勤務区分
			If CLng(cfNullToDefault(apstrInsData(19,0) ,2)) <> CLng(cfNullToDefault(apstrInsData(20,0) ,2)) Then
				xInsTaisyoFlg = true
			Else
				For xIdx = 0 To 8
					'ｼﾌﾄ出勤時間<>実績出勤時間
					If apstrInsData(23 + (xIdx * 4),0) <> apstrInsData(25 + (xIdx * 4),0) Then
						xInsTaisyoFlg = true
						Exit For
					End If
					'ｼﾌﾄ退勤時間<>実績退勤時間
					If apstrInsData(24 + (xIdx * 4),0) <> apstrInsData(26 + (xIdx * 4),0) Then
						xInsTaisyoFlg = true
						Exit For
					End If
				Next
			End If
		End If
		
		'社員CD判断(着地予測時間のため)
		If Clng(xKeepSyainCD) <> Clng(apstrInsData(15,0)) Then
			xKeepSyainCD = Clng(apstrInsData(15,0)) 
			xSumChakuchiYosoku = 0
		End If
		
		If  apstrInsData(17,0) < xSysDate_Format Then
		'過去日
			xSumChakuchiYosoku = xSumChakuchiYosoku + cfNullToZero(apstrInsData(62,0))
		ElseIf apstrInsData(17,0) = xSysDate_Format Then
		'当日
			If cfNullToZero(apstrInsData(62,0)) <> 0 Then
				xSumChakuchiYosoku = xSumChakuchiYosoku + cfNullToZero(apstrInsData(62,0))
			Else
				xSumChakuchiYosoku = xSumChakuchiYosoku + cfNullToZero(apstrInsData(61,0))
			End If
		ElseIf apstrInsData(17,0) > xSysDate_Format Then
		'未来日
			xSumChakuchiYosoku = xSumChakuchiYosoku + cfNullToZero(apstrInsData(61,0))
		End If

		If xInsTaisyoFlg = true Then
			'登録処理を行う
			If afMakeWk(xSysDate_Format, xSumChakuchiYosoku) = false Then
		        Exit Function
		    End If
		End If
	Next
	
	afMakeWorkInsData = true
	
End Function


Function afGetTime(Byval xMoToTime, Byval xTasiTime, Byval xFromFlg)
'************************************************************************
'*  関数名　　: Function afGetTime()
'*  版数　　　: 001
'*  機能概要　: 時間(hh:nn)からﾀｲﾑﾃｰﾌﾞﾙの列を求める
'*  引数　　　: xMoToTime:元時間(hh:nn),xTasiTime:足す時間(hh:nn or hhnn)
'*  戻り値　　: xTime:求める時間(hhnn)
'*  備考　　　: 
'*  更新履歴　: Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*            : Rev15.9.1 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xRightTime
Dim xLeftTime
Dim xKurisage
	
	xRightTime = 0
	xLeftTime = 0
	xKurisage = 0
	
	xRightTime = CLng(right(xMoToTime,2)) - CLng(right(xTasiTime,2))
	If CLng(xRightTime) < 0 Then
		xKurisage = 1
		xRightTime = 100 + xRightTime
	End If
	xLeftTime = CLng(left(xMoToTime,2)) - CLng(left(xTasiTime,2)) - CLng(xKurisage)
	
	If xLeftTime < 0 Then
		xLeftTime = 24 + CLng(xLeftTime)
	End If	
	
	If CLng(xLeftTime) = 0 And CLng(xRightTime) = 0 Then
		If xFromFlg = true Then
			afGetTime = right("00" & xLeftTime,2) & right("00" & xRightTime,2)
		Else
			afGetTime = "2400"
		End If
	Else
		afGetTime = right("00" & xLeftTime,2) & right("00" & xRightTime,2)
	End If
    
End Function




'   Function afSetKintaiTime(ByVal vMainTime_F, ByVal vMainTime_T, ByVal vRestTime_F, ByVal vRestTime_T, ByRef rCnt)
'   '************************************************************************
'   '*  関数名      : Function afSetKintaiTime()
'   '*  機能概要    : 勤怠登録ﾃﾞｰﾀを一時配列に挿入する
'   '*  引数        : ByVal vMainTime_F : 分割元のFrom (IN) 
'   '*              : ByVal vMainTime_T : 分割元のTo   (IN) 
'   '*              : ByVal vRestTime_F : 分割する休憩時間のFrom (IN) 
'   '*              : ByVal vRestTime_T : 分割する休憩時間のTo   (IN) 
'   '*              : ByRef rCnt        : 現在の配列Maxｲﾝﾃﾞｯｸｽ (IN/OUT) 
'   '*  戻り値      : 無し
'   '*  備考        : 
'   '*  更新履歴    : Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'   '*              : Rev 13.11.29 出勤時間＆休憩開始時間一致時バグの対応 by 吉村
'   '*              : Rev 13.12.4  出勤時間＆休憩開始時間一致時バグの対応・廃止 by 吉村
'   '************************************************************************
'   End Function


Function afSeToEndelData(ByVal pHikakuSakIfromTime, ByVal pHikakuSakiToTime, ByRef pCnt)
'************************************************************************
'*  関数名      : Function afSeToEndelData()
'*  機能概要    : 勤怠ﾃﾞｰﾀから応援ﾃﾞｰﾀの分を省く
'*  引数        : ByVal pHikakuSakIfromTime : 応援ﾃﾞｰﾀFrom(IN)
'*              : ByVal pHikakuSakiToTime   : 応援ﾃﾞｰﾀTo(IN)
'*              : ByRef pCnt                : 分割対象ｲﾝﾃﾞｯｸｽ(OUT)
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*              : Rev 13.11.29 出勤時間＆休憩開始時間一致時バグの対応 by 吉村
'*              : Rev15.9.1 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xxIndex
Dim xxKintaiDelIndex
Dim xxKintaiDelFlg

Dim xxKarIfrom
Dim xxKariTo

Dim xIdx
	
	If apblnConst_DebugMode Then
		For xIdx = 0 To UBound(apstrKintaifromTbl)
			If xIdx <= UBound(apstrKintaifromTbl) Then
				Call csOutputLogDebug("afSeToEndelData(crw.asp)", "apstrKintaifromTbl(" & xIdx & ")=" & apstrKintaifromTbl(xIdx), apblnConst_DebugMode)
			End If
			If xIdx <= UBound(apstrKintaiToTbl) Then
				Call csOutputLogDebug("afSeToEndelData(crw.asp)", "apstrKintaiToTbl  (" & xIdx & ")=" & apstrKintaiToTbl(xIdx), apblnConst_DebugMode)
			End If
		Next
	End If
	
	For xxIndex = 0 To Ubound(apstrKintaifromTbl,1)
		xxKintaiDelFlg = false
		If apstrKintaiDelTbl(0) <> "" Then
			For xxKintaiDelIndex = 0 To Ubound(apstrKintaiDelTbl,1)
			'勤怠ﾃﾞｰﾀ使用しないｲﾝﾃﾞｯｸｽ確認
				If apstrKintaiDelTbl(xxKintaiDelIndex) = xxIndex Then
					xxKintaiDelFlg = true
					Exit For
				End If
			Next
		End If
		
		If xxKintaiDelFlg = false Then
			xxKarIfrom = apstrKintaifromTbl(xxIndex)
			xxKariTo = apstrKintaiToTbl(xxIndex)
			
			If CLng(xxKarIfrom) <= CLng(pHikakuSakIfromTime) And CLng(xxKariTo) >= CLng(pHikakuSakIfromTime) Then
				Redim Preserve apstrKintaiDelTbl(apstrKintaiDelIndex)
				apstrKintaiDelTbl(apstrKintaiDelIndex) = xxIndex
				apstrKintaiDelIndex = apstrKintaiDelIndex + 1
				If xxKariTo >= pHikakuSakiToTime Then
					If (CLng(xxKarIfrom) = CLng(pHikakuSakIfromTime) And CLng(xxKariTo) = CLng(pHikakuSakiToTime)) Then
					Else
						If (CLng(xxKarIfrom) = CLng(pHikakuSakIfromTime) Or CLng(xxKariTo) = CLng(pHikakuSakiToTime)) Then
							If xxKarIfrom = pHikakuSakIfromTime Then
								pCnt = pCnt + 1
								Redim Preserve apstrKintaifromTbl(pCnt)
								Redim Preserve apstrKintaiToTbl(pCnt)
								apstrKintaifromTbl(pCnt) = pHikakuSakiToTime
								apstrKintaiToTbl(pCnt) = xxKariTo
							Else
								pCnt = pCnt + 1
								Redim Preserve apstrKintaifromTbl(pCnt)
								Redim Preserve apstrKintaiToTbl(pCnt)
								apstrKintaifromTbl(pCnt) = xxKarIfrom
								apstrKintaiToTbl(pCnt) = pHikakuSakIfromTime
							End If
						Else
							pCnt = pCnt + 1
							Redim Preserve apstrKintaifromTbl(pCnt)
							Redim Preserve apstrKintaiToTbl(pCnt)
							apstrKintaifromTbl(pCnt) = xxKarIfrom
							apstrKintaiToTbl(pCnt) = pHikakuSakIfromTime
							
							pCnt = pCnt + 1
							Redim Preserve apstrKintaifromTbl(pCnt)
							Redim Preserve apstrKintaiToTbl(pCnt)
							apstrKintaifromTbl(pCnt) = pHikakuSakiToTime
							apstrKintaiToTbl(pCnt) = xxKariTo
						End If
					End If
				Else
					If CLng(xxKarIfrom) <> CLng(pHikakuSakIfromTime) Then
						pCnt = pCnt + 1
						Redim Preserve apstrKintaifromTbl(pCnt)
						Redim Preserve apstrKintaiToTbl(pCnt)
						apstrKintaifromTbl(pCnt) = xxKarIfrom
						apstrKintaiToTbl(pCnt) = pHikakuSakIfromTime
					End If
				End If
			ElseIf CLng(xxKarIfrom) <= CLng(pHikakuSakiToTime) And CLng(xxKariTo) >= CLng(pHikakuSakiToTime) Then
				Redim Preserve apstrKintaiDelTbl(apstrKintaiDelIndex)
				apstrKintaiDelTbl(apstrKintaiDelIndex) = xxIndex
				apstrKintaiDelIndex = apstrKintaiDelIndex + 1
				If CLng(xxKarIfrom) <= CLng(pHikakuSakIfromTime) Then
				'実質入ってこない 上部分で処理
					pCnt = pCnt + 1
					Redim Preserve apstrKintaifromTbl(pCnt)
					Redim Preserve apstrKintaiToTbl(pCnt)
					apstrKintaifromTbl(pCnt) = xxKarIfrom
					apstrKintaiToTbl(pCnt) = pHikakuSakIfromTime
					
					pCnt = pCnt + 1
					Redim Preserve apstrKintaifromTbl(pCnt)
					Redim Preserve apstrKintaiToTbl(pCnt)
					apstrKintaifromTbl(pCnt) = pHikakuSakiToTime
					apstrKintaiToTbl(pCnt) = xxKariTo
				Else
					If CLng(xxKariTo) <> CLng(pHikakuSakiToTime) Then
						pCnt = pCnt + 1
						Redim Preserve apstrKintaifromTbl(pCnt)
						Redim Preserve apstrKintaiToTbl(pCnt)
						apstrKintaifromTbl(pCnt) = pHikakuSakiToTime
						apstrKintaiToTbl(pCnt) = xxKariTo
					End If
				End If
			ElseIf CLng(xxKarIfrom) > CLng(pHikakuSakIfromTime) and CLng(xxKariTo) < CLng(pHikakuSakiToTime) Then
				Redim preserve apstrKintaiDelTbl(apstrKintaiDelIndex)
				apstrKintaiDelTbl(apstrKintaiDelIndex) = xxIndex
				apstrKintaiDelIndex = apstrKintaiDelIndex + 1
			End If
		End If
	next
		
End function


'   Function afGetTaisyoTime(ByVal pCount, ByVal pHikakuSakIfromTime, ByVal pHikakuSakiToTime, ByRef pTaisyoCnt)
'   '************************************************************************
'   '*  関数名      : Function afGetTaisyoTime()
'   '*  機能概要    : 分割ﾃﾞｰﾀの分割対象となるｲﾝﾃﾞｯｸｽを求める (勤怠登録一時ﾃﾞｰﾀの使用しないｲﾝﾃﾞｯｸｽ)
'   '*  引数        : ByVal pCount              : 勤怠登録一時ﾃﾞｰﾀの現在Maxｲﾝﾃﾞｯｸｽ(IN)
'   '*              : ByVal pHikakuSakIfromTime : 分割対象の休憩時間From(IN)
'   '*              : ByVal pHikakuSakiToTime   : 分割対象の休憩時間To(IN)
'   '*              : ByRef pTaisyoCnt          : 求める分割対象ｲﾝﾃﾞｯｸｽ(OUT)
'   '*  戻り値      : 無し
'   '*  備考        : 
'   '*  更新履歴    : Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'   '*              : Rev 13.11.29 出勤時間＆休憩開始時間一致時バグの対応 by 吉村
'   '*              : Rev 13.12.4  出勤時間＆休憩開始時間一致時バグの対応・廃止 by 吉村
'   '************************************************************************
'   End Function


Function afGetKintaiSortData()
'************************************************************************
'*  関数名      : function afGetKintaiSortData()
'*  機能概要    : 勤怠登録ﾃﾞｰﾀの並び替えを行う
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*              : Rev 13.11.29 出勤時間＆休憩開始時間一致時バグの対応 by 吉村
'*              : Rev15.9.1 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xSortIndex		'勤怠登録一時ﾃﾞｰﾀ並び替え後のｲﾝﾃﾞｯｸｽ
Dim xZenTorokuFrom	'前配列ｾｯﾄﾃﾞｰﾀ(並び替え用)
Dim xIdx
Dim xIdx2
Dim xHikakuFrom		'比較From(並び替え用)
Dim xHikakuIndex
Dim xxIndex	
Dim xxKintaiDelIndex
Dim xxKintaiDelFlg

Dim xFlg			'true データ有、 false データ無 (全て削除時用)
	
	If apblnConst_DebugMode Then
		For xIdx = 0 To UBound(apstrKintaifromTbl)
			If xIdx <= UBound(apstrKintaifromTbl) Then
				Call csOutputLogDebug("afGetKintaiSortData(crw.asp)", "apstrKintaifromTbl(" & xIdx & ")=" & apstrKintaifromTbl(xIdx), apblnConst_DebugMode)
			End If
			If xIdx <= UBound(apstrKintaiToTbl) Then
				Call csOutputLogDebug("afGetKintaiSortData(crw.asp)", "apstrKintaiToTbl  (" & xIdx & ")=" & apstrKintaiToTbl(xIdx), apblnConst_DebugMode)
			End If
		Next
		
		For xIdx = 0 To UBound(apstrKintaiSortFromTbl)
			If xIdx <= UBound(apstrKintaiSortFromTbl) Then
				Call csOutputLogDebug("afGetKintaiSortData(crw.asp)", "apstrKintaiSortFromTbl(" & xIdx & ")=" & apstrKintaiSortFromTbl(xIdx), apblnConst_DebugMode)
			End If
			If xIdx <= UBound(apstrKintaiSortToTbl) Then
				Call csOutputLogDebug("afGetKintaiSortData(crw.asp)", "apstrKintaiSortToTbl  (" & xIdx & ")=" & apstrKintaiSortToTbl(xIdx), apblnConst_DebugMode)
			End If
		Next
	End If
	
	Redim apstrKintaiSortFromTbl(0)
	Redim apstrKintaiSortToTbl(0)
	xSortIndex = 0
	xZenTorokuFrom = -1
	xFlg = false
	'シフトデータに合わせ、To時間が2400のものをワークの実績出勤時間1に登録する
	For xIdx = 0 To Ubound(apstrKintaifromTbl,1)
		xxKintaiDelFlg = false
		If apstrKintaiDelTbl(0) <> "" Then
			For xxKintaiDelIndex = 0 To Ubound(apstrKintaiDelTbl,1)
			'勤怠ﾃﾞｰﾀ使用しないｲﾝﾃﾞｯｸｽ確認
				If CLng(apstrKintaiDelTbl(xxKintaiDelIndex)) = xIdx Then
					xxKintaiDelFlg = true
					Exit For
				End If
			Next
		End If
		If xxKintaiDelFlg = false Then
			xFlg = true
			If CLng(apstrKintaiToTbl(xIdx)) = 2400 Then
				apstrKintaiSortFromTbl(0) = apstrKintaifromTbl(xIdx)
				apstrKintaiSortToTbl(0) = apstrKintaiToTbl(xIdx)
				xSortIndex = xSortIndex +1
				Exit For
			End If
		End If
	Next
	
	'並び替え
	For xIdx = 0 To Ubound(apstrKintaifromTbl,1)
		xHikakuFrom = "9999"
		For xIdx2 = 0 To Ubound(apstrKintaifromTbl,1)
			xxKintaiDelFlg = false
			If apstrKintaiDelTbl(0) <> "" Then
				For xxKintaiDelIndex = 0 To Ubound(apstrKintaiDelTbl,1)
				'勤怠ﾃﾞｰﾀ使用しないｲﾝﾃﾞｯｸｽ確認
					If CLng(apstrKintaiDelTbl(xxKintaiDelIndex)) = xIdx2 Then
						xxKintaiDelFlg = true
						Exit For
					End If
				Next
			End If
			If xxKintaiDelFlg = false Then
				If (CLng(apstrKintaifromTbl(xIdx2)) < CLng(xHikakuFrom)) and (CLng(apstrKintaifromTbl(xIdx2)) > CLng(xZenTorokuFrom)) Then
					xHikakuFrom = apstrKintaifromTbl(xIdx2)
					xHikakuIndex = xIdx2
				End If
			End If
		Next
		If xFlg = true Then	'データがある場合(全て削除されている場合考慮)のみ
			If (apstrKintaiSortFromTbl(0) = "" or CLng(apstrKintaiSortFromTbl(0))) <> CLng(apstrKintaifromTbl(xHikakuIndex)) and CLng(apstrKintaifromTbl(xHikakuIndex)) > CLng(xZenTorokuFrom) Then
				Redim Preserve apstrKintaiSortFromTbl(xSortIndex)
				Redim Preserve apstrKintaiSortToTbl(xSortIndex)
				apstrKintaiSortFromTbl(xSortIndex) = apstrKintaifromTbl(xHikakuIndex)
				apstrKintaiSortToTbl(xSortIndex) = apstrKintaiToTbl(xHikakuIndex)
				xSortIndex = xSortIndex +1
				xZenTorokuFrom = apstrKintaifromTbl(xHikakuIndex)
			End If
		End If
	Next
	
	If Ubound(apstrKintaifromTbl,1) = 0 Then
		apstrKintaiSortFromTbl(0) = apstrKintaifromTbl(0)
		apstrKintaiSortToTbl(0) = apstrKintaiToTbl(0)
	End If
	
End Function


function afSetKintaiDataToapstrInsData()
'************************************************************************
'*  関数名      : function afSetKintaiDataToapstrInsData()
'*  機能概要    : 勤怠登録一時ﾃﾞｰﾀをapstrInsDataの配列にｾｯﾄする
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*              : Rev 13.11.29 出勤時間＆休憩開始時間一致時バグの対応 by 吉村
'*              : Rev15.9.1 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
'勤怠ﾃﾞｰﾀ配列(apstrKintaiFromTbl())を 登録配列(apstrInsData())に挿入
Dim xKintaiDataIndex	'勤怠登録ﾃﾞｰﾀ配列ループのインデックス
Dim xKintaiDelIndex		'勤怠登録ﾃﾞｰﾀ使用しないインデックス配列ループのインデックス
Dim xKintaiDelFlg		'勤怠登録ﾃﾞｰﾀ使用しないインデックス可否
Dim xKintaiInsIndex		'勤怠登録ﾃﾞｰﾀ実数
Dim xKeisan1			'一時計算用
Dim xKeisan2			'一時計算用
Dim xKeisan3			'一時計算用
Dim xYoteiKei
Dim xIdx
Dim xJissekiNoDispIdx

	xKintaiInsIndex = 0
	xKeisan1 = 0
	xKeisan2 = 0
	xKeisan3 = 0
	xYoteiKei = 0
	xJissekiNoDispIdx = 0
	If apblnConst_DebugMode Then
		For xIdx = 0 To UBound(apstrKintaiSortFromTbl)
			If xIdx <= UBound(apstrKintaiSortFromTbl) Then
				Call csOutputLogDebug("afSetKintaiDataToapstrInsData(crw.asp)", "apstrKintaiSortFromTbl(" & xIdx & ")=" & apstrKintaiSortFromTbl(xIdx), apblnConst_DebugMode)
			End If
			If xIdx <= UBound(apstrKintaiSortToTbl) Then
				Call csOutputLogDebug("afSetKintaiDataToapstrInsData(crw.asp)", "apstrKintaiSortToTbl  (" & xIdx & ")=" & apstrKintaiSortToTbl(xIdx), apblnConst_DebugMode)
			End If
		Next
	End If
	
	If apstrReqBudRet <> "0" Then
		For xKintaiDataIndex = 0 To Ubound(apstrKintaiSortFromTbl,1)
		'勤怠登録ﾃﾞｰﾀ並び替え後配列(不要なﾃﾞｰﾀは省いてある)ループ
			If xKintaiInsIndex < 9 Then
				apstrInsData(25 + xKintaiInsIndex*4,0) = apstrKintaiSortFromTbl(xKintaiDataIndex)
				apstrInsData(26 + xKintaiInsIndex*4,0) = apstrKintaiSortToTbl(xKintaiDataIndex)
				xKintaiInsIndex = xKintaiInsIndex + 1
				
				'実績時間集計
				xKeisan1 = CLng(right(apstrKintaiSortToTbl(xKintaiDataIndex),2)) - CLng(right(apstrKintaiSortFromTbl(xKintaiDataIndex),2))
				xKeisan2 = CLng(left(apstrKintaiSortToTbl(xKintaiDataIndex),2)) - CLng(left(apstrKintaiSortFromTbl(xKintaiDataIndex),2))
				If xKeisan1 < 0 Then
					xKeisan3 = 1
					xKeisan1 = 60 + xKeisan1
				Else
					xKeisan3 = 0
				end If
										
				xYoteiKei = xYoteiKei + ccur((CLng(xKeisan2 - xKeisan3) * 60 + xKeisan1) / 60) 
			Else
				'■10分割以上
				For xJissekiNoDispIdx = 0 To 8
					apstrInsData(25 + xJissekiNoDispIdx*4,0) = 0
					apstrInsData(26 + xJissekiNoDispIdx*4,0) = 0
				Next
				
				'実績時間集計
				xKeisan1 = CLng(right(apstrKintaiSortToTbl(xKintaiDataIndex),2)) - CLng(right(apstrKintaiSortFromTbl(xKintaiDataIndex),2))
				xKeisan2 = CLng(left(apstrKintaiSortToTbl(xKintaiDataIndex),2)) - CLng(left(apstrKintaiSortFromTbl(xKintaiDataIndex),2))
				If xKeisan1 < 0 Then
					xKeisan3 = 1
					xKeisan1 = 60 + xKeisan1
				Else
					xKeisan3 = 0
				end If
										
				xYoteiKei = xYoteiKei + ccur((CLng(xKeisan2 - xKeisan3) * 60 + xKeisan1) / 60) 
				apstrInsData(60,0) = 1	'実績ﾃﾞｰﾀ表示不可
			End If
		next
	Else
		For xKintaiDataIndex = 0 to Ubound(apstrKintaiFromTbl,1)
		'勤怠登録ﾃﾞｰﾀ配列ループ
			If xKintaiInsIndex < 9 Then
				xKintaiDelFlg = false
				If apstrKintaiDelTbl(0) <> "" Then
					For xKintaiDelIndex = 0 to Ubound(apstrKintaiDelTbl,1)
					'勤怠ﾃﾞｰﾀ使用しないｲﾝﾃﾞｯｸｽ確認
						If apstrKintaiDelTbl(xKintaiDelIndex) = xKintaiDataIndex Then
							xKintaiDelFlg = true
							'exit for
						End If
					Next
				End If
				If xKintaiDelFlg = false Then
				'勤怠ﾃﾞｰﾀ使用しないｲﾝﾃﾞｯｸｽでない場合登録
					apstrInsData(25 + xKintaiInsIndex*4,0) = apstrKintaiFromTbl(xKintaiDataIndex)
					apstrInsData(26 + xKintaiInsIndex*4,0) = apstrKintaiToTbl(xKintaiDataIndex)
					xKintaiInsIndex = xKintaiInsIndex + 1
					
					'実績時間集計
					xKeisan1 = CLng(right(cfNullToZero(apstrKintaiToTbl(xKintaiDataIndex)),2)) - CLng(right(cfNullToZero(apstrKintaiFromTbl(xKintaiDataIndex)),2))
					xKeisan2 = CLng(left(cfNullToZero(apstrKintaiToTbl(xKintaiDataIndex)),2)) - CLng(left(cfNullToZero(apstrKintaiFromTbl(xKintaiDataIndex)),2))
					If xKeisan1 < 0 Then
						xKeisan3 = 1
						xKeisan1 = 60 + xKeisan1
					Else
						xKeisan3 = 0
					End If
					
					xYoteiKei = xYoteiKei + CCur((CLng(xKeisan2 - xKeisan3) * 60 + xKeisan1) / 60) 			
					
				End If
			Else
				'■10分割以上
					For xJissekiNoDispIdx = 0 To 8
						apstrInsData(25 + xJissekiNoDispIdx*4,0) = 0
						apstrInsData(26 + xJissekiNoDispIdx*4,0) = 0
					Next
					
					'実績時間集計
					xKeisan1 = CLng(right(cfNullToZero(apstrKintaiToTbl(xKintaiDataIndex)),2)) - CLng(right(cfNullToZero(apstrKintaiFromTbl(xKintaiDataIndex)),2))
					xKeisan2 = CLng(left(cfNullToZero(apstrKintaiToTbl(xKintaiDataIndex)),2)) - CLng(left(cfNullToZero(apstrKintaiFromTbl(xKintaiDataIndex)),2))
					If xKeisan1 < 0 Then
						xKeisan3 = 1
						xKeisan1 = 60 + xKeisan1
					Else
						xKeisan3 = 0
					End If
					
					xYoteiKei = xYoteiKei + CCur((CLng(xKeisan2 - xKeisan3) * 60 + xKeisan1) / 60)
				apstrInsData(60,0) = 1	'実績ﾃﾞｰﾀ表示不可
			End If
		Next
	End If
	
	apstrInsData(62,0) = xYoteiKei
	
End Function




Sub asSetKintaiTime_NewLogic(ByVal vWorkTime_F, ByVal vWorkTime_T, ByVal vRestTime1_F, ByVal vRestTime1_T, ByVal vRestTime2_F, ByVal vRestTime2_T, ByVal vRestTime3_F, ByVal vRestTime3_T, ByRef rCnt)
'************************************************************************
'*  関数名      : Function asSetKintaiTime_NewLogic()
'*  機能概要    : 勤怠登録ﾃﾞｰﾀを一時配列「apstrKintaifromTbl」、「apstrKintaiToTbl」に挿入する
'*  引数        : ByVal vWorkTime_F  : 出勤時間 (IN) 
'*              : ByVal vWorkTime_T  : 退勤時間 (IN) 
'*              : ByVal vRestTime1_F : 休憩時間1(開始) (IN) 
'*              : ByVal vRestTime1_T : 休憩時間1(終了) (IN) 
'*              : ByVal vRestTime2_F : 休憩時間2(開始) (IN) 
'*              : ByVal vRestTime2_T : 休憩時間2(終了) (IN) 
'*              : ByVal vRestTime3_F : 休憩時間3(開始) (IN) 
'*              : ByVal vRestTime3_T : 休憩時間3(終了) (IN) 
'*              : ByRef rCnt         : 現在の配列Maxｲﾝﾃﾞｯｸｽ (IN/OUT) 
'*  備考        : 
'*  更新履歴    : Rev 13.12.4  出勤時間＆休憩開始時間一致時バグの対応 by 吉村
'*              : Rev15.9.1 自動チェックツールの判定箇所を修正 by 力久
'*              : Rev17.10.2 No.17_058  シフト予定実績表不具合対応 by 西野
'************************************************************************
Dim xintWorkTime_F
Dim xintWorkTime_T
Dim xintRestTime1_F
Dim xintRestTime1_T
Dim xintRestTime2_F
Dim xintRestTime2_T
Dim xintRestTime3_F
Dim xintRestTime3_T
Dim xTemp
Dim xIdx
	If vWorkTime_F = "" Or  vWorkTime_T = "" Then Exit Sub
	xintWorkTime_F = CLng(vWorkTime_F)
	xintWorkTime_T = CLng(vWorkTime_T)
    xintRestTime1_F = cfIIf(vRestTime1_F = "", xintWorkTime_T , cfTryCLng(vRestTime1_F, xintWorkTime_T))
    
    '休憩が無い場合、xintRestTime1_T以降に0をｾｯﾄ
    If (vRestTime1_F = "" ) Then
        xintRestTime1_T = 0
        xintRestTime2_F = 0
        xintRestTime2_T = 0
        xintRestTime3_F = 0
        xintRestTime3_T = 0
        xintWorkTime_T = 0
    Else
    '休憩が有る場合、初期値ｾｯﾄ
	    xintRestTime1_T = cfIIf(vRestTime1_T = "", xintRestTime1_F, cfTryCLng(vRestTime1_T, xintRestTime1_F))
	    If xintRestTime1_T = 2400 Then
		    xintRestTime1_T = 0
	    End If
	    xintRestTime2_F = cfIIf(vRestTime2_F = "", xintRestTime1_T, cfTryCLng(vRestTime2_F, xintRestTime1_T))
	    xintRestTime2_T = cfIIf(vRestTime2_T = "", xintRestTime2_F, cfTryCLng(vRestTime2_T, xintRestTime2_F))
	    If xintRestTime2_T = 2400 Then
		    xintRestTime2_T = 0
	    End If
	    xintRestTime3_F = cfIIf(vRestTime3_F = "", xintRestTime2_T, cfTryCLng(vRestTime3_F, xintRestTime2_T))
	    xintRestTime3_T = cfIIf(vRestTime3_T = "", xintRestTime3_F, cfTryCLng(vRestTime3_T, xintRestTime3_F))
	    If xintRestTime3_T = 2400 Then
		    xintRestTime3_T = 0
	    End If
    End If
	xIdx = rCnt
	
    If CLng(vWorkTime_F) = CLng(vWorkTime_T) Then
		'エラーデータ：出勤時間＝退勤時間の場合（労働時間＝0）
		Call csOutputLogDebug("asSetKintaiTime_NewLogic(crw.asp)", "出勤時間＝退勤時間", apblnConst_DebugMode)
		Call asSetKintaifromTblKintaiToTbl(xintWorkTime_F, xintWorkTime_F, xIdx, rCnt)
		Exit Sub
	End If
	If xintWorkTime_F = xintRestTime1_F And xintRestTime1_T = xintRestTime2_F And xintRestTime2_T = xintRestTime3_F And xintRestTime3_T = xintWorkTime_T Then
		'エラーデータ：全て休憩時間の場合（労働時間＝0）
		Call csOutputLogDebug("asSetKintaiTime_NewLogic(crw.asp)", "全て休憩時間", apblnConst_DebugMode)
		Call asSetKintaifromTblKintaiToTbl(xintWorkTime_F, xintWorkTime_F, xIdx, rCnt)
		Exit Sub
	End If
	If xintRestTime1_F = 0 And xintWorkTime_F <> 0 Then
		xintRestTime1_F = 2400
	End If
	If xintRestTime2_F = 0 And xintRestTime1_T <> 0 Then
		xintRestTime2_F = 2400
	End If
	If xintRestTime3_F = 0 And xintRestTime2_T <> 0 Then
		xintRestTime3_F = 2400
	End If
	
	xTemp = 0
    xTemp = xTemp + cfIIf(cfIIf(xintWorkTime_F = 2400, 0, xintWorkTime_F) > cfIIf(xintRestTime1_F = 0, 2400, xintRestTime1_F), 1, 0)
	xTemp = xTemp + cfIIf(cfIIf(xintRestTime1_F = 2400, 0, xintRestTime1_F) > cfIIf(xintRestTime1_T = 0, 2400, xintRestTime1_T), 1, 0)
	xTemp = xTemp + cfIIf(cfIIf(xintRestTime1_T = 2400, 0, xintRestTime1_T) > cfIIf(xintRestTime2_F = 0, 2400, xintRestTime2_F), 1, 0)
	xTemp = xTemp + cfIIf(cfIIf(xintRestTime2_F = 2400, 0, xintRestTime2_F) > cfIIf(xintRestTime2_T = 0, 2400, xintRestTime2_T), 1, 0)
	xTemp = xTemp + cfIIf(cfIIf(xintRestTime2_T = 2400, 0, xintRestTime2_T) > cfIIf(xintRestTime3_F = 0, 2400, xintRestTime3_F), 1, 0)
	xTemp = xTemp + cfIIf(cfIIf(xintRestTime3_F = 2400, 0, xintRestTime3_F) > cfIIf(xintRestTime3_T = 0, 2400, xintRestTime3_T), 1, 0)
	xTemp = xTemp + cfIIf(cfIIf(xintRestTime3_T = 2400, 0, xintRestTime3_T) > cfIIf(xintWorkTime_T = 0, 2400, xintWorkTime_T), 1, 0)

	If apblnConst_DebugMode Then
		Call csOutputLogDebug("asSetKintaiTime_NewLogic(crw.asp)", "xintWorkTime_F =" & xintWorkTime_F, apblnConst_DebugMode)
		Call csOutputLogDebug("asSetKintaiTime_NewLogic(crw.asp)", "xintRestTime1_F=" & xintRestTime1_F, apblnConst_DebugMode)
		Call csOutputLogDebug("asSetKintaiTime_NewLogic(crw.asp)", "xintRestTime1_T=" & xintRestTime1_T, apblnConst_DebugMode)
		Call csOutputLogDebug("asSetKintaiTime_NewLogic(crw.asp)", "xintRestTime2_F=" & xintRestTime2_F, apblnConst_DebugMode)
		Call csOutputLogDebug("asSetKintaiTime_NewLogic(crw.asp)", "xintRestTime2_T=" & xintRestTime2_T, apblnConst_DebugMode)
		Call csOutputLogDebug("asSetKintaiTime_NewLogic(crw.asp)", "xintRestTime3_F=" & xintRestTime3_F, apblnConst_DebugMode)
		Call csOutputLogDebug("asSetKintaiTime_NewLogic(crw.asp)", "xintRestTime3_T=" & xintRestTime3_T, apblnConst_DebugMode)
		Call csOutputLogDebug("asSetKintaiTime_NewLogic(crw.asp)", "xintWorkTime_T =" & xintWorkTime_T, apblnConst_DebugMode)
	End If
	
    If CLng(vWorkTime_F) < CLng(vWorkTime_T) Then
		'日またぎなし
		If xTemp > 0 Then
			'エラーデータ：途中で日またぎ
			Call csOutputLogDebug("asSetKintaiTime_NewLogic(crw.asp)", "途中で日またぎ", apblnConst_DebugMode)
			Call asSetKintaifromTblKintaiToTbl(xintWorkTime_F, xintWorkTime_F, xIdx, rCnt)
			Exit Sub
		End If
	Else
		'日またぎあり
		If xTemp > 1 Then
			'エラーデータ：日またぎ２回以上
			Call csOutputLogDebug("asSetKintaiTime_NewLogic(crw.asp)", "日またぎ２回以上", apblnConst_DebugMode)
			Call asSetKintaifromTblKintaiToTbl(xintWorkTime_F, xintWorkTime_F, xIdx, rCnt)
			Exit Sub
		End If
	End If
	
	'出勤時間～休憩1開始
	If xintWorkTime_F < xintRestTime1_F Then
		Call csOutputLogDebug("asSetKintaiTime_NewLogic(crw.asp)", "出勤時間～休憩1開始", apblnConst_DebugMode)
		Call asSetKintaifromTblKintaiToTbl(xintWorkTime_F, xintRestTime1_F, xIdx, rCnt)
	ElseIf xintWorkTime_F > xintRestTime1_F Then
		Call csOutputLogDebug("asSetKintaiTime_NewLogic(crw.asp)", "出勤時間～休憩1開始：日またぎ", apblnConst_DebugMode)
		Call asSetKintaifromTblKintaiToTbl(xintWorkTime_F, 2400, xIdx, rCnt)
		Call asSetKintaifromTblKintaiToTbl(0, xintRestTime1_F, xIdx, rCnt)
	End If
	
	'休憩1終了～休憩2開始
	If xintRestTime1_T < xintRestTime2_F Then
		Call csOutputLogDebug("asSetKintaiTime_NewLogic(crw.asp)", "休憩1終了～休憩2開始", apblnConst_DebugMode)
		Call asSetKintaifromTblKintaiToTbl(xintRestTime1_T, xintRestTime2_F, xIdx, rCnt)
	ElseIf xintRestTime1_T > xintRestTime2_F Then
		Call csOutputLogDebug("asSetKintaiTime_NewLogic(crw.asp)", "休憩1終了～休憩2開始：日またぎ", apblnConst_DebugMode)
		Call asSetKintaifromTblKintaiToTbl(xintRestTime1_T, 2400, xIdx, rCnt)
		Call asSetKintaifromTblKintaiToTbl(0, xintRestTime2_F, xIdx, rCnt)
	End If
	
	'休憩2終了～休憩3開始
	If xintRestTime2_T < xintRestTime3_F Then
		Call csOutputLogDebug("asSetKintaiTime_NewLogic(crw.asp)", "休憩2終了～休憩3開始", apblnConst_DebugMode)
		Call asSetKintaifromTblKintaiToTbl(xintRestTime2_T, xintRestTime3_F, xIdx, rCnt)
	ElseIf xintRestTime2_T > xintRestTime3_F Then
		Call csOutputLogDebug("asSetKintaiTime_NewLogic(crw.asp)", "休憩2終了～休憩3開始：日またぎ", apblnConst_DebugMode)
		Call asSetKintaifromTblKintaiToTbl(xintRestTime2_T, 2400, xIdx, rCnt)
		Call asSetKintaifromTblKintaiToTbl(0, xintRestTime3_F, xIdx, rCnt)
	End If
	
	'休憩3終了～退勤時間
	If xintRestTime3_T < xintWorkTime_T Then
		Call csOutputLogDebug("asSetKintaiTime_NewLogic(crw.asp)", "休憩3終了～退勤時間", apblnConst_DebugMode)
		Call asSetKintaifromTblKintaiToTbl(xintRestTime3_T, xintWorkTime_T, xIdx, rCnt)
	ElseIf xintRestTime3_T > xintWorkTime_T Then
		Call csOutputLogDebug("asSetKintaiTime_NewLogic(crw.asp)", "休憩3終了～退勤時間：日またぎ", apblnConst_DebugMode)
		Call asSetKintaifromTblKintaiToTbl(xintRestTime3_T, 2400, xIdx, rCnt)
		Call asSetKintaifromTblKintaiToTbl(0, xintWorkTime_T, xIdx, rCnt)
	End If
	
	If apblnConst_DebugMode Then
		Call csOutputLogDebug("asSetKintaiTime_NewLogic(crw.asp)", "rCnt=" & rCnt, apblnConst_DebugMode)
		For xIdx = 0 To UBound(apstrKintaifromTbl)
			If xIdx <= UBound(apstrKintaifromTbl) Then
				Call csOutputLogDebug("asSetKintaiTime_NewLogic(crw.asp)", "apstrKintaifromTbl(" & xIdx & ")=" & apstrKintaifromTbl(xIdx), apblnConst_DebugMode)
			End If
			If xIdx <= UBound(apstrKintaiToTbl) Then
				Call csOutputLogDebug("asSetKintaiTime_NewLogic(crw.asp)", "apstrKintaiToTbl  (" & xIdx & ")=" & apstrKintaiToTbl(xIdx), apblnConst_DebugMode)
			End If
		Next
	End If
	
End Sub

Sub asSetKintaifromTblKintaiToTbl(ByVal vintValue_F, ByVal vintValue_T, ByRef rIdx, ByRef rCnt)
'************************************************************************
'*  関数名      : Function asSetKintaifromTblKintaiToTbl()
'*  機能概要    : 勤怠登録ﾃﾞｰﾀを一時配列「apstrKintaifromTbl」、「apstrKintaiToTbl」に挿入する
'*  引数        : ByVal vintValue_F : apstrKintaifromTblに設定する値 (IN) 
'*              : ByVal vintValue_T : apstrKintaiToTblに設定する値 (IN) 
'*              : ByRef rIdx        : 判定用インデックス (IN/OUT) 
'*              : ByRef rCnt        : 現在の配列Maxｲﾝﾃﾞｯｸｽ (IN/OUT) 
'*  備考        : 
'*  更新履歴    : Rev 13.12.4  出勤時間＆休憩開始時間一致時バグの対応 by 吉村
'************************************************************************
	If rIdx > 0 Then
		rCnt = rCnt + 1
	End If
	Redim Preserve apstrKintaifromTbl(rCnt)
	Redim Preserve apstrKintaiToTbl(rCnt)
	apstrKintaifromTbl(rCnt) = Right("0000" & vintValue_F, 4)
	apstrKintaiToTbl(rCnt) = Right("0000" & vintValue_T, 4)
	rIdx = rIdx + 1
End Sub






Function afGetTotal()
'************************************************************************
'*  関数名      : Function afGetTotal()
'*  機能概要    : 合計フッターの登録
'*  引数        : 無し
'*  戻り値      : True:成功 / False:失敗
'*  備考        : 
'*  更新履歴    : Rev 12.7.11  新勤怠管理4次フェーズ対応 by 江崎
'*              : Rev 13.5.29  日別時間売上データの取得仕様バグ対応 by 土井
'*              : Rev 13.11.29 出勤時間＆休憩開始時間一致時バグの対応 by 吉村
'*              : Rev 15.9.1   自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.10.23 開始時間バグ修正(FC店舗判断間違い) by tamura
'************************************************************************
Dim xSql
Dim xIdx
Dim xIdx1
Dim xResult
Dim xCnt
Dim xGokeiData()
Dim xLoopIndex
Dim xJinjiIndex			'Rev 13.5.29 add
Dim xlngTaisyoKigyoTenpoCount
Dim xTaisyoKigyoTenpoTblData()
Dim xTaisyoKigyoTenpoLoopIndex
Dim xTaisyoKigyo
Dim xTaisyoTenpo
Dim xTaisyoTenpoStartTime


'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	afGetTotal = false

	xLoopIndex = 0
	xJinjiIndex = 0		'Rev 13.5.29 add

	'対象企業店舗を抽出
	xSql = " SELECT 企業CD,店舗CD,LEFT(開始時間,2) "
	xSql = xSql & " FROM SVE_ｼﾌﾄ予定実績表 "
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "' "
	xSql = xSql & " AND 作成日時 = '" & apstrSysDate & "' "
	xSql = xSql & " AND ｻｰﾊﾞｰ名 = '" & agstrServerName & "'"
	xSql = xSql & " GROUP BY 企業CD,店舗CD,開始時間 "
	
	Call csOutputSqlLogDebug("afGetTotal(crw.asp)", xSql, apblnConst_DebugMode)
	
	Select Case cfMkArraySearchData(xSql,xlngTaisyoKigyoTenpoCount,xTaisyoKigyoTenpoTblData,false)
	Case SQL_DATA_NONE
	'データ無し処理
		Call csOutputLogTxt(Err.Number, "afGetTotal(crw.asp):NODATA【SQL】" & xSql, "Debug", apstrPgID)
		Call asEditError(SQL_DATA_NONE)
		Exit Function
	Case SQL_NG
	'Dbエラー時処理
		Call asEditError(SQL_NG)
		Call csOutputLogTxt(Err.Number, "afGetTotal(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		Exit Function
	End Select
	
	for xTaisyoKigyoTenpoLoopIndex = 0 to ubound(xTaisyoKigyoTenpoTblData,2)
	
		'更新対象企業/店舗/処理開始時間セット
		xTaisyoKigyo          = xTaisyoKigyoTenpoTblData(0,xTaisyoKigyoTenpoLoopIndex)
		xTaisyoTenpo          = xTaisyoKigyoTenpoTblData(1,xTaisyoKigyoTenpoLoopIndex)
		xTaisyoTenpoStartTime = xTaisyoKigyoTenpoTblData(2,xTaisyoKigyoTenpoLoopIndex)

		xSql = " UPDATE SVE_ｼﾌﾄ予定実績表 SET "
		
		For xLoopIndex = 0 To P_CON_TIME_COUNT

		  'Rev 13.5.29 start add
			'開始時間を考慮して、日別時間売上Fの時間を取得 
			if xLoopIndex + CLng(xTaisyoTenpoStartTime) > 23 then
				xJinjiIndex = xLoopIndex + CLng(xTaisyoTenpoStartTime) - 24
			else
				xJinjiIndex = xLoopIndex + CLng(xTaisyoTenpoStartTime)
			end if
		  'Rev 13.5.29 end 		
			If xLoopIndex <> 0 then
				xSql = xSql & ","
			End If	
		  'Rev 13.5.29 start edit
			'xSql = xSql & " 来客人数_時間別" & xLoopIndex & " = ISNULL(A_日別時間売上F_" & xLoopIndex & ".客数,0) "
			'xSql = xSql & "," & " 売上実績_時間別" & xLoopIndex & " = ISNULL(A_日別時間売上F_" & xLoopIndex & ".金額,0) "
			xSql = xSql & " 来客人数_時間別" & xLoopIndex & " = ISNULL(A_日別時間売上F_" & xJinjiIndex & ".客数,0) "
			xSql = xSql & "," & " 売上実績_時間別" & xLoopIndex & " = ISNULL(A_日別時間売上F_" & xJinjiIndex & ".金額,0) "
		  'Rev 13.5.29 end 		
		Next
		
		xSql = xSql & " FROM SVE_ｼﾌﾄ予定実績表 "

		For xLoopIndex = 0 To P_CON_TIME_COUNT

		  'Rev 13.5.29 start add
			'開始時間を考慮して、日別時間売上Fの時間を取得 
			if xLoopIndex + CLng(xTaisyoTenpoStartTime) > 23 then
				xJinjiIndex = xLoopIndex + CLng(xTaisyoTenpoStartTime) - 24
			else
				xJinjiIndex = xLoopIndex + CLng(xTaisyoTenpoStartTime)
			end if
		  'Rev 13.5.29 end

			xSql = xSql & " LEFT JOIN ( "
			xSql = xSql & "           SELECT "
			xSql = xSql & "                   A_日別時間売上F.企業CD "
			xSql = xSql & "                  ,A_日別時間売上F.店舗CD "
			xSql = xSql & "                  ,MAX(客数) AS 客数 "
			xSql = xSql & "                  ,MAX(金額) AS 金額 " 
			xSql = xSql & "                  ,年月日 "
			xSql = xSql & "              FROM ( "
			xSql = xSql & "                  SELECT "
			xSql = xSql & "                          A_日別時間売上F.企業CD "
			xSql = xSql & "                         ,A_日別時間売上F.店舗CD"
			xSql = xSql & "                         ,CASE WHEN MAX(VM_店舗別勤怠設定.出力時間区分) = 0 THEN "
			xSql = xSql & "                                    SUM(S客数) "
			xSql = xSql & "                               ELSE SUM(O客数) "
			xSql = xSql & "                          END AS 客数 "
			xSql = xSql & "                         ,CASE WHEN MAX(VM_店舗別勤怠設定.出力時間区分) = 0 THEN "
			xSql = xSql & "                                    SUM(S金額) "
			xSql = xSql & "                               ELSE SUM(O金額) "
			xSql = xSql & "                          END AS 金額 "
			xSql = xSql & "                         ,A_日別時間売上F.時間 "
			xSql = xSql & "                         ,A_日別時間売上F.売上日 AS 年月日 "
			xSql = xSql & "                     FROM A_日別時間売上F "
			xSql = xSql & "                LEFT JOIN VM_店舗別勤怠設定 "
			xSql = xSql & "                       ON A_日別時間売上F.企業CD = VM_店舗別勤怠設定.企業CD "
			xSql = xSql & "                      AND A_日別時間売上F.店舗CD = VM_店舗別勤怠設定.店舗CD "
		  'Rev 13.5.29 start edit
			'xSql = xSql & "                    WHERE A_日別時間売上F.時間 = CONVERT(INT,LEFT(VM_店舗別勤怠設定.開始時間,2)) + " & xLoopIndex
			xSql = xSql & "                    WHERE A_日別時間売上F.時間 = " & xJinjiIndex
		  'Rev 13.5.29 end

			If apintReqJoken = "0" And apintReqHyojiJoken <> "1" Then
				'日付指定
				xSql = xSql & "                  AND A_日別時間売上F.売上日 = '" & apstrReqFromDate & "'"
			Else
				'期間指定・月度指定
				xSql = xSql & "                  AND A_日別時間売上F.売上日 BETWEEN '" & apstrReqFromDate & "' AND '" & apstrReqToDate & "' "
			End If

			xSql = xSql & "                 GROUP BY A_日別時間売上F.企業CD "
			xSql = xSql & "                         ,A_日別時間売上F.店舗CD "
			xSql = xSql & "                         ,A_日別時間売上F.時間 "
			xSql = xSql & "                         ,A_日別時間売上F.売上日 "
			xSql = xSql & "                  ) A_日別時間売上F "
			xSql = xSql & "          LEFT JOIN VM_店舗別勤怠設定 "
			xSql = xSql & "                 ON A_日別時間売上F.企業CD = VM_店舗別勤怠設定.企業CD "
			xSql = xSql & "                AND A_日別時間売上F.店舗CD = VM_店舗別勤怠設定.店舗CD "
		  'Rev 13.5.29 start edit
			'xSql = xSql & "             WHERE A_日別時間売上F.時間 = CONVERT(INT,LEFT(VM_店舗別勤怠設定.開始時間,2)) + " & xLoopIndex
			xSql = xSql & "             WHERE A_日別時間売上F.時間 = " & xJinjiIndex
		  'Rev 13.5.29 end

			If apintReqJoken = "0"  And apintReqHyojiJoken <> "1" Then
				'日付指定
				xSql = xSql & "           AND A_日別時間売上F.年月日 = '" & apstrReqFromDate & "'"
			else
				'期間指定・月度指定
				xSql = xSql & "           AND A_日別時間売上F.年月日 BETWEEN '" & apstrReqFromDate & "' AND '" & apstrReqToDate & "' "
			end If
			xSql = xSql & "          GROUP BY A_日別時間売上F.企業CD "
			xSql = xSql & "                  ,A_日別時間売上F.店舗CD "
			xSql = xSql & "                  ,A_日別時間売上F.年月日 "
		  'Rev 13.5.29 start edit
			'xSql = xSql & "           ) A_日別時間売上F_" & xLoopIndex
			xSql = xSql & "           ) A_日別時間売上F_" & xJinjiIndex
		  'Rev 13.5.29 end

		  'Rev 13.5.29 start edit
			'xSql = xSql & "        ON SVE_ｼﾌﾄ予定実績表.企業CD = A_日別時間売上F_" & xLoopIndex & ".企業CD "
			'xSql = xSql & "       AND SVE_ｼﾌﾄ予定実績表.店舗CD = A_日別時間売上F_" & xLoopIndex & ".店舗CD "
			'xSql = xSql & "       AND SVE_ｼﾌﾄ予定実績表.年月日 = SUBSTRING(A_日別時間売上F_" & xLoopIndex & ".年月日,1,4) + SUBSTRING(A_日別時間売上F_" & xLoopIndex & ".年月日,6,2) + SUBSTRING(A_日別時間売上F_" & xLoopIndex & ".年月日,9,2) "
			xSql = xSql & "        ON SVE_ｼﾌﾄ予定実績表.企業CD = A_日別時間売上F_" & xJinjiIndex & ".企業CD "
			xSql = xSql & "       AND SVE_ｼﾌﾄ予定実績表.店舗CD = A_日別時間売上F_" & xJinjiIndex & ".店舗CD "
			xSql = xSql & "       AND SVE_ｼﾌﾄ予定実績表.年月日 = SUBSTRING(A_日別時間売上F_" & xJinjiIndex & ".年月日,1,4) + SUBSTRING(A_日別時間売上F_" & xJinjiIndex & ".年月日,6,2) + SUBSTRING(A_日別時間売上F_" & xJinjiIndex & ".年月日,9,2) "
		  'Rev 13.5.29 end
		Next

		xSql = xSql & "         WHERE SESSIONID = '" & apstrSessionID & "' "
		xSql = xSql & "           AND 作成日時 = '" & apstrSysDate & "' "
	    xSql = xSql & "           AND ｻｰﾊﾞｰ名 = '" & agstrServerName & "'"
	    xSql = xSql & "           AND SVE_ｼﾌﾄ予定実績表.企業CD = " & xTaisyoKigyo
	    xSql = xSql & "           AND SVE_ｼﾌﾄ予定実績表.店舗CD = " & xTaisyoTenpo
		Call csOutputSqlLogDebug("afGetTotal(crw.asp)", xSql, apblnConst_DebugMode)

		'SQL実行
		If cfExecSql(xSql) = False Then
			Call csOutputLogTxt(Err.Number, "afGetTotal(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			Call asEditError(SQL_NG)
			Exit Function
		End If
	
	next

	afGetTotal = true
	
End Function


Function afCreateSQL()
'************************************************************************
'*  関数名      : Function afCreateSQL()
'*  機能概要    : 明細取得SQLの作成
'*  引数        : 無し
'*  戻り値      : True:成功 / False:失敗
'*  備考        : 
'*  更新履歴    : Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*              : Rev 13.11.29 出勤時間＆休憩開始時間一致時バグの対応 by 吉村
'*              : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*              : Rev15.9.1 自動チェックツールの判定箇所を修正 by 力久
'*              : Rev15.9.7 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*              : Rev 21.8.9  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by tamura
'************************************************************************
Dim xCnt
Dim xAddIdx			'ｼﾌﾄ出勤時間加算用ｲﾝﾃﾞｯｸｽ
Dim xTimeIdx		'時間用ｲﾝﾃﾞｯｸｽ
Dim xResult

	'----------------------------------------------
	'　結果表示処理(1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ)分岐
	'----------------------------------------------
	If CLng(apintDispMode) = 1 Then
		apstrSql = ""
		apstrSql = apstrSql & "SELECT "
		apstrSql = apstrSql & "   SVE_ｼﾌﾄ予定実績表.部署名称 "
		apstrSql = apstrSql & " , CASE "
		apstrSql = apstrSql & "     WHEN SVE_ｼﾌﾄ予定実績表.社員区分 = '0' Then '社員' "
		apstrSql = apstrSql & "     WHEN SVE_ｼﾌﾄ予定実績表.社員区分 = '1' Then 'パート' "
		apstrSql = apstrSql & "     WHEN SVE_ｼﾌﾄ予定実績表.社員区分 = '2' Then 'ｱﾙﾊﾞｲﾄ' "
		apstrSql = apstrSql & "   End AS 社員区分"
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.社員名称 "

		'ｼﾌﾄ時間の取得
		For xAddIdx = 1 To 9
			apstrSql = apstrSql & ", SVE_ｼﾌﾄ予定実績表.ｼﾌﾄ出勤時間" & xAddIdx
		Next

		'ｼﾌﾄ時間の取得
		For xAddIdx = 1 To 9
			apstrSql = apstrSql & ", SVE_ｼﾌﾄ予定実績表.ｼﾌﾄ退勤時間" & xAddIdx
		Next

		'実績時間の取得
		For xAddIdx = 1 To 9
			apstrSql = apstrSql & ", SVE_ｼﾌﾄ予定実績表.実績出勤時間" & xAddIdx
		Next

		'実績時間の取得
		For xAddIdx = 1 To 9
			apstrSql = apstrSql & ", SVE_ｼﾌﾄ予定実績表.実績退勤時間" & xAddIdx
		Next

		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.ｼﾌﾄ時間 "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.実績時間 "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.ｼﾌﾄ勤務区分名称 "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.勤務区分名称 "

		'合計(来客人数)の取得
		For xTimeIdx = 0 To P_CON_TIME_COUNT
			apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.来客人数_時間別" & xTimeIdx
		next

		'合計(売上実績(千円))の取得
		For xTimeIdx = 0 To P_CON_TIME_COUNT
			apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.売上実績_時間別" & xTimeIdx
		next

		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.所属店舗CD"
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.所属店舗名称 "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.所属部署CD"
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.所属部署名称 "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.ｼﾌﾄ表示不可ﾌﾗｸﾞ"
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.実績表示不可ﾌﾗｸﾞ"
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.店舗名称 "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.企業CD "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.店舗CD "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.部署CD "

		apstrSql = apstrSql & " , CASE WHEN 勤務区分差異.企業CD IS NULL THEN '0' "
		apstrSql = apstrSql & "        ELSE '1' "
		apstrSql = apstrSql & "   END AS 勤務区分 "
		apstrSql = apstrSql & " , CASE WHEN 表示不可ﾌﾗｸﾞ.企業CD IS NULL THEN '0' "
		apstrSql = apstrSql & "        ELSE '1' "
		apstrSql = apstrSql & "   END AS 表示不可ﾌﾗｸﾞ "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.ｼﾌﾄ勤務区分 "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.勤務区分 "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.開始時間 "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.表示用社員CD "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.乖離時間 "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.曜日 "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.年月日 "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.祝祭日ﾌﾗｸﾞ "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.着地予測時間ﾌﾗｸﾞ "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.着地予測時間 "

        '従業員側のSQLにインデックスを合わせる
        apstrSql = apstrSql & ",0 AS 応援表示ﾌﾗｸﾞ"
        apstrSql = apstrSql & ",'' AS 対象期間"

        apstrSql = apstrSql & "," & cfConvertDecimalToSexagesimalSql("SVE_ｼﾌﾄ予定実績表.ｼﾌﾄ時間","ｼﾌﾄ時間_60")
        apstrSql = apstrSql & "," & cfConvertDecimalToSexagesimalSql("SVE_ｼﾌﾄ予定実績表.実績時間","実績時間_60")
        apstrSql = apstrSql & "," & cfConvertDecimalToSexagesimalSql("SVE_ｼﾌﾄ予定実績表.乖離時間","乖離時間_60")
        apstrSql = apstrSql & "," & cfConvertDecimalToSexagesimalSql("SVE_ｼﾌﾄ予定実績表.着地予測時間","着地予測時間_60")
	    apstrSQL = apstrSQL & ",VM_店舗別勤怠設定.時間表示方法"

	Else
		apstrSql = "SELECT * "
		
		'応援元表示区分により、応援元店舗の表示/非表示を設定
		If apstrReqOoEndisp = "1" Then
			'応援元表示区分が「非表示」の場合、表示しない
			apstrSql = apstrSql & " , NULL AS 応援元名称 "
		Else
			'応援元店舗=選択店舗の場合、応援元店舗を表示しない
			apstrSql = apstrSql & " , CASE WHEN (SVE_ｼﾌﾄ予定実績表.所属店舗CD = SVE_ｼﾌﾄ予定実績表.店舗CD) AND "
			apstrSql = apstrSql & "             (SVE_ｼﾌﾄ予定実績表.所属部署CD = SVE_ｼﾌﾄ予定実績表.部署CD) THEN NULL "
			apstrSql = apstrSql & "        ELSE   '応援元店舗名：' +  SVE_ｼﾌﾄ予定実績表.所属店舗名称 + '　　'"
			apstrSql = apstrSql & "             + '応援元部署名：' +  SVE_ｼﾌﾄ予定実績表.所属部署名称 "
			apstrSql = apstrSql & "   END AS 応援元名称 "
		End If
		
		'注意書き表示判断
		If apintChuiMsgFlg Then
			apstrSql = apstrSql & " , 1 AS 注意書き "
		Else
			apstrSql = apstrSql & " , 0 AS 注意書き "
		End If
        apstrSql = apstrSql & "," & cfConvertDecimalToSexagesimalSql("SVE_ｼﾌﾄ予定実績表.ｼﾌﾄ時間","ｼﾌﾄ時間_60")
        apstrSql = apstrSql & "," & cfConvertDecimalToSexagesimalSql("SVE_ｼﾌﾄ予定実績表.実績時間","実績時間_60")
        apstrSql = apstrSql & "," & cfConvertDecimalToSexagesimalSql("SVE_ｼﾌﾄ予定実績表.乖離時間","乖離時間_60")
        apstrSql = apstrSql & "," & cfConvertDecimalToSexagesimalSql("SVE_ｼﾌﾄ予定実績表.着地予測時間","着地予測時間_60")
	    apstrSQL = apstrSQL & ",VM_店舗別勤怠設定.時間表示方法"
	End If
	'********  改ページ処理'
	apstrSql = apstrSql & " , RIGHT('00000000' + CONVERT(VARCHAR,SVE_ｼﾌﾄ予定実績表.企業CD), 8) + RIGHT('0000' + CONVERT(VARCHAR,SVE_ｼﾌﾄ予定実績表.店舗CD), 4) AS 改ページキー "
	apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.開始時間 AS ﾌｯﾀｰ用開始時間 "

	apstrSql = apstrSql & " , CASE WHEN SVE_ｼﾌﾄ予定実績表.企業CD = " & aplngKigyoCd & " THEN 0 "
	apstrSql = apstrSql & "        ELSE SVE_ｼﾌﾄ予定実績表.企業CD "
	apstrSql = apstrSql & "   END AS 並び順企業CD "

	apstrSql = apstrSql & " , CASE WHEN SVE_ｼﾌﾄ予定実績表.店舗CD = SVE_ｼﾌﾄ予定実績表.所属店舗CD THEN 0 "
	apstrSql = apstrSql & "        ELSE SVE_ｼﾌﾄ予定実績表.所属店舗CD "
	apstrSql = apstrSql & "   END AS 並び順店舗CD "

	apstrSql = apstrSql & " , CASE WHEN SVE_ｼﾌﾄ予定実績表.部署CD = SVE_ｼﾌﾄ予定実績表.所属部署CD THEN 0 "
	apstrSql = apstrSql & "        ELSE SVE_ｼﾌﾄ予定実績表.所属部署CD "
	apstrSql = apstrSql & "   END AS 並び順部署CD "

	'** FROM **
	apstrSql = apstrSql & "  FROM SVE_ｼﾌﾄ予定実績表 "

	'勤務区分差異、表示不可ﾌﾗｸﾞを取得
	If CLng(apintDispMode) = 1 Then
		'勤務区分差異
		apstrSql = apstrSql & " LEFT JOIN ( "
		apstrSql = apstrSql & "   SELECT 企業CD "
		apstrSql = apstrSql & "     FROM SVE_ｼﾌﾄ予定実績表 "
		apstrSql = apstrSql & "    WHERE SESSIONID = '" & apstrSessionID & "' "
		apstrSql = apstrSql & "      AND 作成日時 = '" & apstrSysDate & "' "
        apstrSql = apstrSql & "      AND ｻｰﾊﾞｰ名 = '" & agstrServerName & "'"
		'明細HTML表示時は、店舗コード/対象日を条件に含める
		If (apintAddJyoken = "1") Then
			apstrSql = apstrSql & "   AND CONVERT(NUMERIC,RIGHT('00000000' + CONVERT(VARCHAR,企業CD), 8) + RIGHT('0000' + CONVERT(VARCHAR,店舗CD), 4)) = " & apstrSelectTenpoCd
			apstrSql = apstrSql & "   AND 年月日 = '" & Replace(apstrSelectTaisyobi,"/","") & "'"
		End If
		apstrSql = apstrSql & "      AND ｼﾌﾄ勤務区分 <> 勤務区分 "
		apstrSql = apstrSql & " GROUP BY 企業CD "
		apstrSql = apstrSql & " ) 勤務区分差異 "
		apstrSql = apstrSql & " ON SVE_ｼﾌﾄ予定実績表.企業CD = 勤務区分差異.企業CD "

		'表示不可ﾌﾗｸﾞ
		apstrSql = apstrSql & " LEFT JOIN ( "
		apstrSql = apstrSql & "   SELECT 企業CD "
		apstrSql = apstrSql & "     FROM SVE_ｼﾌﾄ予定実績表 "
		apstrSql = apstrSql & "    WHERE SESSIONID = '" & apstrSessionID & "' "
		apstrSql = apstrSql & "      AND 作成日時 = '" & apstrSysDate & "' "
        apstrSql = apstrSql & "      AND ｻｰﾊﾞｰ名 = '" & agstrServerName & "'"
		'明細HTML表示時は、店舗コード/対象日を条件に含める
		If (apintAddJyoken = "1") Then
			apstrSql = apstrSql & "   AND CONVERT(NUMERIC,RIGHT('00000000' + CONVERT(VARCHAR,企業CD), 8) + RIGHT('0000' + CONVERT(VARCHAR,店舗CD), 4)) = " & apstrSelectTenpoCd
			apstrSql = apstrSql & "   AND 年月日 = '" & Replace(apstrSelectTaisyobi,"/","") & "'"
		End If
		apstrSql = apstrSql & "      AND ｼﾌﾄ表示不可ﾌﾗｸﾞ+ 実績表示不可ﾌﾗｸﾞ > 0 "
		apstrSql = apstrSql & " GROUP BY 企業CD "
		apstrSql = apstrSql & " ) 表示不可ﾌﾗｸﾞ "
		apstrSql = apstrSql & " ON SVE_ｼﾌﾄ予定実績表.企業CD = 表示不可ﾌﾗｸﾞ.企業CD "
	End If

	'店舗別勤怠設定
    apstrSQL = apstrSQL & " LEFT JOIN VM_店舗別勤怠設定 ON "
	apstrSQL = apstrSQL & "      SVE_ｼﾌﾄ予定実績表.企業CD = VM_店舗別勤怠設定.企業CD  "
	apstrSQL = apstrSQL & " AND  SVE_ｼﾌﾄ予定実績表.店舗CD = VM_店舗別勤怠設定.店舗CD  "
	'店舗部署設定
	apstrSQL = apstrSQL & " LEFT JOIN M_店舗部署設定 ON "
	apstrSQL = apstrSQL & "      SVE_ｼﾌﾄ予定実績表.企業CD = M_店舗部署設定.企業CD  "
	apstrSQL = apstrSQL & " AND  SVE_ｼﾌﾄ予定実績表.店舗CD = M_店舗部署設定.店舗CD  "
	apstrSQL = apstrSQL & " AND  SVE_ｼﾌﾄ予定実績表.部署CD = M_店舗部署設定.部署CD  "

	apstrSql = apstrSql & " WHERE SVE_ｼﾌﾄ予定実績表.SESSIONID = '" & apstrSessionID & "' "
	apstrSql = apstrSql & "   AND SVE_ｼﾌﾄ予定実績表.作成日時 = '" & apstrSysDate & "' "
    apstrSql = apstrSql & "   AND SVE_ｼﾌﾄ予定実績表.ｻｰﾊﾞｰ名 = '" & agstrServerName & "'"
	'------------------------------------------------------
	'明細HTML表示時は、店舗コード/対象日を条件に含める
	'------------------------------------------------------
	If (apintAddJyoken = "1") Then
		apstrSql = apstrSql & "   AND CONVERT(NUMERIC,RIGHT('00000000' + CONVERT(VARCHAR,SVE_ｼﾌﾄ予定実績表.企業CD), 8) + RIGHT('0000' + CONVERT(VARCHAR,SVE_ｼﾌﾄ予定実績表.店舗CD), 4)) = " & apstrSelectTenpoCd
		apstrSql = apstrSql & "   AND 年月日 = '" & Replace(apstrSelectTaisyobi,"/","") & "'"
	End If

	'** ORDER BY **
	'応援元店舗区分が「表示」の場合
	If apstrReqOoEndisp = "0" Then
		apstrSql = apstrSql & " ORDER BY 改ページキー,SVE_ｼﾌﾄ予定実績表.年月日 " 
		apstrSql = apstrSql & "        , 並び順企業CD "
		apstrSql = apstrSql & "        , 並び順店舗CD "
        apstrSQL = apstrSQL & "        , CASE WHEN VM_店舗別勤怠設定.部署管理単位 = 1 THEN M_店舗部署設定.部署表示順"
        apstrSQL = apstrSQL & "          ELSE 0 END"
		apstrSql = apstrSql & "        , 並び順部署CD "
		apstrSql = apstrSql & "        , SVE_ｼﾌﾄ予定実績表.店舗CD "
		apstrSql = apstrSql & "        , SVE_ｼﾌﾄ予定実績表.部署CD "
	Else
 		apstrSql = apstrSql & " ORDER BY 並び順企業CD ASC "
		apstrSql = apstrSql & "        , SVE_ｼﾌﾄ予定実績表.年月日 "
		apstrSql = apstrSql & "        , SVE_ｼﾌﾄ予定実績表.店舗CD "
        apstrSQL = apstrSQL & "        , CASE WHEN VM_店舗別勤怠設定.部署管理単位 = 1 THEN M_店舗部署設定.部署表示順"
        apstrSQL = apstrSQL & "          ELSE 0 END"
		apstrSql = apstrSql & "        , SVE_ｼﾌﾄ予定実績表.部署CD "
	End If
	apstrSql = apstrSql & "        , SVE_ｼﾌﾄ予定実績表.社員区分 "
	apstrSql = apstrSql & "        , SVE_ｼﾌﾄ予定実績表.表示用社員CD "
	Call csOutputSqlLogDebug("afCreateSQL(crw.asp)", apstrSql, apblnConst_DebugMode)
	
	If apintDispMode = 1 Then
	'明細の場合ﾃﾞｰﾀを取得
		Select Case cfMkArraySearchData(apstrSql, xCnt, apstrMeisaiData, False)
		Case SQL_DATA_NONE
		'データ無し処理
			Call asEditError(SQL_DATA_NONE)
			Exit Function
		Case SQL_NG
		'Dbエラー時処理
			Call asEditError(SQL_NG)
			Call csOutputLogTxt(Err.Number, "afCreateSQL(crw.asp):" & Err.Description & "【SQL】" & apstrSql, "Error", apstrPgID)
			Exit Function
		End Select
	Else
		'帳票データの存在チェック
		xResult = csIsReportDataExist(apstrSql, False)
		Select Case xResult
			Case SQL_NG
				'SQLエラー
				Call asEditError(SQL_NG)
				Call csOutputLogTxt(Err.Number, "afCreateSQL(crw.asp):" & Err.Description & "【SQL】" & apstrSql, "Error", apstrPgID)
				Exit Function
			Case SQL_DATA_NONE
				'データ無し
				Call asEditError(SQL_DATA_NONE)
				Exit Function
		End Select
	End If

	afCreateSQL = True


End Function


Function afOpenReportHTML()
'************************************************************************
'*  関数名　　: Function afOpenReportHTML() 
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*            : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*            : Rev15.9.1 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
	Dim xobjSvf		'帳票エンジン
	Dim xSql
	
On Error Resume Next
	
	afOpenReportHTML = False
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	If apintReqHyojiJoken = "0" Then
  '【日別】
		If apintReqKairiTime = "1" Then
			xobjSvf.pLayoutFileName = "ter101.xml"
		Else
			xobjSvf.pLayoutFileName = "ter100.xml"
		End If
	Else
  '【従業員別】
  		If apintReqKairiTime = "1" And apintReqChakuchi = "1" Then
  			xobjSvf.pLayoutFileName = "ter105.xml"
  		ElseIf apintReqChakuchi = "1" Then
  			xobjSvf.pLayoutFileName = "ter104.xml"
  		ElseIf apintReqKairiTime = "1" Then
			xobjSvf.pLayoutFileName = "ter103.xml"
		Else
			xobjSvf.pLayoutFileName = "ter102.xml"
		End If
  	End If
		
	'データ抽出SQL
	xobjSvf.pSql = apstrSql
	
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	

	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CLng(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(false, apstrSysDate)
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
			jOption = jOption + ',Top = 50'
			jOption = jOption + ',menubar = no'
			jOption = jOption + ',Toolbar = no'
			jOption = jOption + ',location = no'
			jOption = jOption + ',status = no'
			jOption = jOption + ',resizable = yes'
			jOption = jOption + ',scrollbars = no'
			SubPdfWin = window.open('../ter100/pop_pdf.asp?hidPdfName=<%=fName%>','',jOption)
			
		//-->
		</script>

<%		
	Else
		'出力ｴﾗｰ
		Call SEndRunReportError()
	End If

	afOpenReportHTML = True
	
	
End Function


Function afGetDateData()
'************************************************************************
'*  関数名      : Function afGetDateData()
'*  機能概要    : 明細の対象日セレクトボックス内容を取得する
'*  引数        : 無し
'*  戻り値      : True:成功 / False:失敗
'*  備考        : 
'*  更新履歴    : Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*              : Rev 13.11.29 出勤時間＆休憩開始時間一致時バグの対応 by 吉村
'************************************************************************
Dim xSql
Dim xCnt
Dim xResult

	afGetDateData = False

	'SQL作成
	xSql = "SELECT "
	xSql = xSql & "   年月日"
	xSql = xSql & "  ,対象日"
	xSql = xSql & " FROM SVE_ｼﾌﾄ予定実績表 "
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
    xSql = xSql & "   AND ｻｰﾊﾞｰ名 = '" & agstrServerName & "'"
	xSql = xSql & " GROUP BY "
	xSql = xSql & "   年月日"
	xSql = xSql & "  ,対象日"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "    対象日"
	Call csOutputSqlLogDebug("afGetDateData(crw.asp)", xSql, apblnConst_DebugMode)
	
	'SQL実行
	xResult = cfMkArraySearchData(xSql,xCnt,apstrSelTaisyobiData,False)
	Select Case xResult
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetDateData(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			asEditError(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
			asEditError(SQL_DATA_NONE)
			Exit Function
	End Select

	apintTaisyobiCnt = xCnt -1

	If Cstr(apstrSelectTaisyobi) = "" Then
		'初回起動時の場合、検索対象の対象日を設定
		apstrSelectTaisyobi = Cstr( Left(apstrSelTaisyobiData(0,0),4) & "/" & Mid(apstrSelTaisyobiData(0,0),5,2) & "/" & Right(apstrSelTaisyobiData(0,0),2))
	
	End If

	'日付指定の場合、対象日設定
	If apintReqJoken = "0" And apintReqHyojiJoken <> "1" Then
		apstrSelectTaisyobi = apstrReqFromDate
	End If

	afGetDateData = True

End Function


Function afGetTenpoData()
'************************************************************************
'*  関数名      : function afGetTenpoData()
'*  機能概要    : 明細の店舗セレクトボックス内容を取得する
'*  引数        : 無し
'*  戻り値      : True:成功 / False:失敗
'*  備考        : 
'*  更新履歴    : Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*              : Rev 13.11.29 出勤時間＆休憩開始時間一致時バグの対応 by 吉村
'*              : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*              : Rev15.9.1 自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 21.8.9  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by tamura
'************************************************************************
Dim xSql
Dim xCnt
Dim xResult

	afGetTenpoData = False

	'本部ログイン時以外は店舗セレクト非表示のため、データの取得を行わない
	If CLng(apintKbn) <> 1 Then
		apstrSelectTenpoCd = Right("00000000" & aplngKigyoCd, 8) & Right("0000" & aplngTenpoCd, 4)

        '画面遷移用に店舗INDEXを取得
        If Not afGetSelTenpoIndex(apintFcKbn, aplngKigyoCd, aplngTenpoCd, apstrLogonId, aplngKigyoCd) Then
            Exit Function
        End If

		afGetTenpoData = True
		Exit Function
	End If

	'SQL作成
	xSql = "SELECT "
	xSql = xSql & "   店舗CD"
	xSql = xSql & " , 店舗名称"
	xSql = xSql & " , 企業CD"
	xSql = xSql & " FROM SVE_ｼﾌﾄ予定実績表 "
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
    xSql = xSql & "   AND ｻｰﾊﾞｰ名 = '" & agstrServerName & "'"
	If apintReqHyojiJoken = "0" Then
	'【日別】
		xSql = xSql & "   AND 年月日 = '" & Replace(apstrSelectTaisyobi,"/","") & "'"
	Else
	'【従業員別】
		xSql = xSql & "   AND 表示用社員CD = '" & apstrTaisyoEmployee & "' "
	End If
	xSql = xSql & " GROUP BY "
	xSql = xSql & "    年月日 "
	xSql = xSql & "   ,企業CD "
	xSql = xSql & "   ,店舗CD "
	xSql = xSql & "   ,店舗名称 "
	xSql = xSql & " ORDER BY"
	xSql = xSql & "     CASE WHEN 企業CD = " & aplngKigyoCd & " THEN 0 ELSE 企業CD END "
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 年月日"
	Call csOutputSqlLogDebug("afGetTenpoData(crw.asp)", xSql, apblnConst_DebugMode)
	
	'SQL実行
	xResult = cfMkArraySearchData(xSql,xCnt,apstrSelTenpoData,False)
	Select Case xResult
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetTenpoData(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			asEditError(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
			asEditError(SQL_DATA_NONE)
			Exit Function
	End Select

	apintTenpoCnt = xCnt -1

	If Cstr(apstrSelectTenpoCd) = "" Then
		'初回起動時の場合、検索対象の店舗CDを設定
		apstrSelectTenpoCd = Right("00000000" & apstrSelTenpoData(2,0), 8) & Right("0000" & apstrSelTenpoData(0,0), 4)
	End If

    '画面遷移用に店舗INDEXを取得
    If Not afGetSelTenpoIndex(apintFcKbn, aplngKigyoCd, CLng(Right(apstrSelectTenpoCd, 4)), apstrLogonId, Clng(Left(apstrSelectTenpoCd, 8))) Then
        Exit Function
    End If

	'ｼﾞｰ・ｻﾞｰの場合は表示企業名称を取得
	If CLng(apintFcKbn) = 1 Or CLng(apintFcKbn) = 2 Then
		If Not(afGetKigyoNm(Left(apstrSelectTenpoCd, 8))) Then
			Exit Function
		End If
	End If

	afGetTenpoData = True

End Function
%>

<%
Function afGetKigyoNm(xKigyoCd)
'************************************************************************
'*  関数名      : function afGetKigyoNm()
'*  機能概要    : 企業名取得(ｼﾞｰ・ｻﾞｰのみ)
'*  引数        : xKigyoCd : 企業CD
'*  戻り値      : True:成功 / False:失敗
'*  備考        : 
'*  更新履歴    : Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*              : Rev 13.11.29 出勤時間＆休憩開始時間一致時バグの対応 by 吉村
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	'初期化
	afGetKigyoNm = False
	
	xSql = "SELECT 企業略称 FROM M_企業 WHERE CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)) = " & xKigyoCd & " "
	Call csOutputSqlLogDebug("afGetKigyoNm(crw.asp)", xSql, apblnConst_DebugMode)
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetKigyoNm(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			asEditError(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
			asEditError(SQL_DATA_NONE)
			Exit Function
	End Select

	apstrDispKigyoNm = xData(0,0)

	afGetKigyoNm = True

End Function


Function afGetDispTime()
'************************************************************************
'*  関数名      : Function afGetDispTime()
'*  機能概要    : VM_店舗別勤怠設定よりﾃﾞｰﾀ取得
'*  引数        : 無し
'*  戻り値      : True:成功 / False:失敗
'*  備考        : 
'*  更新履歴    : Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*              : Rev 13.11.29 出勤時間＆休憩開始時間一致時バグの対応 by 吉村
'************************************************************************
Dim xSql

	afGetDispTime = False
	
	'----------------------------------------------
	'　VM_店舗別勤怠設定より開始時間を取得
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "   開始時間 "
	xSql = xSql & "  FROM VM_店舗別勤怠設定 "
	xSql = xSql & " WHERE CONVERT(NUMERIC,RIGHT('00000000' + CONVERT(VARCHAR,企業CD), 8) + RIGHT('0000' + CONVERT(VARCHAR,店舗CD), 4)) = " & apstrSelectTenpoCd
	Call csOutputSqlLogDebug("afGetDispTime(crw.asp)", xSql, apblnConst_DebugMode)
	
	Select Case cfGetSearchData(xSql, apstrTenpoStartTime, False)
	Case SQL_DATA_NONE
	'データ無し処理
		Call asEditError(SQL_DATA_NONE)
		Exit Function
	Case SQL_NG
	'Dbエラー時処理
		Call asEditError(SQL_NG)
		Call csOutputLogTxt(Err.Number, "afGetDispTime(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		Exit Function
	End Select

	afGetDispTime = True

End Function

Function afGetSelTenpoIndex(xintMode, xstrLogonKigyoCd, xstrLogonTenpoCd, xstrLogonUserId, xstrSelKigyoCd)
'************************************************************************
'*  関数名		: Function afGetSelTenpoIndex()
'*  機能概要	: 店舗INDEXを取得する
'*  引数		: xintMode	       : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*				: xstrLogonKigyoCd : ログオン企業CD
'*				: xstrLogonTenpoCd : 選択店舗CD
'*				: xstrLogonUserId  : ログオンユーザID
'*				: xstrSelKigyoCd   : 選択企業CD
'*  戻り値		: 選択店舗のインデックス
'*  備考		: selectbox\tenpo\TenpoSelect.aspをコピー
'*  更新履歴	: Rev 15.1.16 新規作成 by 内田
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	
	afGetSelTenpoIndex = False

	xSql = ""
	xSql = xSql & "SELECT 表示順"
	xSql = xSql & "  FROM " & cfGetTargetMasterTableName(xintMode) & " WK_TBL"
	xSql = xSql & " WHERE WK_TBL.ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
	If xintMode = 3 Then
		xSql = xSql & "   AND WK_TBL.ﾛｸﾞｵﾝﾕｰｻﾞID = '" & xstrLogonUserId & "'"
	End If
	xSql = xSql & "   AND WK_TBL.表示企業CD = " & xstrSelKigyoCd
	xSql = xSql & "   AND WK_TBL.表示店舗CD = " & xstrLogonTenpoCd
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xTempCnt,xTempTbl,False)
	Case SQL_DATA_NONE
	'データ無し処理
		Call asEditError(SQL_DATA_NONE)
		Exit Function
	Case SQL_NG
	'Dbエラー時処理
		Call asEditError(SQL_NG)
		Call csOutputLogTxt(Err.Number, "afGetSelTenpoIndex(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		Exit Function
	Case SQL_SUCCESS
			apSelTenpoIndex = Trim(CStr(xTempTbl(0, 0)))
	End Select

	afGetSelTenpoIndex = True
	
End Function
%>

<%
Sub asMakeKensakuInfoHTML()
'************************************************************************
'*  関数名　　: Sub asMakeKensakuInfoHTML() 
'*  機能概要　: 明細HTML作成(検索条件表示部)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*            : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*  　　　　　: Rev 15.1.16 勤怠シフト改修５次 by 内田
'*            : Rev15.9.1 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************	
Dim xSort
Dim xSelectIdx
Dim xVal
Dim xDispPDFTbl		'PDF出力ﾎﾞﾀﾝﾃｰﾌﾞﾙ表示切替
Dim xDispPDFAll		'PDF(全ﾃﾞｰﾀ出力)ﾎﾞﾀﾝ表示切替
Dim xDispPDFSel		'PDF(選択ﾃﾞｰﾀ出力)ﾎﾞﾀﾝ表示切替
Dim xDispPDF		'PDF(ﾃﾞｰﾀ出力)ﾎﾞﾀﾝ表示切替
Dim xDispReturn		'戻るﾎﾞﾀﾝ表示切替
Dim xDataCount		'ﾃﾞｰﾀ件数(日付指定/期間指定)

Dim apblnBackBtn
Dim apblnNextBtn
Dim apblnBtnTable
Dim xIdx
Dim xstrMeisaiDate

	
	'次へ/前へボタン表示制御
	'初期化
	apblnBackBtn = "hidden"
	apblnNextBtn = "hidden"
	apblnBtnTable = "display:none;"	
	
	'店舗セレクトボックスが表示される場合
	If ((apintReqJoken = "0") Or _
	    (apintReqJoken = "1") And (apstrReqFromDate = apstrReqToDate)) And _ 
	   (CLng(apintKbn) = 1 Or CLng(apintFcKbn) = 1 Or CLng(apintFcKbn) = 2) Then 
		'店舗セレクトボックスの現在選択されているデータ位置を取得
		For xIdx = 0 To apintTenpoCnt
			xVal = Right("00000000" & apstrSelTenpoData(2,xIdx), 8) & Right("0000" & apstrSelTenpoData(0,xIdx), 4)
			If Cstr(xVal) = Cstr(apstrSelectTenpoCd) Then 
				xSelectIdx = xIdx
			End If
		Next
	
		'現在の選択位置が0よりも大きい場合は、「前へ」を表示
		If 0 < xSelectIdx Then
			apblnBackBtn = "visible"
		End If 
	
		'現在の選択位置が総選択肢件数よりも小さい場合は、「次へ」を表示
		If xSelectIdx < apintTenpoCnt Then
			apblnNextBtn = "visible"
		End If
	End If

	'期間指定の場合、選択対象日設定
	If apintReqJoken = "1" And (apstrReqFromDate <> apstrReqToDate) Then
		'対象日セレクトボックスの現在選択されているデータ位置を取得
		For xIdx = 0 To apintTaisyobiCnt
			xVal = Left(apstrSelTaisyobiData(0,xIdx),4) & "/" & Mid(apstrSelTaisyobiData(0,xIdx),5,2) & "/" & Right(apstrSelTaisyobiData(0,xIdx),2)
			If Cstr(xVal) = Cstr(apstrSelectTaisyobi) Then 
				xSelectIdx = xIdx
			End If
		Next
	
		'現在の選択位置が0よりも大きい場合は、「前へ」を表示
		If 0 < xSelectIdx Then
			apblnBackBtn = "visible"
		End If 
	
		'現在の選択位置が総選択肢件数よりも小さい場合は、「次へ」を表示
		If xSelectIdx < apintTaisyobiCnt Then
			apblnNextBtn = "visible"
		End If
	End If

	
	'いずれかのボタンが表示されている場合はボタン領域を表示
	If apblnBackBtn = "visible" Or apblnNextBtn = "visible" Then
		apblnBtnTable = "display:block;"
	End If
	
	'PDF出力ﾎﾞﾀﾝ表示制御
	xDispPDFTbl = "display:none;"
	xDispPDFAll = "display:none;"
	xDispPDFSel = "display:none;"
	xDispPDF = "display:none;"
	xDispReturn = "display:none;"

	'期間指定の場合
	If apintReqJoken = "1" And (apstrReqFromDate <> apstrReqToDate) Then
		xDataCount = apintTaisyobiCnt
	Else
		xDataCount = apintTenpoCnt
	End If

	'複数ﾃﾞｰﾀ存在する場合
	If xDataCount > 0 Then
		xDispPDFAll = "display:block;"
		xDispPDFSel = "display:block;"
	Else
		'対象が1件の場合、「データ出力」ﾎﾞﾀﾝを表示
		xDispPDF = "display:block;"
	End If
	
	If xDispPDFAll = "display:block;" Or xDispPDFSel = "display:block;" Or xDispPDF = "display:block;" Then
		xDispPDFTbl = "display:block;"
	End If
	
	If apintReturnbtnFlg = "1" Then
		xDispReturn = "display:block;"
	End If
	
%>
<!-- ページ遷移用hidden -->
  <input type="hidden" name="hidSelPos" value="<%=xSelectIdx%>">
  <input type="hidden" name="hidReqSelBusyoCd" value="<%=apstrReqSelBusyoCd%>">
  <input type="hidden" name="hidReqEmployee" value="<%=apstrReqEmployee%>">
  <input type="hidden" name="hidTenpoIndex" value="<%=apSelTenpoIndex%>">
  <input type="hidden" name="hidSelKigyoCD" value="<%=CLng(Left(apstrSelectTenpoCd, 8))%>">
  
  
<div id="divMeisai_jouken" style="width:750px;">
<br>
<!-- 前へ / 次へ ボタン -->	
	<table style="<%=apblnBtnTable%>">
		<tr>
			<td>
				<img src="<%=G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_butTon img_left" id="btnPrevData" alt="前のデータ"
				     onclick="asjBtnMovePage('0');" style="visibility:<%=apblnBackBtn%>" />
			</td>  
			<td>
				<img src="<%=G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_butTon img_right" id="btnNextData" alt="次のデータ"
				     onclick="asjBtnMovePage('1');" style="visibility:<%=apblnNextBtn%>" />
			</td>
		</tr>
	</table>

<!-- 検索条件表示部 -->
	<div class="divKensakuFrame" >
	<table class="tbl_link">
        
<%
		'日付指定/対象期間でFrom-Toが同じ場合、対象日設定
		If (apintReqJoken = "0") Or _
		   ((apintReqJoken = "1") And (apstrReqFromDate = apstrReqToDate)) Then
		   
			'画面表示日付の編集
			xstrMeisaiDate = left(apstrReqFromDate,4) & "年" & mid(apstrReqFromDate,6,2) & "月" & right(apstrReqFromDate,2) & "日" & _
							  "(" & Format(apstrReqFromDate,"aaa") & ")"
%>
			<tr>
				<td width="60px">対象日</td>
				<td width="650px">：&nbsp;&nbsp;<%=xstrMeisaiDate%></td>
			</tr>
			<input type="hidden" id="selDate_meisai" name="selDateMeisai" value="<%=apstrReqFromDate%>">
<%
		Else
%>
			<tr>
				<td width="60px">対象日</td>
			    <td width="650px">：&nbsp;
					<select id="selDate_meisai" name="selDateMeisai" class="sel_MeisaiDate" onchange="asjSelMeisaiDateChange(this.value)">
					<%	For xIdx = 0 To apintTaisyobiCnt
							xVal = Left(apstrSelTaisyobiData(0,xIdx),4) & "/" & Mid(apstrSelTaisyobiData(0,xIdx),5,2) & "/" & Right(apstrSelTaisyobiData(0,xIdx),2)
							If Cstr(xVal) = Cstr(apstrSelectTaisyobi) Then  %>
								<option value="<%=xVal%>" selected>
								  <%=apstrSelTaisyobiData(1, xIdx)%></option>
			         <%     Else %>
						        <option value="<%=xVal%>">
						          <%=apstrSelTaisyobiData(1, xIdx)%></option>
			          <%    End If %>
			       <%   Next %>
					</select>
			    </td>
			</tr>
<%
		End If
%>

<%  'FCｼﾞｰ・ｻﾞｰ時、企業名を表示する
		If (CLng(apintFcKbn) = 1 or CLng(apintFcKbn) = 2) Then 
%>
			<tr>
			    <%  If CLng(apintFcKbn) = 1 Then %>
					<td>企業名(R)</td>
			    <%  Else %>
					<td>企業名(E)</td>
			    <%  End If %>
			    
			    <td colspan="3">：&nbsp;&nbsp;<%=apstrDispKigyoNm%></td>
			</tr>
	<%  End If %>		  
	<%
	If ((apintReqJoken = "0") Or _
	    (apintReqJoken = "1") And (apstrReqFromDate = apstrReqToDate)) And _ 
	   (CLng(apintKbn) = 1 Or CLng(apintFcKbn) = 1 Or CLng(apintFcKbn) = 2) Then 
	%>
		<tr>
			<td>店舗名</td>
		    <td>：&nbsp;
				<select id="selTenpo_meisai" name="selTenpoMeisai" class="sel_MeisaiTenpo" onchange="asjSelMeisaiTenpoChange(this.value)">
				<%	For xIdx = 0 To apintTenpoCnt
						xVal = Right("00000000" & apstrSelTenpoData(2,xIdx), 8) & Right("0000" & apstrSelTenpoData(0,xIdx), 4)
						If cstr(xVal) = cstr(apstrSelectTenpoCd) Then  %>
							<option value="<%=xVal%>" selected>
							  <%=apstrSelTenpoData(1, xIdx)%></option>
	             <%     Else %>
					        <option value="<%=xVal%>">
					          <%=apstrSelTenpoData(1, xIdx)%></option>
	              <%    End If %>
	           <%   next %>
				</select>
		    </td>
		</tr>
	<%  Else %>
	<%
			If apintReqJoken = "1" And _
			   CLng(apintKbn) = 1 Then
	%>
				<tr>
					<td>店舗名</td>
					<td>：&nbsp;&nbsp;<%=apstrMeisaiData(P_CON_COL_TENPO, 0)%></td>
				</tr>
	<%
			End If
	%>
		<input type="hidden" id="selTenpo_meisai" name="selTenpoMeisai" value="<%=apstrSelectTenpoCd%>">
	<%  End If %>
		</table>
	</div>
	
	<!-- PDF出力ﾎﾞﾀﾝ表示 -->
	<br>
	<table width="100%">
	  <tr><td>
		<table style="<%=xDispPDFTbl%>">
			<tr>
				<!-- 全データ出力 -->
				<td style="<%=xDispPDFAll%>">
					<img src="<%=G_CON_IMG_BTN_ALLDATA_PDF%>" class="img_butTon" id="btnOutPDFAll" alt="全データ出力"
					onclick="asjOutPDFAllOnClick();" />&nbsp;&nbsp;&nbsp;
				</td>
				<!-- 選択データ出力 -->
				<td style="<%=xDispPDFSel%>">
					<img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_butTon" id="btnOutPDF" alt="選択データ出力"
					onclick="asjOutPDFOnClick_Hibetu();" />
				</td>
				<!-- データ出力 -->
				<td style="<%=xDispPDF%>">
					<img src="<%=G_CON_IMG_BTN_DATA_PDF%>" class="img_butTon" id="btnOutPDFTenpo" alt="データ出力"
					onclick="asjOutPDFOnClick_Hibetu();" />
				</td>
			</tr>
		</table>
	  </td><td  class="cell_right">
		<table style="<%=xDispReturn%>">
			<tr>
				<!-- 戻る -->
				<td>
					<img src="<%=G_CON_IMG_BTN_SUB_RETURN%>" class="img_butTon" id="btnReturn" alt="戻る"
						onclick="asClickNameLink(2,0,1,0,0,0)"/>
				</td>
			</tr>
		</table>
	  </td></tr>
	</table>

	<!-- 引継用隠し項目 -->
	<input type="hidden" name="hidWkCreateDate" value="<%=apstrSysDate%>">
	<input type="hidden" name="hidselTenpo" value="<%=apstrReqSelTenpoCd%>">
	
	<input type="hidden" name="hidselMeisaiTenpo" value="<%=apstrSelectTenpoCd%>">
	<input type="hidden" name="hidselMeisaiDate" value="<%=apstrSelectTaisyobi%>">
	<input type="hidden" name="hidselMeisaiEmployee" value="<%=aplngReqEmployeeCD %>">
	<input type="hidden" name="hidJoken" value="<%=apintReqJoken%>">
	
	<input type="hidden" name="hidOoenDisp" value="<%=apstrReqOoEndisp%>">
	<input type="hidden" name="hidGetdo_meisai"   value="<%=apstrReqGetudoDate%>">
	
<%
    '★画面遷移時戻ってくるためにPageMoveUtilにデータを設定する
    Call apPageMoveUtil.SetItem("strKiten", Request("kitenbi"))
    Call apPageMoveUtil.SetItem("strReqSelKigyoCd", apstrReqSelKigyoCd)
    Call apPageMoveUtil.SetItem("strReqSelTenpoCd", apYjtTenpoList)
    Call apPageMoveUtil.SetItem("strReqSelBusyoCd", apstrReqSelBusyoCd)
    Call apPageMoveUtil.SetItem("strSelectTenpoCd", apstrSelectTenpoCd)
    Call apPageMoveUtil.SetItem("strSelectTaisyobi", apstrSelectTaisyobi)
    Call apPageMoveUtil.SetItem("strTaisyoEmployee", apstrTaisyoEmployee)
    Call apPageMoveUtil.SetItem("strReqFromDate", apstrKensakuFromDate)
    Call apPageMoveUtil.SetItem("strReqToDate", apstrKensakuToDate)
    Call apPageMoveUtil.SetItem("strReqGetudoDate", apstrReqGetudoDate)
    Call apPageMoveUtil.SetItem("strReqEmployee", apstrReqEmployee)
    Call apPageMoveUtil.SetItem("strReqOoEndisp", apstrReqOoEndisp)
    Call apPageMoveUtil.SetItem("strReqBudRet", apstrReqBudRet)
    Call apPageMoveUtil.SetItem("intReqHyojiJoken", apintReqHyojiJoken)
    Call apPageMoveUtil.SetItem("lngReqEmployeeCD", aplngReqEmployeeCD)
%>
	<input type="hidden" name="hidWkBackInfo"   value="<% cwStr(apPageMoveUtil.GetStringPageInfo()) %>">

<%
End sub
%>

<%
Sub asMakeMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMakeMeisaiHTML() 
'*  機能概要　: 明細HTML作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*            : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*            : Rev15.9.1 自動チェックツールの判定箇所を修正 by 力久
'*            : Rev15.9.7 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*            : Rev 17.8.7 【保守対応】乖離時間の表示誤り対応 by 末永
'************************************************************************
Dim xIdx
Dim xIdx_1
Dim xIdx_2
Dim xIdx_3
Dim xCalcDate					'表示時間計算用日付(固定値+M_ｼﾌﾄ基本の開始時間)
Dim xCalcTime					'画面表示計算用
Dim xDispTime					'表示時間(M_ｼﾌﾄ基本より取得)
Dim xLine()						'ラインの配列
Dim xLineCount					'ラインの配列数
Dim xBusyoName					'部署名称表示用(ﾏｯﾁﾝｸﾞ)
Dim xBusyoDisp					'部署名称表示用(画面表示)

Dim xKinmuKbn_ShIft				'ｼﾌﾄ勤務区分
Dim xKinmuKbn_Jisseki			'勤務区分

Dim xKinmuKbn					'勤務区分

Dim xKinmuDispFlg				'勤務区分差異説明表示ﾌﾗｸﾞ(0:説明なし、1:説明あり)
Dim xErrLabelDispFlg			'10件以上ｴﾗｰﾗﾍﾞﾙ説明表示ﾌﾗｸﾞ(0:説明なし、1:説明あり)
Dim xErrDisp					'ｴﾗｰ表示用(「※」「勤」)
Dim xErrDispFlg					'ｴﾗｰ表示判定用ﾌﾗｸﾞ
Dim xErrDispCenter				'ｴﾗｰ文言表示内容(中央)
Dim xErrDispFooter				'ｴﾗｰ文言表示内容(フッター)
Dim xErrLabelDispFlg_Shift		'ｼﾌﾄｴﾗｰ
Dim xErrLabelDispFlg_Jisseki	'実績ｴﾗｰ

Dim xSyozokuTenpoBusyo			'所属店舗部署
Dim xTenpoBusyo					'店舗部署
Dim xOuen_Hikaku				'応援店舗比較用
Dim xKairiTime        			'乖離時間表示内容

'---------------------------------
' 合計計算用
Dim xShIftGokei(23)				'ｼﾌﾄ合計計算用
Dim xJissekiGokei(23)			'実績合計計算用
Dim xCalcGokei					'合計計算用
Dim xCalc						'計算用(人時接客数、人時売上高)
Dim xUriageGokei_Cal
Dim xJissekiGokei_Cal
Dim xRaikyakuGokei_Cal
'---------------------------------

Dim xOoenTenpoDisp				'応援店舗名称表示用(画面表示)
Dim xMatchTenpoBusyoKigyo		'検索結果のﾘｽﾄで選択された企業ｺｰﾄﾞ＋店舗ｺｰﾄﾞ＋部署ｺｰﾄﾞ
Dim xTableWidth
Dim xColWidth

%>

<%
If cfEqDeviceType(G_CON_DEVICE_PC) Then
	xTableWidth = "1570"
Else
	xTableWidth = "1800"
End If
%>

<Form name="frmMeisai">
<!-- 検索条件部作成 -->
  <%'【日別】
 	Call asMakeKensakuInfoHTML%>
	<input type="hidden" id="hidstrSyainNm" value="<%= apstrSyainNm %>">
<%
xKinmuDispFlg = apstrMeisaiData(P_CON_COL_KINMU_SAI_KEI, 0)
xErrLabelDispFlg = apstrMeisaiData(P_CON_COL_ERROR_KEI, 0)
xErrDispFlg = afChkErrDisp()
%>
<!-- 明細部 -->

	<div id="divMeisaiTable">

	<table width="<%=xTableWidth%>px">
	<tr><td>
		<table align="right">
		<tr>
			<%If apWeekShihutoInputSeniFlg Then%>
			<td width="150px" class="cell_left" rowspan="2" nowrap><a href="#" id="idLinkWeekShift" onclick="asClickWeekShiftLink()">期間シフト入力へ遷移</a></td>
			<%End If%>
			<%If apShihutoInputSeniFlg Then%>
			<td width="120px" class="cell_left" rowspan="2" nowrap><a href="#" id="idLinkShift" onclick="asClickShiftLink()">シフト入力へ遷移</a></td>
			<%End If%>
			<td width="40px" class="cell_right" bgcolor="#00ffff" nowrap>&nbsp;</td>
			<td width="30px" class="cell_right" nowrap>&nbsp;…&nbsp;</td>
			<td width="60px" class="cell_right" nowrap>ｼﾌﾄ時間</td>
		</tr>
		<tr>
			<td class="cell_right" bgcolor="#0000ff" nowrap>&nbsp;</td>
			<td class="cell_right" nowrap>&nbsp;…&nbsp;</td>
			<td class="cell_right" nowrap>実績時間</td>
		</tr>
		</table>	
	</td></tr>
	</table>	

	<table width="<%=xTableWidth%>px">

	  <tr>
<%
		'勤務区分、ｴﾗｰﾗﾍﾞﾙを表示する場合
		If CLng(xKinmuDispFlg) + CLng(xErrLabelDispFlg) >= 1 Then

		    Select Case CLng(xErrDispFlg)
		    Case 1
			    '勤務区分またはｴﾗｰﾗﾍﾞﾙのみ
%>
			    <td width="20px" nowrap>&nbsp;</td>
<%
		    Case 2
			    '勤務区分、ｴﾗｰﾗﾍﾞﾙ
%>
			    <td width="35px" nowrap>&nbsp;</td>
<%
		    End Select

		End If
%>
		<td width="155px" class="cell_header cell_center" nowrap>部　署</td>
		<td width="50px" class="cell_header cell_center" nowrap>従区</td>
		<td width="120px" class="cell_header cell_center" nowrap>氏名</td>

<%		For xIdx = 0 To P_CON_TIME_COUNT
			'時間計算用文字列
			xCalcDate = "2000/01/01 " & apstrTenpoStartTime & ":00"
			xDispTime = Hour(DateAdd("h", xIdx, xCalcDate))
%>
			<td width="40px" class="cell_header cell_center"><%=xDispTime%></td>
<%		Next
%>
		<td width="45px" class="cell_header cell_center" >ｼﾌﾄ<br>時間</td>
		<td width="45px" class="cell_header cell_center" >実働<br>時間</td>
		<%If apintReqKairiTime = 1 Then%>
			<td width="80px" class="cell_header cell_center" ><span class="btnLink" onclick="asjOpenKairiTime();">乖離<br>時間</span></td><%End If%>
		<td width="80px" class="cell_header cell_center" nowrap>勤務区分</td>
	  </tr>

<%
	  For xIdx = 0 To Ubound(apstrMeisaiData, 2)

			'10件以上ｴﾗｰﾗﾍﾞﾙ
			xErrDisp = ""
			If CLng(cfNullToZero(apstrMeisaiData(P_CON_COL_SHIFT_FUKA, xIdx))) > 0 Or _
			   CLng(cfNullToZero(apstrMeisaiData(P_CON_COL_JISSEKI_FUKA, xIdx))) > 0 Then
			   xErrDisp = "※"
			End If

			'ｼﾌﾄ10件以上
			If CLng(cfNullToZero(apstrMeisaiData(P_CON_COL_SHIFT_FUKA, xIdx))) > 0 Then
			   xErrLabelDispFlg_Shift = true
			End If
			'実績10件以上
			If CLng(cfNullToZero(apstrMeisaiData(P_CON_COL_JISSEKI_FUKA, xIdx))) > 0 Then
			   xErrLabelDispFlg_Jisseki = true
			End If

			'勤務区分取得
			xKinmuKbn_ShIft = cfNullToDefault(apstrMeisaiData(P_CON_COL_SHIFT_NM, xIdx),"")
			xKinmuKbn_Jisseki = cfNullToDefault(apstrMeisaiData(P_CON_COL_JISSEKI_NM, xIdx),"")

			'勤務区分(ｼﾌﾄ) = 勤務区分(実績)
			If xKinmuKbn_ShIft = xKinmuKbn_Jisseki Then
				xKinmuKbn = xKinmuKbn_ShIft
			Else
				If xKinmuKbn_ShIft <> "" And _
				   xKinmuKbn_Jisseki <> "" Then
				   xErrDisp = xErrDisp & "勤"
				   xKinmuKbn = xKinmuKbn_ShIft & "/" & xKinmuKbn_Jisseki
				Else 
					If xKinmuKbn_ShIft = "" Then
						xKinmuKbn = xKinmuKbn_Jisseki
					Else
						xKinmuKbn = xKinmuKbn_ShIft
					End If
				End If
			End If
			
			'乖離時間表示内容
			If apstrMeisaiData(P_CON_COL_KAIRI_TIME, xIdx) = 0 Then
				xKairiTime     = ""
			Else
				xKairiTime     = cfRoundFormatNumber(apstrMeisaiData(P_CON_COL_KAIRI_TIME, xIdx), 2)
			End If
%>

<%
			'応援元店舗区分が「表示」の場合
			xOoenTenpoDisp = false
			If apstrReqOoEndisp = "0" Then

				xSyozokuTenpoBusyo = Right("0000" & apstrMeisaiData(P_CON_COL_SYOZOKU_TENPO_CD, xIdx), 4) & _
					                 Right("0000" & apstrMeisaiData(P_CON_COL_SYOZOKU_BUSYO_CD, xIdx) ,4)
				xTenpoBusyo = Right("0000" & apstrMeisaiData(P_CON_COL_TENPO_CD, xIdx), 4) & _
					          Right("0000" & apstrMeisaiData(P_CON_COL_BUSYO_CD, xIdx) ,4)

				'所属店舗 <> 実際に働いた店舗の場合、表示する
				If Cstr(xSyozokuTenpoBusyo) <> Cstr(xTenpoBusyo) Then
					xOoenTenpoDisp = true
				End If

				'上に表示されている応援元店舗区分と同じ場合は表示しない
				If Cstr(xSyozokuTenpoBusyo) = Cstr(xOuen_Hikaku) Then
					xOoenTenpoDisp = false
				End If
%>

<%
				If xOoenTenpoDisp = true Then
					'検索店舗=応援元店舗の場合、応援元店舗を表示しない
					xMatchTenpoBusyoKigyo = Right("00000000" & apstrMeisaiData(P_CON_COL_KIGYO_CD, xIdx), 8) & _
					                        xSyozokuTenpoBusyo
					If Cstr(xMatchTenpoBusyoKigyo) = Cstr(apstrSelectTenpoCd) & Right("0000" & apstrMeisaiData(P_CON_COL_BUSYO_CD, xIdx) ,4) Then
					   xOoenTenpoDisp = false
					Else
						xOuen_Hikaku = Right("0000" & apstrMeisaiData(P_CON_COL_SYOZOKU_TENPO_CD, xIdx), 4) & _
							           Right("0000" & apstrMeisaiData(P_CON_COL_SYOZOKU_BUSYO_CD, xIdx) ,4)
					End If
				End If
%>

<%
				If xOoenTenpoDisp = true Then
%>
					<tr>
<%
						'勤務区分、ｴﾗｰﾗﾍﾞﾙを表示する場合
						If CLng(xKinmuDispFlg) + CLng(xErrLabelDispFlg) >= 1 Then
%>
							<td nowrap>&nbsp;</td>
<%
						End If
%>
						<td class="cell_header3 cell_left" nowrap colspan="31">
						   応援元店舗名：<%=apstrMeisaiData(P_CON_COL_SYOZOKU_TENPO, xIdx)%>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
						   応援元部署名：<%=apstrMeisaiData(P_CON_COL_SYOZOKU_BUSYO, xIdx)%>
						</td>
					</tr>
<%
				End If
%>
<%
			End If
%>
	  <tr>
<%
		If xIdx = 0 Then
			xBusyoName = apstrMeisaiData(P_CON_COL_BUSYONM, xIdx)
			xBusyoDisp = apstrMeisaiData(P_CON_COL_BUSYONM, xIdx)
		Else
			If xBusyoName <> apstrMeisaiData(P_CON_COL_BUSYONM, xIdx) Or _
			   xOoenTenpoDisp = true Then
				xBusyoName = apstrMeisaiData(P_CON_COL_BUSYONM, xIdx)
				xBusyoDisp = apstrMeisaiData(P_CON_COL_BUSYONM, xIdx)
			Else
				xBusyoDisp = ""
			End If
		End If
%>

<%
		'勤務区分、ｴﾗｰﾗﾍﾞﾙを表示する場合
		If CLng(xKinmuDispFlg) + CLng(xErrLabelDispFlg) >= 1 Then
%>
			<!-- 「※」「勤」 -->
			<td align="right"><span style="color:red;"><%=xErrDisp%></span></td>
<%
		End If
%>
			<!-- 部署 -->
			<td class="cell_left <%=afColorDispClass(xIdx)%>"><%=xBusyoDisp%></td>
			<!-- 従区 -->
			<td class="cell_left <%=afColorDispClass(xIdx)%>"><%=apstrMeisaiData(P_CON_COL_JYUGYOINKBN, xIdx)%></td>
			<!-- 氏名 -->
			<td class="cell_left <%=afColorDispClass(xIdx)%>">
<%				xSyozokuTenpoBusyo = Right("0000" & apstrMeisaiData(P_CON_COL_SYOZOKU_TENPO_CD, xIdx), 4) & _
					                 Right("0000" & apstrMeisaiData(P_CON_COL_SYOZOKU_BUSYO_CD, xIdx) ,4)
				xTenpoBusyo = Right("0000" & apstrMeisaiData(P_CON_COL_TENPO_CD, xIdx), 4) & _
					          Right("0000" & apstrMeisaiData(P_CON_COL_BUSYO_CD, xIdx) ,4)

				'所属店舗 <> 実際に働いた店舗の場合、表示する
				If Cstr(xSyozokuTenpoBusyo) <> Cstr(xTenpoBusyo) Then
					xOoenTenpoDisp = true
				End If

				If xOoenTenpoDisp = true Then%>
					<%=apstrMeisaiData(P_CON_COL_JYUGYOINNM, xIdx)%>
<%				Else%>
					<a href="#" onclick='asClickNameLink(1,1,1,<%=apstrMeisaiData(P_CON_COL_JYUGYOINCD, xIdx)%>,0,"<%=Cstr(apstrSelectTenpoCd)%>")'><%=apstrMeisaiData(P_CON_COL_JYUGYOINNM, xIdx)%></a>
<%				End If%>
			</td>
<%
			For xIdx_1 = 0 To P_CON_TIME_COUNT
				'時間計算用文字列
				xCalcDate = "2000/01/01 " & Right(Cstr("00" & xIdx_1), 2) & ":00"
				xCalcTime = Right("00" & Cstr(Hour(xCalcDate)) , 2) & "00"
%>
			<td class="cell_field <%=afColorDispClass(xIdx)%>" style="padding:0px;">
			  <table height="100%" width="100%">
<%
			'-----------------------------------
			'           ライン作成
			'       0：シフト、1：実績
			'-----------------------------------
			For xIdx_2 = 0 To 1
%>
				<tr>
				  <td height="50%" style="padding:0px;">
<%					'ライン作成
					Call asGetLine(xIdx_2 _
							       ,xCalcTime _
								   ,xIdx _
								   ,xLineCount  _
								   ,xLine)
						
					If xLineCount > 0 Then
%>
					<table height="100%" width="100%">
					<tr>
<%
						For xIdx_3 = 0 To xLineCount -1
%>
							<td class="<%=xLine(1, xIdx_3)%>" width="<%=xLine(0, xIdx_3)%>%"></td>
<%
							If xIdx_2 = 0 Then
								'色をつけるパターンのとき
								If xLine(1, xIdx_3) = "cell_field_shift" Then
									xShIftGokei(xIdx_1) = Ccur(xShIftGokei(xIdx_1)) + CCur(xLine(0, xIdx_3) / 100)
								End If
							Else
								If xLine(1, xIdx_3) = "cell_field_jitudo" Then
									xJissekiGokei(xIdx_1) = Ccur(xJissekiGokei(xIdx_1)) + CCur(xLine(0, xIdx_3) / 100)
								End If
							End If
						Next 
%>
					</tr>
					</table>
<%
					Else
%>
					<table height="100%" width="100%">
					<tr>
					  <td width="100%"></td>
					</tr>
					</table>
					
<%
					End If
%>
			      </td>
                </tr>
<%
			Next
%>
              </table>
	        </td>
<%
			Next
%>
			<!-- ｼﾌﾄ時間 -->
            <td class="cell_right <%=afColorDispClass(xIdx)%>">
                <% = afDecimalOrSexagesimal(apstrMeisaiData(P_CON_COL_SHIFT, xIdx), apstrMeisaiData(P_CON_CO_JIKAN_HYOJI, xIdx)) %>
            </td>
			<!-- 実績時間 -->
            <td class="cell_right <%=afColorDispClass(xIdx)%>">
                <% = afDecimalOrSexagesimal(apstrMeisaiData(P_CON_COL_JISSEKI, xIdx), apstrMeisaiData(P_CON_CO_JIKAN_HYOJI, xIdx)) %>
            </td>
			<%If apintReqKairiTime = 1 Then%>
			<!-- 乖離時間 -->
                <td class="cell_right <%=afColorDispClass(xIdx)%>">
                    <% = afDecimalOrSexagesimal(xKairiTime, apstrMeisaiData(P_CON_CO_JIKAN_HYOJI, xIdx)) %>
                </td>
			<%End If%>
			<!-- 勤務区分-->
			<td class="cell_center <%=afColorDispClass(xIdx)%>"><%=xKinmuKbn%></td>
	  </tr>
<%
	  Next
%>
	</table>
	
	
	<!-- エラー時の文言 -->
	<table width="<%=xTableWidth%>px">

      <tr>
<%
		'勤務区分、ｴﾗｰﾗﾍﾞﾙを表示する場合
		If CLng(xKinmuDispFlg) + CLng(xErrLabelDispFlg) >= 1 Then
%>
		<%
		    Select Case CLng(xErrDispFlg)
		    Case 1
			    '勤務区分またはｴﾗｰﾗﾍﾞﾙのみ
%>
                <td width="8px" nowrap>&nbsp;</td>
<%
		    Case 2
			    '勤務区分、ｴﾗｰﾗﾍﾞﾙ
%>
			    <td width="15px" nowrap>&nbsp;</td>
<%
		    End Select

		End If

		'勤務区分差異ﾒｯｾｰｼﾞ
		xErrDispCenter = ""
		If xKinmuDispFlg = 1 Then
			xErrDispCenter = "勤：シフトの勤務区分と実績の勤務区分に差異があります。" & _
							 "&nbsp;" & "&nbsp;" & "&nbsp;" & "&nbsp;" & "&nbsp;" & "&nbsp;" & "&nbsp;"
		End If
			
		'10件以上ｴﾗｰﾗﾍﾞﾙ
		If xErrLabelDispFlg_Shift = true And _
		   xErrLabelDispFlg_Jisseki = true Then
			xErrDispCenter = xErrDispCenter & "※シフト・実績時間が10分割以上のデータは反映されません。"
		Else
			If xErrLabelDispFlg_Shift = true Then
				xErrDispCenter = xErrDispCenter & "※シフト時間が10分割以上のデータは反映されません。"
			End If
			If xErrLabelDispFlg_Jisseki = true Then
				xErrDispCenter = xErrDispCenter & "※実績時間が10分割以上のデータは反映されません。"
			End If
		End If
%>
		
		<td width="600px" class="cell_left" nowrap><span style="color:red;"><%=xErrDispCenter%></span></td>

      </tr>

	</table>

	<table width="<%=xTableWidth%>px">
	<tr><td>
		<table align="right">
		<tr>
			<td width="200px" class="cell_right" nowrap>※勤務区分：シフト/実績</td>
		</tr>
		</table>	
	</td></tr>
	</table>	

	<!-- 合計行 -->
	<table width="<%=xTableWidth%>px">

	  <!-- 合計タイトル部 -->
	  <tr>
<%
		'勤務区分、ｴﾗｰﾗﾍﾞﾙを表示する場合
		If CLng(xKinmuDispFlg) + CLng(xErrLabelDispFlg) >= 1 Then

		    Select Case CLng(xErrDispFlg)
		    Case 1
			    '勤務区分またはｴﾗｰﾗﾍﾞﾙのみ
%>
			    <td width="20px" nowrap>&nbsp;</td>
<%
		    Case 2
			    '勤務区分、ｴﾗｰﾗﾍﾞﾙ
%>
			    <td width="35px" nowrap>&nbsp;</td>
<%
            End Select
		End If
    		'幅設定
		If cfEqDeviceType(G_CON_DEVICE_PC) Then
			xColWidth = "340"
		Else
			xColWidth = "420"
		End If
%>

		<td width="<%=xColWidth%>px" class="cell_header cell_center" nowrap>&nbsp;</td>

<%		For xIdx = 0 To P_CON_TIME_COUNT
			'時間計算用文字列
			'10件以上ｴﾗｰﾗﾍﾞﾙ
			If xErrLabelDispFlg_Shift = true Or xErrLabelDispFlg_Jisseki = true Then
				xDispTime = ""
			Else
				xCalcDate = "2000/01/01 " & apstrTenpoStartTime & ":00"
				xDispTime = Hour(DateAdd("h", xIdx, xCalcDate))
			End If
%>
			<td width="40px" class="cell_header cell_center"><%=xDispTime%></td>
<%		Next
    		'幅設定
		If cfEqDeviceType(G_CON_DEVICE_PC) Then
			If apintReqKairiTime = 1 Then  
				xColWidth = "230"
			Else
				xColWidth = "177"
			End If
		Else
			xColWidth = "215"
		End If
%>
		<td width="<%=xColWidth%>px" class="cell_header cell_center" nowrap>計</td>
	  </tr>

	  <!-- 合計明細部 -->
	  <!-- 合計ｼﾌﾄ人時 -->
	  <tr>
<%
		'勤務区分、ｴﾗｰﾗﾍﾞﾙを表示する場合
		If CLng(xKinmuDispFlg) + CLng(xErrLabelDispFlg) >= 1 Then
%>
		<td nowrap>&nbsp;</td>
<%
		End If
%>
		<td class="cell_header cell_center" nowrap>合計ｼﾌﾄ人時</td>
<%
			xCalcGokei = 0
			For xIdx = 0 To P_CON_TIME_COUNT
%>
				<!-- 時間0～23 -->
<%				If xErrLabelDispFlg_Shift = true Or xErrLabelDispFlg_Jisseki = true Then%>
					<td class="cell_field cell_right" nowrap>&nbsp;</td>
<%				Else%>
    				<td class="cell_field cell_right" nowrap><%=cfRoundFormatNumber(xShIftGokei(xIdx), 2)%></td>
<%					xCalcGokei = xCalcGokei + Ccur(xShIftGokei(xIdx))
				End If
			Next

		If xErrLabelDispFlg_Shift = true Or xErrLabelDispFlg_Jisseki = true Then%>
			<td class="cell_field cell_right" nowrap>&nbsp;</td>
<%		Else%>
			<td class="cell_field cell_right" nowrap><%=cfRoundFormatNumber(xCalcGokei, 2)%></td>
<%	  	End If%>
	  </tr>

	  <!-- 合計実績人時 -->
	  <tr>
<%
		'勤務区分、ｴﾗｰﾗﾍﾞﾙを表示する場合
		If CLng(xKinmuDispFlg) + CLng(xErrLabelDispFlg) >= 1 Then
%>
		<td nowrap>&nbsp;</td>
<%
		End If
%>
		<td class="cell_header cell_center" nowrap>合計実績人時</td>
<%
			xCalcGokei = 0
			For xIdx = 0 To P_CON_TIME_COUNT
			If xErrLabelDispFlg_Shift = true Or xErrLabelDispFlg_Jisseki = true Then%>
				<td class="cell_field cell_right" nowrap>&nbsp;</td>
<%			Else%>
				<!-- 時間0～23 -->
    			<td class="cell_field cell_right" nowrap><%=cfRoundFormatNumber(xJissekiGokei(xIdx), 2)%></td>
<%			End If
				xCalcGokei = xCalcGokei + Ccur(xJissekiGokei(xIdx))
			Next
			xJissekiGokei_Cal = xCalcGokei
		If xErrLabelDispFlg_Shift = true Or xErrLabelDispFlg_Jisseki = true Then%>
			<td class="cell_field cell_right" nowrap>&nbsp;</td>
<%      Else%>
			<td class="cell_field cell_right" nowrap><%=cfRoundFormatNumber(xCalcGokei, 2)%></td>
		<%End If%>
	  </tr>

	  <!-- 来客人数 -->
	  <tr>
<%
		'勤務区分、ｴﾗｰﾗﾍﾞﾙを表示する場合
		If CLng(xKinmuDispFlg) + CLng(xErrLabelDispFlg) >= 1 Then
%>
		<td nowrap>&nbsp;</td>
<%
		End If
%>
		<td class="cell_header cell_center" nowrap>来客人数</td>
<%
			xCalcGokei = 0
			For xIdx = P_CON_COL_RAIKYAKU_START To P_CON_COL_RAIKYAKU_END
%>
				<!-- 時間0～23 -->
				<td class="cell_field cell_right" nowrap><%=apstrMeisaiData(xIdx, 0)%></td>
<%
				xCalcGokei = xCalcGokei + Clng(apstrMeisaiData(xIdx, 0))
			Next
			xRaikyakuGokei_Cal = xCalcGokei
%>
		<td class="cell_field cell_right" nowrap><%=xCalcGokei%></td>
	  </tr>

	  <!-- 人時接客数 -->
	  <tr>
<%
		'勤務区分、ｴﾗｰﾗﾍﾞﾙを表示する場合
		If CLng(xKinmuDispFlg) + CLng(xErrLabelDispFlg) >= 1 Then
%>
		<td nowrap>&nbsp;</td>
<%
		End If
%>
		<td class="cell_header cell_center" nowrap>人時接客数</td>
<%
			xCalcGokei = 0
			For xIdx = 0 To P_CON_TIME_COUNT
				If xErrLabelDispFlg_Shift = true Or xErrLabelDispFlg_Jisseki = true Then
					xCalc = ""
				Else
					'来客人数/合計実績人時
					If Clng(xJissekiGokei(xIdx)) <> 0 Then
						xCalc = cfRoundFormatNumber(Clng(apstrMeisaiData(xIdx + P_CON_COL_RAIKYAKU_START, 0)) / Ccur(xJissekiGokei(xIdx)), 2)
					Else
						xCalc = ""
					End If
				End If
%>
				<!-- 時間0～23 -->
				<td class="cell_field cell_right" nowrap><%=xCalc%></td>
<%
			Next
			If Ccur(xJissekiGokei_Cal) <> 0 Then
				xCalcGokei = cfRoundFormatNumber(Clng(xRaikyakuGokei_Cal) / Ccur(xJissekiGokei_Cal), 2)
			End If
		If xErrLabelDispFlg_Shift = true Or xErrLabelDispFlg_Jisseki = true Then%>
			<td class="cell_field cell_right" nowrap>&nbsp;</td>
		<%Else%>
			<td class="cell_field cell_right" nowrap><%=cfRoundFormatNumber(xCalcGokei, 2)%></td>
		<%End If%>
	  </tr>

	  <!-- 売上実績(千円) -->
	  <tr>
<%
		'勤務区分、ｴﾗｰﾗﾍﾞﾙを表示する場合
		If CLng(xKinmuDispFlg) + CLng(xErrLabelDispFlg) >= 1 Then
%>
		<td nowrap>&nbsp;</td>
<%
		End If
%>
		<td class="cell_header cell_center" nowrap>売上実績(千円)</td>
<%
			xCalcGokei = 0
			For xIdx = P_CON_COL_URIAGE_START To P_CON_COL_URIAGE_END
%>
				<!-- 時間0～23 -->
				<td class="cell_field cell_right" nowrap><%=cfCommaEditing(cfRoundFormatNumber(CLng(apstrMeisaiData(xIdx, 0))/1000,0),0)%></td>
<%
				xCalcGokei = xCalcGokei + Clng(apstrMeisaiData(xIdx, 0))
			Next
			xUriageGokei_Cal = cfRoundFormatNumber(CLng(xCalcGokei)/1000,0)
%>
		<td class="cell_field cell_right" nowrap><%=cfCommaEditing(cfRoundFormatNumber(CLng(xCalcGokei)/1000,0),0)%></td>
	  </tr>

	  <!-- 人時売上高 -->
	  <tr>
<%
		'勤務区分、ｴﾗｰﾗﾍﾞﾙを表示する場合
		If CLng(xKinmuDispFlg) + CLng(xErrLabelDispFlg) >= 1 Then
%>
		<td nowrap>&nbsp;</td>
<%
		End If
%>
		<td class="cell_header cell_center" nowrap>人時売上高</td>
<%
			xCalcGokei = 0
			For xIdx = 0 To P_CON_TIME_COUNT
				'売上実績(千円)/合計実績人時
				If xErrLabelDispFlg_Shift = true Or xErrLabelDispFlg_Jisseki = true Then
					xCalc = ""
				Else
					If Clng(xJissekiGokei(xIdx)) <> 0 Then
						xCalc = cfRoundFormatNumber(cfRoundFormatNumber(CLng(apstrMeisaiData(xIdx + P_CON_COL_URIAGE_START, 0))/1000,0) / Ccur(xJissekiGokei(xIdx)), 0)
					Else
						xCalc = ""
					End If
				End If
%>
				<!-- 時間0～23 -->
				<td class="cell_field cell_right" nowrap><%=xCalc%></td>
<%
			Next
			If Ccur(xJissekiGokei_Cal) <> 0 Then
				xCalcGokei = Clng(xUriageGokei_Cal) / Ccur(xJissekiGokei_Cal)
			End If
		If xErrLabelDispFlg_Shift = true Or xErrLabelDispFlg_Jisseki = true Then%>
		<td class="cell_field cell_right" nowrap>&nbsp;</td>
<%		Else%>
		<td class="cell_field cell_right" nowrap><%=cfRoundFormatNumber(xCalcGokei, 0)%></td>
<%		End If%>
      </tr>

	</table>
	
	<!-- エラー時の文言 -->
	<table width="<%=xTableWidth%>px">
	  <tr>
<%		If apintChuiMsgFlg Then
			'勤務区分差異ﾒｯｾｰｼﾞ
			xErrDispFooter = "※※検索画面で、絞込み条件が入っています。合計シフト人時～人時売上高の各値は、表示されている従業員の内容で計算しています。"
		Else
			xErrDispFooter = ""
		End If
%>
		<td width="600px" class="cell_left" nowrap><span style="color:red;"><%=xErrDispFooter%></span></td>

      </tr>
	</table>
	</div>
</Form>

<%
End sub
%>

<%
Function afChkErrDisp()
'************************************************************************
'*  関数名　　: Function afChkErrDisp()
'*  機能概要　: ｴﾗｰ表示位置チェック
'*  引数　　　: 無し
'*  戻り値　　: 0：表示しない
'*  　　　　　: 1：「※」「勤」のみ
'*  　　　　　: 2：「※」「勤」両方
'*  備考　　　:
'*  更新履歴　: Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*            : Rev15.9.1 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xIdx
Dim xDispFlg
Dim xErr_Kinmu
Dim xErr_Label
Dim xSumErr

	xDispFlg = 0
	For xIdx = 0 To Ubound(apstrMeisaiData, 2)
		xSumErr = 0
		xErr_Kinmu = 0
		xErr_Label = 0
	
		'勤務区分が違う場合
		If CLng(cfNullToZero(apstrMeisaiData(P_CON_COL_SHIFT_CD, xIdx))) <> _
		   CLng(cfNullToZero(apstrMeisaiData(P_CON_COL_JISSEKI_CD, xIdx))) Then
			xErr_Kinmu = 1
		End If
		'ｴﾗｰﾗﾍﾞﾙ表示がある場合(ｼﾌﾄ表示不可ﾌﾗｸﾞ+ 実績表示不可ﾌﾗｸﾞ)
		If CLng(cfNullToZero(apstrMeisaiData(P_CON_COL_SHIFT_FUKA, xIdx))) + _
		   CLng(cfNullToZero(apstrMeisaiData(P_CON_COL_JISSEKI_FUKA, xIdx))) > 0 Then
			xErr_Label = 1
		End If
		
		xSumErr = CLng(xErr_Kinmu) + CLng(xErr_Label)
		
		Select Case CLng(xSumErr)
		Case 1
			'「※」「勤」どちらか表示
			xDispFlg = 1
		Case 2
			'「※」「勤」両方表示
			xDispFlg = 2
			Exit For
		End Select
	Next

	afChkErrDisp = xDispFlg 
	
End Function
%>

<%
Sub asGetLine(pMode ,pTime ,pIndex ,ByRef pLineCount ,ByRef pLine())
'************************************************************************
'*  関数名　　: Sub asGetLine()
'*  機能概要　: 明細のライン作成
'*  引数　　　: pMode      : 0(シフト)/1(実働)
'*  　　　　　: pTime      : 現在のライン対象時間
'*  　　　　　: pIndex     : 現在の明細インデックス
'*  戻り値　　: pLineCount : ラインの配列数
'*  　　　　　: pLine()    : ラインの配列
'*  備考　　　:
'*  更新履歴　: Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*            : Rev15.9.1 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xStartTime					'開始時間
Dim xStartTime_H				'開始時間(時間)
Dim xStartTime_M				'開始時間(分)
Dim xEndTime					'終了時間
Dim xEndTime_H					'終了時間(時間)
Dim xEndTime_M					'終了時間(分)
Dim xBackMinute					'その時間における計算用の分
Dim xMiddleFlag					'作成途中フラグ[0:途中でない / 1:開始時間で作成した / 2:終了時間で作成した]
Dim xTimeCol					'時間区分(1～9)
Dim xBackColor					'背景色
Dim xSyukkin_S					'出勤時間1のインデックス
Dim xTaikin_S					'退勤時間1のインデックス

	xBackMinute = 0
	xMiddleFlag = 0
	pLineCount  = 0

	If pMode = 0 Then
		'シフト
		xBackColor = "cell_field_shift"
		xSyukkin_S = P_CON_COL_SHIFT_SYUKKIN_S
		xTaikin_S = P_CON_COL_SHIFT_TAIKIN_S
	Else
		'実績
		xBackColor = "cell_field_jitudo"	
		xSyukkin_S = P_CON_COL_JISSEKI_SYUKKIN_S
		xTaikin_S = P_CON_COL_JISSEKI_TAIKIN_S
	End If

	For xTimeCol = 0 To 8
		'開始時間・終了時間のセット
		xStartTime   = apstrMeisaiData(xSyukkin_S + xTimeCol ,pIndex)
		xStartTime_H = Left(apstrMeisaiData(xSyukkin_S + xTimeCol ,pIndex) ,2)
		xStartTime_M = Right(apstrMeisaiData(xSyukkin_S + xTimeCol ,pIndex) ,2)
		xEndTime     = apstrMeisaiData(xTaikin_S + xTimeCol ,pIndex)
		xEndTime_H   = Left(apstrMeisaiData(xTaikin_S + xTimeCol ,pIndex) ,2)
		xEndTime_M   = Right(apstrMeisaiData(xTaikin_S + xTimeCol ,pIndex) ,2)

		If CStr(xStartTime) <> "" And CStr(xEndTime) <> "" Then
		'開始時間・終了時間が存在
			If xStartTime <= CStr(pTime) And _
			   CStr(Right("00" & Cstr(CLng(Left(pTime ,2)) + 1) ,2)) & Right(pTime, 2) <= xEndTime Then
			'この時間が、開始時間～終了時間にかこまれている(ex: 開始="2:00"/終了="4:00"/この時間="3:00")
				'全てシフト時間とする
				ReDim pLine(1,0)
				pLine(0,0) = 100		'横幅％
				pLine(1,0) = xBackColor	'背景色
				'カウントセット
				pLineCount = 1
				'ループを抜ける
				Exit For

			ElseIf (CLng(Left(pTime ,2)) <= CLng(xStartTime_H) And CLng(xStartTime_H) < CLng(Left(pTime ,2)) + 1) _
				   Or _
				   (CLng(Left(pTime ,2)) <= CLng(xEndTime_H) And CLng(xEndTime_H) < CLng(Left(pTime ,2)) + 1 And CLng(xEndTime_M) <> 0) Then
			'開始時間または終了時間がこの時間に含まれている(ex: 開始="3:10"/この時間="3:00" Or 終了="3:40"/この時間="3:00")

				If CLng(Left(pTime ,2)) <= CLng(xStartTime_H) And CLng(xStartTime_H) < CLng(Left(pTime ,2)) + 1 Then
				'開始時間が含まれている
					'一つ前の分から開始時間の分までを空白時間とする
					If CLng(xStartTime_M) <> 0 Then
						ReDim Preserve pLine(1, pLineCount)
						pLine(0,Ubound(pLine,2)) = 100 * (CLng(xStartTime_M) - xBackMinute) / 60
						pLine(1,Ubound(pLine,2)) = ""
						'一つ前の分を再セット
						xBackMinute = CLng(xStartTime_M)
						'カウントセット
						pLineCount = pLineCount + 1
						'作成途中フラグをセット
						xMiddleFlag = 1
					End If
				End If

				If CLng(Left(pTime ,2)) <= CLng(xEndTime_H) And CLng(xEndTime_H) < CLng(Left(pTime ,2)) + 1 And CLng(xEndTime_M) <> 0 Then
				'終了時間が含まれている
					'一つ前の分から開始時間の分までをシフト時間とする
					If CLng(xEndTime_M) <> 0 Then
						ReDim Preserve pLine(1, pLineCount)
						pLine(0,Ubound(pLine,2)) = 100 * (CLng(xEndTime_M) - xBackMinute) / 60
						pLine(1,Ubound(pLine,2)) = xBackColor
						'一つ前の分を再セット
						xBackMinute = CLng(xEndTime_M)
						'カウントセット
						pLineCount = pLineCount + 1
						'作成途中フラグをセット
						xMiddleFlag = 2
					End If
				End If
			End If
		End If
	Next

	Select Case xMiddleFlag
		Case 1
			'一つ前の分から最後までをシフト時間とする
			ReDim Preserve pLine(1, pLineCount)
			pLine(0,Ubound(pLine,2)) = 100 * (60 - xBackMinute) / 60
			pLine(1,Ubound(pLine,2)) = xBackColor
			'カウントセット
			pLineCount = pLineCount + 1
		Case 2
			'一つ前の分から最後までを空白時間とする
			ReDim Preserve pLine(1, pLineCount)
			pLine(0,Ubound(pLine,2)) = 100 * (60 - xBackMinute) / 60
			pLine(1,Ubound(pLine,2)) = ""
			'カウントセット
			pLineCount = pLineCount + 1
	End Select

End Sub

%>

<%
Function afColorDispClass(pIndex)
'************************************************************************
'*  関数名　　: Function afColorDispClass(pIndex)
'*  機能概要　: 画面色表示
'*  引数　　　: pIndex    : 行番号
'*  戻り値　　: 色コード
'*  備考　　　:
'*  更新履歴　: Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'************************************************************************
	If pIndex Mod 2 = 0 Then
		'白
		afColorDispClass = "cell_field_odd"
	Else
		'黄色
		afColorDispClass = "cell_field_even"
	End If
End Function
%>

<%
Function afColorDispClass_Meisai(pIndex, pPosition)
'************************************************************************
'*  関数名　　: Function afColorDispClass_Meisai(pIndex, pPosition)
'*  機能概要　: 画面色表示
'*  引数　　　: pIndex    : 行番号
'*  　　　　　: pPosition : 表示位置
'*  戻り値　　: 色コード
'*  備考　　　:
'*  更新履歴　: Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'************************************************************************
	If pIndex Mod 2 = 0 Then
		'白
		afColorDispClass_Meisai = "cell_mod0"
	Else
		If pPosition = 0 Then
			'黄色(グラデーションなし)
			afColorDispClass_Meisai = "cell_mod1_1"
		Else
			'黄色(グラデーションあり)
			afColorDispClass_Meisai = "cell_mod1_2"
		End If
	End If
End Function
%>


<%
'==============================================================================================

Function afUpdateWk_jigyoin(jSysDate_Format)
'************************************************************************
'*  関数名　　: Function afUpdateWk_jigyoin()
'*  版数　　　: 001
'*  機能概要　: WKﾃｰﾌﾞﾙ作成
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*            : Rev15.9.1 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xSql
Dim xIdx
Dim xTemp
Dim xJissekiDate
Dim xShihutoDate
Dim xSql_TyakuchiFlg
Dim xstrReqFromDate

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	afUpdateWk_jigyoin = False
	
	'システム時間
	xstrReqFromDate = left(apstrReqFromDate,4) & mid(apstrReqFromDate,6,2) & right(apstrReqFromDate,2)

	If  apstrInsData(17,0) < jSysDate_Format Then
	'過去日
		xSql_TyakuchiFlg = "      ,着地予測時間ﾌﾗｸﾞ = 0 "
		xJissekiDate = apstrInsData(17,0)
		xShihutoDate = ""
	ElseIf apstrInsData(17,0) = jSysDate_Format Then
	'当日
		If cfNullToZero(apstrInsData(62,0)) <> 0 Then
			xSql_TyakuchiFlg = "      ,着地予測時間ﾌﾗｸﾞ = 0 "
			xJissekiDate = apstrInsData(17,0)
			xShihutoDate = ""
		Else
			xSql_TyakuchiFlg = "      ,着地予測時間ﾌﾗｸﾞ = 1 "
			xJissekiDate = jSysDate_Format
			xShihutoDate = apstrInsData(17,0)
		End If
	ElseIf apstrInsData(17,0) > jSysDate_Format Then
	'未来日
		xSql_TyakuchiFlg = "      ,着地予測時間ﾌﾗｸﾞ = 1 "
		xJissekiDate = jSysDate_Format
		xShihutoDate = apstrInsData(17,0)
	End If
	

	xSql = ""
	xSql = xSql & " UPDATE SVE_ｼﾌﾄ予定実績表 "
	xSql = xSql & "   SET "
	xSql = xSql & "       着地予測時間 = ("
	xSql = xSql & "                        SELECT IsNull(Sum(WK_着地予測.着地予測),0) "
	xSql = xSql & "                          FROM ( "
	xSql = xSql & "                                SELECT Sum (実績時間) 着地予測 "
	xSql = xSql & "                                FROM SVE_ｼﾌﾄ予定実績表 "
	xSql = xSql & "                                WHERE SESSIONID = '" & apstrInsData(0,0) & "'"
	xSql = xSql & "                                  AND 作成日時 = '" & apstrInsData(1,0) & "'"
	xSql = xSql & "                                  AND ｻｰﾊﾞｰ名 = '" & agstrServerName & "'"
	xSql = xSql & "                                  AND 企業CD = " & apstrInsData(3,0) & ""
	xSql = xSql & "                                  AND 社員CD = " & apstrInsData(15,0) & ""
	xSql = xSql & "                                  And 年月日 Between '" & xstrReqFromDate & "' and '" & xJissekiDate & "'"
	If xShihutoDate <> "" Then
	xSql = xSql & "                               Union "
	xSql = xSql & "                                Select Sum(ｼﾌﾄ時間) 着地予測 "
	xSql = xSql & "                                  From SVE_ｼﾌﾄ予定実績表 "
	xSql = xSql & "                                 WHERE SESSIONID = '" & apstrInsData(0,0) & "'"
	xSql = xSql & "                                   AND 作成日時 = '" & apstrInsData(1,0) & "'"
	xSql = xSql & "                                   AND ｻｰﾊﾞｰ名 = '" & agstrServerName & "'"
	xSql = xSql & "                                   AND 企業CD = " & apstrInsData(3,0) & ""
	xSql = xSql & "                                   AND 社員CD = " & apstrInsData(15,0) & ""
	xSql = xSql & "                                   And 年月日 Between '" & xJissekiDate & "' and '" & xShihutoDate & "'"
	End If
	xSql = xSql & "                               ) WK_着地予測 "
	xSql = xSql & "                      )"
	'着地予測ﾌﾗｸﾞ
	xSql = xSql & xSql_TyakuchiFlg

	
	xSql = xSql & "  WHERE "
	xSql = xSql & "        SESSIONID = '" & apstrInsData(0,0) & "'"
	xSql = xSql & "    AND 作成日時  = '" & apstrInsData(1,0) & "'"
	xSql = xSql & "    AND ｻｰﾊﾞｰ名   = '" & agstrServerName & "'"
	xSql = xSql & "    AND 企業CD    =  " & apstrInsData(3,0) & ""
	xSql = xSql & "    AND 社員CD    =  " & apstrInsData(15,0) & ""
	xSql = xSql & "    AND 年月日    = '" & apstrInsData(17,0) & "'"

	Call csOutputSqlLogDebug("afUpdateWk_jigyoin(crw.asp)", xSql, apblnConst_DebugMode)

	'SQL実行
	If cfExecSql(xSql) = False Then
		Call csOutputLogTxt(Err.Number, "afUpdateWk_jigyoin(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		Call asEditError(SQL_NG)
		Exit Function
	End If

	afUpdateWk_jigyoin = True

End Function



Function afGetJyugyoin_jugyoin()
'************************************************************************
'*  関数名　　: Function afGetJyugyoin_jugyoin() 
'*  版数　　　: 001
'*  機能概要　: 従業員情報の取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常,False:異常
'*  備考　　　:
'*  更新履歴　: Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*            : Rev 15.9.1 自動チェックツールの判定箇所を修正 by 力久
'*            : Rev 18.8.7 No.17_088 勤怠大改修PJ_2次（s-682） by 吉村み
'*            : Rev 21.8.9  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by tamura
'************************************************************************
Dim xSql
Dim xCnt
Dim xResult
Dim xWhereSql

'帳票表示設定用-sta
Dim xJoinSql
Dim xItemKigyoCD_L
Dim xItemKigyoNM_L
Dim xItemKigyoCD_R
Dim xItemKigyoDisp_R
Dim xItemTenpoNM
'帳票表示設定用-end

	afGetJyugyoin_jugyoin = false

	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Trim(CStr(Session("wk_ComCD"))), Trim(CStr(Session("wk_BrcCD"))), Trim(CStr(Session("wk_ComType"))), "M_店舗", "企業CD", "店舗CD" _
						, xJoinSql, xItemKigyoCD_L, xItemKigyoNM_L, xItemKigyoDisp_R _
						, xItemTenpoNM, false) Then
		'エラー
		Call csOutputLogTxt(Err.Number, "afGetJyugyoin_jugyoin(crw.asp):帳票表示設定取得エラー(" & Err.Description & ")", "Error", Session("PROCID"))
		Call asEditError(SQL_NG)
		Exit Function
	End If

	'SQL作成
	xSql = "SELECT "
	xSql = xSql & "        WK_社員.企業CD"                          '0
	If apintFcKbn = 0 Then
		xSql = xSql & "    ," & apstrTempTenpoCd & " "				'検索条件店舗CD
	Else
		xSql = xSql & "    ," & Mid(apstrTempTenpoCd,10,4) & " "	'検索条件店舗CD
	End If
	xSql = xSql & "       ," & Right(apstrReqSelBusyoCd,4) & " "	'検索条件部署CD
	xSql = xSql & "       ,WK_社員.社員CD"
	xSql = xSql & "       ,WK_社員.年月日"
	xSql = xSql & "       ,M_社員.氏名"
	xSql = xSql & "       ,M_社員.社員区分"
	xSql = xSql & "       ," & xItemTenpoNM
	xSql = xSql & "       ,M_部署.部署名称 "
	xSql = xSql & "       ,VM_店舗別勤怠設定.開始時間"
	xSql = xSql & "       ,Case When IsNull(SUM(人員配置F.ｼﾌﾄﾃﾞｰﾀﾌﾗｸﾞ),0) = 0 Then 0 Else 1 End ｼﾌﾄﾃﾞｰﾀﾌﾗｸﾞ "    '10
	xSql = xSql & "       ,Case When IsNull(SUM(勤怠F.勤怠ﾃﾞｰﾀﾌﾗｸﾞ),0) = 0 Then 0 Else 1 End 勤怠ﾃﾞｰﾀﾌﾗｸﾞ "
	xSql = xSql & "       ,Case When IsNull(SUM(応援F.応援ﾃﾞｰﾀﾌﾗｸﾞ),0) = 0 Then 0 Else 1 End 応援ﾃﾞｰﾀﾌﾗｸﾞ "
	xSql = xSql & "       ,SUM(WK_社員.勤怠ﾃﾞｰﾀ削除ﾌﾗｸﾞ) 勤怠ﾃﾞｰﾀﾌﾗｸﾞ "
	xSql = xSql & "       ," & xItemKigyoCD_L
	xSql = xSql & "       ," & xItemKigyoNM_L
	xSql = xSql & "       ," & xItemKigyoDisp_R
	xSql = xSql & "       ,WK_社員.祝祭日ﾌﾗｸﾞ "
	'----------------------------------------------
	'　ｼﾌﾄﾃﾞｰﾀ
	'----------------------------------------------
	xSql = xSql & "          ,人員配置F.勤務区分 "
	xSql = xSql & "          ,人員配置F.出勤時間 "		'E_勤怠F使用
	xSql = xSql & "          ,人員配置F.退勤時間 "		'E_勤怠F使用     '20
	'  24時間勤務の場合、労働時間=0で登録されているので、労働時間を再度計算して取得
	xSql = xSql & "          ,CASE WHEN ISNULL(人員配置F.出勤時間,'') <> '' AND ISNULL(人員配置F.退勤時間,'') <> '' "
	xSql = xSql & "                     AND "
	xSql = xSql & "                     人員配置F.出勤時間 = 人員配置F.退勤時間 "
	xSql = xSql & "                THEN CASE WHEN 人員配置F.出勤時間 < 人員配置F.退勤時間 "
	xSql = xSql & "                          THEN ((LEFT(人員配置F.退勤時間,2)*60 + RIGHT(人員配置F.退勤時間,2)) - (LEFT(人員配置F.出勤時間,2)*60 + RIGHT(人員配置F.出勤時間,2))) / CONVERT(NUMERIC(4,0),60) "
	xSql = xSql & "                          ELSE 24 + ((LEFT(人員配置F.退勤時間,2)*60 + RIGHT(人員配置F.退勤時間,2)) - (LEFT(人員配置F.出勤時間,2)*60 + RIGHT(人員配置F.出勤時間,2))) / CONVERT(NUMERIC(4,0),60) "
	xSql = xSql & "                     END "
	xSql = xSql & "                ELSE 人員配置F.労働時間 "
	xSql = xSql & "           END AS 労働時間 "
	xSql = xSql & "          ,0 "
	xSql = xSql & "          ,IsNull(人員配置F.VM_勤怠基本勤務区分設定種別,1) "
	xSql = xSql & "          ,人員配置F.VM_勤怠基本勤務区分設定名称 "
	xSql = xSql & "          ,WK_社員.名称取得店舗CD "
	xSql = xSql & "          ,WK_社員.名称取得部署CD "
	xSql = xSql & "          ,M名称取得店舗.店舗名称 名称取得店舗名称 "
	xSql = xSql & "          ,M名称取得部署.部署名称 名称取得部署名称 "
	xSql = xSql & "          ,Case When IsNull(SUM(E応援F.ｼﾌﾄ応援ﾃﾞｰﾀﾌﾗｸﾞ),0) = 0 Then 0 Else 1 End ｼﾌﾄ応援ﾃﾞｰﾀﾌﾗｸﾞ "
	'----------------------------------------------
	'　実績(勤怠)ﾃﾞｰﾀ
	'----------------------------------------------
	xSql = xSql & "          ,勤怠F.出勤時間 "                           '30
	xSql = xSql & "          ,勤怠F.退勤時間 "
	xSql = xSql & "          ,勤怠F.休憩1開始時間 "
	xSql = xSql & "          ,勤怠F.休憩1終了時間 "
	xSql = xSql & "          ,勤怠F.休憩2開始時間 "
	xSql = xSql & "          ,勤怠F.休憩2終了時間 "
	xSql = xSql & "          ,勤怠F.休憩3開始時間 "
	xSql = xSql & "          ,勤怠F.休憩3終了時間 "
	xSql = xSql & "          ,勤怠F.勤務区分 "
	xSql = xSql & "          ,IsNull(勤怠F.VM_勤怠基本勤務区分設定種別,1) "
	xSql = xSql & "          ,勤怠F.VM_勤怠基本勤務区分設定名称 "        '40
	
	'----------------------------------------------
	'　ｼﾌﾄﾃﾞｰﾀ
	'----------------------------------------------
	xSql = xSql & "          ,人員配置F.休憩1開始時間 ｼﾌﾄ休憩1開始時間"
	xSql = xSql & "          ,人員配置F.休憩1終了時間 ｼﾌﾄ休憩1終了時間"
	xSql = xSql & "          ,人員配置F.休憩2開始時間 ｼﾌﾄ休憩2開始時間"
	xSql = xSql & "          ,人員配置F.休憩2終了時間 ｼﾌﾄ休憩2終了時間"
	xSql = xSql & "          ,人員配置F.休憩3開始時間 ｼﾌﾄ休憩3開始時間"
	xSql = xSql & "          ,人員配置F.休憩3終了時間 ｼﾌﾄ休憩3終了時間"  '46
	
	xSql = xSql & "  FROM ( "
	
	'----------------------------------------------
	'　日付データ＋従業員データ
	'----------------------------------------------
	xSql = xSql & "        SELECT "
	xSql = xSql & "               M社員.企業CD "
	xSql = xSql & "              ,CASE WHEN IsNull(M社員.新店舗開始日,'9999/99/99')>Z_年月日.年月日 THEN M社員.店舗CD ELSE M社員.新店舗CD END 名称取得店舗CD "
	xSql = xSql & "              ,CASE WHEN IsNull(M社員.新店舗開始日,'9999/99/99')>Z_年月日.年月日 THEN M社員.部署CD ELSE M社員.新部署CD END 名称取得部署CD "
	xSql = xSql & "              ,M社員.社員CD "
	xSql = xSql & "              ,Z_年月日.年月日 "
	xSql = xSql & "              ,M社員.氏名 "
	xSql = xSql & "              ,M社員.社員区分"
	xSql = xSql & "              ,CASE WHEN M_祝祭日.年月日 IS NULL THEN 0 ELSE 1 END 祝祭日ﾌﾗｸﾞ "
	xSql = xSql & "              ,0 AS 勤怠ﾃﾞｰﾀ削除ﾌﾗｸﾞ "
	xSql = xSql & "          FROM Z_年月日 WITH (NOLOCK)"
	xSql = xSql & "     LEFT JOIN M_祝祭日 WITH (NOLOCK)"
	xSql = xSql & "            ON Z_年月日.年月日   = M_祝祭日.年月日 "
	
	xSql = xSql & "     INNER JOIN ( "
	xSql = xSql & "               SELECT "
	xSql = xSql & "                       企業CD "
	xSql = xSql & "                      ,店舗CD "
	xSql = xSql & "                      ,部署CD "
	xSql = xSql & "                      ,社員CD "
	xSql = xSql & "                      ,氏名 "
	xSql = xSql & "                      ,社員区分 "
	xSql = xSql & "                      ,新店舗開始日 "
	xSql = xSql & "                      ,新店舗CD "
	xSql = xSql & "                      ,新部署CD "
	xSql = xSql & "                  FROM M_社員 WITH (NOLOCK)"
	
	'本部・店舗ログイン時
	If apintFcKbn = 0 Then
		xSql = xSql & "         WHERE M_社員.企業CD = " & aplngKigyoCd
	Else
		xSql = xSql & "         WHERE RIGHT('00000000' + CONVERT(VARCHAR,M_社員.企業CD), 8) IN ('" & Mid(apstrTempTenpoCd,2,8) & "')"
	End If
	xSql = xSql & "               ) M社員 "
	

	If apintReqJoken = "1" Then
		'期間指定
		xSql = xSql & " ON Z_年月日.年月日 BETWEEN '" & apstrReqFromDate & "' AND '" & apstrReqToDate & "' "
	Else 
		'月度指定
		xSql = xSql & " ON Z_年月日.年月日 BETWEEN "
		xSql = xSql & "            (CASE WHEN  M社員.社員区分 = 0 Then '" & apstGatudoJ_FromDate & "' ELSE '" & apstGatudoP_FromDate & "' END)"
		xSql = xSql & "        AND (CASE WHEN  M社員.社員区分 = 0 Then '" & apstGatudoJ_ToDate & "' ELSE '" & apstGatudoP_ToDate & "' END)"
	End If
	'社員CD
	xSql = xSql & " AND M社員.社員CD IN (" & apstrKintaiJugyoinCD & ") "

	xSql = xSql & "            ) WK_社員 "
	xSql = xSql & " LEFT JOIN (  "
	'----------------------------------------------
	'　ｼﾌﾄﾃﾞｰﾀ
	'----------------------------------------------
	xSql = xSql & "        SELECT "
	xSql = xSql & "               E_勤怠F.企業CD "
	xSql = xSql & "              ,E_勤怠F.店舗CD "
	xSql = xSql & "              ,E_勤怠F.部署CD "
	xSql = xSql & "              ,E_勤怠F.社員CD "
	xSql = xSql & "              ,E_勤怠F.年月日 "
	xSql = xSql & "              ,1 AS ｼﾌﾄﾃﾞｰﾀﾌﾗｸﾞ "
	xSql = xSql & "              ,0 AS 勤怠ﾃﾞｰﾀﾌﾗｸﾞ "
	xSql = xSql & "              ,0 AS 応援ﾃﾞｰﾀﾌﾗｸﾞ "
	xSql = xSql & "              ,0 AS 勤怠ﾃﾞｰﾀ削除ﾌﾗｸﾞ "
	'本部・店舗ログイン時
	xSql = xSql & "              ,E_勤怠F.勤務区分 "
	xSql = xSql & "              ,E_勤怠F.出勤時間 "
	xSql = xSql & "              ,E_勤怠F.退勤時間 "
	xSql = xSql & "              ,E_勤怠F.実労働時間 労働時間 "
	xSql = xSql & "              ,VM_勤怠基本勤務区分設定.種別 VM_勤怠基本勤務区分設定種別 "
	xSql = xSql & "              ,VM_勤怠基本勤務区分設定.名称 VM_勤怠基本勤務区分設定名称 "
	xSql = xSql & "              ,E_勤怠F.休憩1開始時間 "
	xSql = xSql & "              ,E_勤怠F.休憩1終了時間 "
	xSql = xSql & "              ,E_勤怠F.休憩2開始時間 "
	xSql = xSql & "              ,E_勤怠F.休憩2終了時間 "
	xSql = xSql & "              ,E_勤怠F.休憩3開始時間 "
	xSql = xSql & "              ,E_勤怠F.休憩3終了時間 "
	
	xSql = xSql & "          FROM E_勤怠F WITH (NOLOCK)"

	xSql = xSql & " LEFT JOIN M_社員 WITH (NOLOCK) "
	xSql = xSql & "        ON E_勤怠F.企業CD   = M_社員.企業CD "
	xSql = xSql & "       AND E_勤怠F.社員CD   = M_社員.社員CD "
	xSql = xSql & " LEFT JOIN VM_勤怠基本勤務区分設定 WITH (NOLOCK)"
	xSql = xSql & "        ON E_勤怠F.企業CD   = VM_勤怠基本勤務区分設定.企業CD "
	xSql = xSql & "       AND E_勤怠F.店舗CD      = VM_勤怠基本勤務区分設定.店舗CD "
	xSql = xSql & "       AND E_勤怠F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
	xSql = xSql & " LEFT JOIN M_店舗 WITH (NOLOCK) "
	xSql = xSql & "        ON E_勤怠F.企業CD   = M_店舗.企業CD "
	xSql = xSql & "       AND E_勤怠F.店舗CD   = M_店舗.店舗CD "
	xSql = xSql & " LEFT JOIN M_部署 WITH (NOLOCK) "
	xSql = xSql & "        ON E_勤怠F.企業CD   = M_部署.企業CD "
	xSql = xSql & "       AND E_勤怠F.部署CD   = M_部署.部署CD "

	'差異があるデータ
	xSql = xSql & afGetDIfferenceSql(apstrReqBudRet,apstrReqSaiOn,apstrReqSaiOut,apstrReqWorkTimeDIff,"E_勤怠F")

	'本部・店舗ログイン時
	If apintFcKbn = 0 Then
		xSql = xSql & "         WHERE E_勤怠F.企業CD = " & aplngKigyoCd
	Else
		xSql = xSql & "         WHERE RIGHT('00000000' + CONVERT(VARCHAR,E_勤怠F.企業CD), 8) IN ('" & Mid(apstrTempTenpoCd,2,8) & "')"
	End If	

	If apintReqJoken = "1" Then
		'期間指定
		xSql = xSql & " AND E_勤怠F.年月日 BETWEEN '" & apstrReqFromDate & "' AND '" & apstrReqToDate & "' "
	Else 
		'月度指定
		xSql = xSql & " AND E_勤怠F.年月日 BETWEEN "
		xSql = xSql & "            (CASE WHEN  M_社員.社員区分 = 0 Then '" & apstGatudoJ_FromDate & "' ELSE '" & apstGatudoP_FromDate & "' END)"
		xSql = xSql & "        AND (CASE WHEN  M_社員.社員区分 = 0 Then '" & apstGatudoJ_ToDate & "' ELSE '" & apstGatudoP_ToDate & "' END)"
	End If
	
	'公休以外のデータ
	xSql = xSql & " AND E_勤怠F.勤務区分 <> 2 "

	xSql = xSql & "            ) 人員配置F "
	xSql = xSql & " ON 人員配置F.企業CD = WK_社員.企業CD "
	xSql = xSql & " AND 人員配置F.社員CD = WK_社員.社員CD  "
	xSql = xSql & " AND 人員配置F.年月日 = WK_社員.年月日  "

	xSql = xSql & " LEFT JOIN (  "
	'----------------------------------------------
	'　実績(勤怠)ﾃﾞｰﾀ
	'----------------------------------------------
	xSql = xSql & "        SELECT"
	xSql = xSql & "          TMP_勤怠F.企業CD"
	xSql = xSql & "          , TMP_勤怠F.店舗CD"
	xSql = xSql & "          , TMP_勤怠F.部署CD"
	xSql = xSql & "          , TMP_勤怠F.社員CD"
	xSql = xSql & "          , TMP_勤怠F.年月日"
	xSql = xSql & "          , TMP_勤怠F.ｼﾌﾄﾃﾞｰﾀﾌﾗｸﾞ"
	xSql = xSql & "          , TMP_勤怠F.勤怠ﾃﾞｰﾀﾌﾗｸﾞ"
	xSql = xSql & "          , TMP_勤怠F.応援ﾃﾞｰﾀﾌﾗｸﾞ"
	xSql = xSql & "          , TMP_勤怠F.勤怠ﾃﾞｰﾀ削除ﾌﾗｸﾞ"
	xSql = xSql & "          , TMP_勤怠F.出勤時間"
	xSql = xSql & "          , TMP_勤怠F.退勤時間"
	xSql = xSql & "          , TMP_勤怠F.休憩1開始時間"
	xSql = xSql & "          , TMP_勤怠F.休憩1終了時間"
	xSql = xSql & "          , TMP_勤怠F.休憩2開始時間"
	xSql = xSql & "          , TMP_勤怠F.休憩2終了時間"
	xSql = xSql & "          , TMP_勤怠F.休憩3開始時間"
	xSql = xSql & "          , TMP_勤怠F.休憩3終了時間"
	xSql = xSql & "          , TMP_勤怠F.勤務区分"
	xSql = xSql & "          , VM_勤怠基本勤務区分設定.種別 VM_勤怠基本勤務区分設定種別"
	xSql = xSql & "          , VM_勤怠基本勤務区分設定.名称 VM_勤怠基本勤務区分設定名称 "
	xSql = xSql & "        FROM"
	xSql = xSql & "          ( "
    If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BEFORE_2018 Then
        '勤怠2018以前
	    xSql = xSql & "            SELECT"
	    xSql = xSql & "              B_勤怠F.企業CD"
	    xSql = xSql & "              , B_勤怠F.店舗CD"
	    xSql = xSql & "              , B_勤怠F.部署CD"
	    xSql = xSql & "              , B_勤怠F.社員CD"
	    xSql = xSql & "              , B_勤怠F.年月日"
	    xSql = xSql & "              , 0 AS ｼﾌﾄﾃﾞｰﾀﾌﾗｸﾞ"
	    xSql = xSql & "              , 1 AS 勤怠ﾃﾞｰﾀﾌﾗｸﾞ"
	    xSql = xSql & "              , 0 AS 応援ﾃﾞｰﾀﾌﾗｸﾞ"
	    xSql = xSql & "              , (CASE WHEN 応援F.企業CD IS NULL THEN 0 ELSE 1 END) AS 勤怠ﾃﾞｰﾀ削除ﾌﾗｸﾞ"
	    xSql = xSql & "              , B_勤怠F.出勤時間"
	    xSql = xSql & "              , B_勤怠F.退勤時間"
	    xSql = xSql & "              , B_勤怠F.休憩1開始時間"
	    xSql = xSql & "              , B_勤怠F.休憩1終了時間"
	    xSql = xSql & "              , B_勤怠F.休憩2開始時間"
	    xSql = xSql & "              , B_勤怠F.休憩2終了時間"
	    xSql = xSql & "              , B_勤怠F.休憩3開始時間"
	    xSql = xSql & "              , B_勤怠F.休憩3終了時間"
	    xSql = xSql & "              , B_勤怠F.勤務区分 "
        xSql = xSql & "              , B_勤怠F.実労働時間 "
        xSql = xSql & "              , 応援F.実労働時間 AS 実労働時間_応援F"
	    xSql = xSql & "            FROM"
	    xSql = xSql & "              B_勤怠F WITH (NOLOCK)"
	    xSql = xSql & "              INNER JOIN M_勤怠基本 WITH (NOLOCK) "
	    xSql = xSql & "                ON M_勤怠基本.企業CD = B_勤怠F.企業CD "
	    xSql = xSql & "                AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_BEFORE_2018
	    xSql = xSql & "              LEFT JOIN ( "
	    xSql = xSql & "                SELECT"
	    xSql = xSql & "                  企業CD"
	    xSql = xSql & "                  , 社員CD"
	    xSql = xSql & "                  , 年月日"
	    xSql = xSql & "                  , SUM(B_応援F.実労働時間) AS 実労働時間 "
	    xSql = xSql & "                FROM"
	    xSql = xSql & "                  B_応援F WITH (NOLOCK)"  
	    '本部・店舗ログイン時
	    If apintFcKbn = 0 Then
		    xSql = xSql & "         WHERE B_応援F.企業CD = " & aplngKigyoCd
	    Else
		    xSql = xSql & "         WHERE RIGHT('00000000' + CONVERT(VARCHAR,B_応援F.企業CD), 8) IN ('" & Mid(apstrTempTenpoCd,2,8) & "')"
	    End If
	    xSql = xSql & "                  AND B_応援F.社員CD IN (" & apstrKintaiJugyoinCD & ")"
	    xSql = xSql & "                GROUP BY"
	    xSql = xSql & "                  企業CD"
	    xSql = xSql & "                  , 社員CD"
	    xSql = xSql & "                  , 年月日"
	    xSql = xSql & "              ) 応援F "
	    xSql = xSql & "                ON B_勤怠F.企業CD = 応援F.企業CD "
	    xSql = xSql & "                AND B_勤怠F.社員CD = 応援F.社員CD" 
	    xSql = xSql & "                AND B_勤怠F.年月日 = 応援F.年月日 "
    End If
    If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Then
        xSql = xSql & "            UNION "
    End If
    If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then
        '勤怠2018移行済み
	    xSql = xSql & "            SELECT"
	    xSql = xSql & "              B_勤怠実績F.企業CD"
	    xSql = xSql & "              , B_勤怠実績F.店舗CD"
	    xSql = xSql & "              , B_勤怠実績F.部署CD"
	    xSql = xSql & "              , B_勤怠実績F.社員CD"
	    xSql = xSql & "              , B_勤怠実績F.年月日"
	    xSql = xSql & "              , 0 AS ｼﾌﾄﾃﾞｰﾀﾌﾗｸﾞ"
	    xSql = xSql & "              , 1 AS 勤怠ﾃﾞｰﾀﾌﾗｸﾞ"
	    xSql = xSql & "              , 0 AS 応援ﾃﾞｰﾀﾌﾗｸﾞ"
	    xSql = xSql & "              , (CASE WHEN 応援F.企業CD IS NULL THEN 0 ELSE 1 END) AS 勤怠ﾃﾞｰﾀ削除ﾌﾗｸﾞ"
	    xSql = xSql & "              , B_勤怠実績F.出勤時間"
	    xSql = xSql & "              , B_勤怠実績F.退勤時間"
	    xSql = xSql & "              , B_勤怠実績F.休憩1開始時間"
	    xSql = xSql & "              , B_勤怠実績F.休憩1終了時間"
	    xSql = xSql & "              , B_勤怠実績F.休憩2開始時間"
	    xSql = xSql & "              , B_勤怠実績F.休憩2終了時間"
	    xSql = xSql & "              , B_勤怠実績F.休憩3開始時間"
	    xSql = xSql & "              , B_勤怠実績F.休憩3終了時間"
	    xSql = xSql & "              , B_勤怠実績F.勤務区分 "
        xSql = xSql & "              , B_勤怠実績F.実労働時間 "
        xSql = xSql & "              , 応援F.実労働時間 AS 実労働時間_応援F"
	    xSql = xSql & "            FROM"
	    xSql = xSql & "              B_勤怠実績F WITH (NOLOCK)"
	    xSql = xSql & "              INNER JOIN M_勤怠基本 WITH (NOLOCK) "
	    xSql = xSql & "                ON M_勤怠基本.企業CD = B_勤怠実績F.企業CD "
	    xSql = xSql & "                AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_AFTER_2018
	    xSql = xSql & "              LEFT JOIN ( "
	    xSql = xSql & "                SELECT"
	    xSql = xSql & "                  企業CD"
	    xSql = xSql & "                  , 社員CD"
	    xSql = xSql & "                  , 年月日"
	    xSql = xSql & "                  , SUM(B_応援実績F.実労働時間) AS 実労働時間 "
	    xSql = xSql & "                FROM"
	    xSql = xSql & "                  B_応援実績F WITH (NOLOCK)"
	    '本部・店舗ログイン時
	    If apintFcKbn = 0 Then
		    xSql = xSql & "         WHERE B_応援実績F.企業CD = " & aplngKigyoCd
	    Else
		    xSql = xSql & "         WHERE RIGHT('00000000' + CONVERT(VARCHAR,B_応援実績F.企業CD), 8) IN ('" & Mid(apstrTempTenpoCd,2,8) & "')"
	    End If
	    xSql = xSql & "                  AND B_応援実績F.社員CD IN (" & apstrKintaiJugyoinCD & ")"
	    xSql = xSql & "                GROUP BY"
	    xSql = xSql & "                  企業CD"
	    xSql = xSql & "                  , 社員CD"
	    xSql = xSql & "                  , 年月日"
	    xSql = xSql & "              ) 応援F "
	    xSql = xSql & "                ON B_勤怠実績F.企業CD = 応援F.企業CD "
	    xSql = xSql & "                AND B_勤怠実績F.社員CD = 応援F.社員CD "
	    xSql = xSql & "                AND B_勤怠実績F.年月日 = 応援F.年月日"
    End If
	xSql = xSql & "          ) AS TMP_勤怠F "
	xSql = xSql & "          LEFT JOIN VM_勤怠基本勤務区分設定 WITH (NOLOCK)"
	xSql = xSql & "            ON TMP_勤怠F.企業CD = VM_勤怠基本勤務区分設定.企業CD "
	xSql = xSql & "            AND TMP_勤怠F.店舗CD = VM_勤怠基本勤務区分設定.店舗CD "
	xSql = xSql & "            AND TMP_勤怠F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
	xSql = xSql & "          LEFT JOIN M_社員 WITH (NOLOCK)"
	xSql = xSql & "            ON TMP_勤怠F.企業CD = M_社員.企業CD "
	xSql = xSql & "            AND TMP_勤怠F.社員CD = M_社員.社員CD"

	'差異があるデータ
	xSql = xSql & afGetDIfferenceSql(apstrReqBudRet,apstrReqSaiOn,apstrReqSaiOut,apstrReqWorkTimeDIff,"TMP_勤怠F")
	
	'本部・店舗ログイン時
	If apintFcKbn = 0 Then
		xSql = xSql & "         WHERE TMP_勤怠F.企業CD = " & aplngKigyoCd
	Else
		xSql = xSql & "         WHERE RIGHT('00000000' + CONVERT(VARCHAR,TMP_勤怠F.企業CD), 8) IN ('" & Mid(apstrTempTenpoCd,2,8) & "')"
	End If
	xSql = xSql & "           AND TMP_勤怠F.社員CD IN (" & apstrKintaiJugyoinCD & ")"

	If apintReqJoken = "1" Then
		'期間指定
		xSql = xSql & " AND TMP_勤怠F.年月日 BETWEEN '" & apstrReqFromDate & "' AND '" & apstrReqToDate & "' "
	Else 
		'月度指定
		xSql = xSql & " AND TMP_勤怠F.年月日 BETWEEN "
		xSql = xSql & "            (CASE WHEN  M_社員.社員区分 = 0 Then '" & apstGatudoJ_FromDate & "' ELSE '" & apstGatudoP_FromDate & "' END)"
		xSql = xSql & "        AND (CASE WHEN  M_社員.社員区分 = 0 Then '" & apstGatudoJ_ToDate & "' ELSE '" & apstGatudoP_ToDate & "' END)"
	End If

	xSql = xSql & "         AND NOT ( TMP_勤怠F.勤務区分 = 2 "
	If apintReqHyojiJoken = "0" Then
	'【日別】
	xSql = xSql & "                     OR (    TMP_勤怠F.実労働時間 <> 0 "
	xSql = xSql & "                         AND TMP_勤怠F.実労働時間 = ISNULL(TMP_勤怠F.実労働時間_応援F,0) "
	xSql = xSql & "                        ) "
	End If
	xSql = xSql & "                     OR (    TMP_勤怠F.実労働時間 = 0 "
	xSql = xSql & "                         AND VM_勤怠基本勤務区分設定.種別 = 0 "
	xSql = xSql & "                        ) "
	xSql = xSql & "                   ) "

	xSql = xSql & "            ) 勤怠F "
	xSql = xSql & " ON 勤怠F.企業CD = WK_社員.企業CD "
	xSql = xSql & " AND 勤怠F.社員CD = WK_社員.社員CD  "
	xSql = xSql & " AND 勤怠F.年月日 = WK_社員.年月日  "
	
	xSql = xSql & " LEFT JOIN (  "
	'----------------------------------------------
	'　実績(応援)ﾃﾞｰﾀ
	'----------------------------------------------
	xSql = xSql & "        SELECT"
	xSql = xSql & "          TMP_応援F.企業CD"
	xSql = xSql & "          , TMP_応援F.店舗CD"
	xSql = xSql & "          , TMP_応援F.部署CD"
	xSql = xSql & "          , TMP_応援F.社員CD"
	xSql = xSql & "          , TMP_応援F.年月日"
	xSql = xSql & "          , TMP_応援F.ｼﾌﾄﾃﾞｰﾀﾌﾗｸﾞ"
	xSql = xSql & "          , TMP_応援F.勤怠ﾃﾞｰﾀﾌﾗｸﾞ"
	xSql = xSql & "          , TMP_応援F.応援ﾃﾞｰﾀﾌﾗｸﾞ"
	xSql = xSql & "          , TMP_応援F.勤怠ﾃﾞｰﾀ削除ﾌﾗｸﾞ "
	xSql = xSql & "        FROM"
	xSql = xSql & "          ( "
    If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BEFORE_2018 Then
        '勤怠2018以前
	    xSql = xSql & "            SELECT"
	    xSql = xSql & "              B_応援F.企業CD"
	    xSql = xSql & "              , B_応援F.店舗CD"
	    xSql = xSql & "              , B_応援F.部署CD"
	    xSql = xSql & "              , B_応援F.社員CD"
	    xSql = xSql & "              , B_応援F.年月日"
	    xSql = xSql & "              , 0 AS ｼﾌﾄﾃﾞｰﾀﾌﾗｸﾞ"
	    xSql = xSql & "              , 0 AS 勤怠ﾃﾞｰﾀﾌﾗｸﾞ"
	    xSql = xSql & "              , 1 AS 応援ﾃﾞｰﾀﾌﾗｸﾞ"
	    xSql = xSql & "              , 0 AS 勤怠ﾃﾞｰﾀ削除ﾌﾗｸﾞ "
        xSql = xSql & "              , B_応援F.実労働時間"
	    xSql = xSql & "            FROM"
	    xSql = xSql & "              B_応援F WITH (NOLOCK)"
	    xSql = xSql & "              INNER JOIN M_勤怠基本 WITH (NOLOCK) "
	    xSql = xSql & "                ON M_勤怠基本.企業CD = B_応援F.企業CD "
	    xSql = xSql & "                AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_BEFORE_2018
	    xSql = xSql & "              INNER JOIN B_勤怠F WITH (NOLOCK)"
	    xSql = xSql & "                ON B_応援F.企業CD = B_勤怠F.企業CD "
	    xSql = xSql & "                AND B_応援F.社員CD = B_勤怠F.社員CD "
	    xSql = xSql & "                AND B_応援F.年月日 = B_勤怠F.年月日 "
    End If
    If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Then
        xSql = xSql & "            UNION "
    End If
    If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then
        '勤怠2018移行済み
	    xSql = xSql & "            SELECT"
	    xSql = xSql & "              B_応援実績F.企業CD"
	    xSql = xSql & "              , B_応援実績F.店舗CD"
	    xSql = xSql & "              , B_応援実績F.部署CD"
	    xSql = xSql & "              , B_応援実績F.社員CD"
	    xSql = xSql & "              , B_応援実績F.年月日"
	    xSql = xSql & "              , 0 AS ｼﾌﾄﾃﾞｰﾀﾌﾗｸﾞ"
	    xSql = xSql & "              , 0 AS 勤怠ﾃﾞｰﾀﾌﾗｸﾞ"
	    xSql = xSql & "              , 1 AS 応援ﾃﾞｰﾀﾌﾗｸﾞ"
	    xSql = xSql & "              , 0 AS 勤怠ﾃﾞｰﾀ削除ﾌﾗｸﾞ "
        xSql = xSql & "              , B_応援実績F.実労働時間"
	    xSql = xSql & "            FROM"
	    xSql = xSql & "              B_応援実績F WITH (NOLOCK)"
	    xSql = xSql & "              INNER JOIN M_勤怠基本 WITH (NOLOCK) "
	    xSql = xSql & "                ON M_勤怠基本.企業CD = B_応援実績F.企業CD "
	    xSql = xSql & "                AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_AFTER_2018
	    xSql = xSql & "              INNER JOIN B_勤怠実績F WITH (NOLOCK)"
	    xSql = xSql & "                ON B_応援実績F.企業CD = B_勤怠実績F.企業CD "
	    xSql = xSql & "                AND B_応援実績F.社員CD = B_勤怠実績F.社員CD "
	    xSql = xSql & "                AND B_応援実績F.年月日 = B_勤怠実績F.年月日"
    End If
	xSql = xSql & "          ) AS TMP_応援F"
	xSql = xSql & " LEFT JOIN M_社員  WITH (NOLOCK)"
	xSql = xSql & "        ON  TMP_応援F.企業CD   = M_社員.企業CD "
	xSql = xSql & "       AND  TMP_応援F.社員CD   = M_社員.社員CD "

	'差異があるデータ
	xSql = xSql & afGetDIfferenceSql(apstrReqBudRet,apstrReqSaiOn,apstrReqSaiOut,apstrReqWorkTimeDIff,"TMP_応援F")
	
	'「選択なし」の場合、店舗は条件に加えない
	'店舗選択ありの場合
	'本部・店舗ログイン時
	If apintFcKbn = 0 Then
		If apstrTempTenpoCd <> "0" Then
			xSql = xSql & "         WHERE TMP_応援F.企業CD = " & aplngKigyoCd
		End If
	Else
		xSql = xSql & "             WHERE RIGHT('00000000' + CONVERT(VARCHAR,TMP_応援F.企業CD), 8) IN ('" & Mid(apstrTempTenpoCd,2,8) & "')"
	End If
	xSql = xSql & "                  AND TMP_応援F.社員CD IN (" & apstrKintaiJugyoinCD & ")"

	If apintReqJoken = "1" Then
		'期間指定
		xSql = xSql & " AND TMP_応援F.年月日 BETWEEN '" & apstrReqFromDate & "' AND '" & apstrReqToDate & "' "
	Else 
		'月度指定
		xSql = xSql & " AND TMP_応援F.年月日 BETWEEN "
		xSql = xSql & "            (CASE WHEN  M_社員.社員区分 = 0 Then '" & apstGatudoJ_FromDate & "' ELSE '" & apstGatudoP_FromDate & "' END)"
		xSql = xSql & "        AND (CASE WHEN  M_社員.社員区分 = 0 Then '" & apstGatudoJ_ToDate & "' ELSE '" & apstGatudoP_ToDate & "' END)"
	End If
	
	xSql = xSql & " AND TMP_応援F.実労働時間 <> 0 "
	
	xSql = xSql & "                   ) 応援F "
	xSql = xSql & " ON 応援F.企業CD = WK_社員.企業CD  "
	xSql = xSql & " AND 応援F.社員CD = WK_社員.社員CD  "
	xSql = xSql & " AND 応援F.年月日 = WK_社員.年月日 "

	xSql = xSql & " LEFT JOIN (  "
	'----------------------------------------------
	'　実績(応援)ﾃﾞｰﾀ
	'----------------------------------------------
	xSql = xSql & "        SELECT "
	xSql = xSql & "               E_応援F.企業CD "
	xSql = xSql & "              ,E_応援F.店舗CD "
	xSql = xSql & "              ,E_応援F.部署CD "
	xSql = xSql & "              ,E_応援F.社員CD "
	xSql = xSql & "              ,E_応援F.年月日 "
	xSql = xSql & "              ,0 AS ｼﾌﾄﾃﾞｰﾀﾌﾗｸﾞ "
	xSql = xSql & "              ,0 AS 勤怠ﾃﾞｰﾀﾌﾗｸﾞ "
	xSql = xSql & "              ,0 AS 応援ﾃﾞｰﾀﾌﾗｸﾞ "
	xSql = xSql & "              ,0 AS 勤怠ﾃﾞｰﾀ削除ﾌﾗｸﾞ "
	xSql = xSql & "              ,1 AS ｼﾌﾄ応援ﾃﾞｰﾀﾌﾗｸﾞ "
	xSql = xSql & "          FROM E_応援F WITH (NOLOCK)"
	xSql = xSql & "    INNER JOIN E_勤怠F WITH (NOLOCK)"
	xSql = xSql & "            ON E_応援F.企業CD = E_勤怠F.企業CD "
	xSql = xSql & "           AND E_応援F.社員CD = E_勤怠F.社員CD "
	xSql = xSql & "           AND E_応援F.年月日 = E_勤怠F.年月日 "
	xSql = xSql & " LEFT JOIN M_社員 WITH (NOLOCK) "
	xSql = xSql & "        ON  E_応援F.企業CD   = M_社員.企業CD "
	xSql = xSql & "       AND  E_応援F.社員CD   = M_社員.社員CD "
	
	'差異があるデータ
	xSql = xSql & afGetDIfferenceSql(apstrReqBudRet,apstrReqSaiOn,apstrReqSaiOut,apstrReqWorkTimeDIff,"E_応援F")
	
	'「選択なし」の場合、店舗は条件に加えない
	'店舗選択ありの場合
	'本部・店舗ログイン時
	If apintFcKbn = 0 Then
		If apstrTempTenpoCd <> "0" Then
			xSql = xSql & "         WHERE E_応援F.企業CD = " & aplngKigyoCd
		End If
	Else
		xSql = xSql & "             WHERE RIGHT('00000000' + CONVERT(VARCHAR,E_応援F.企業CD), 8) IN ('" & Mid(apstrTempTenpoCd,2,8) & "')"
	End If
	xSql = xSql & "                  AND E_応援F.社員CD IN (" & apstrKintaiJugyoinCD & ")"

	If apintReqJoken = "1" Then
		'期間指定
		xSql = xSql & " AND E_応援F.年月日 BETWEEN '" & apstrReqFromDate & "' AND '" & apstrReqToDate & "' "
	Else 
		'月度指定
		xSql = xSql & " AND E_応援F.年月日 BETWEEN "
		xSql = xSql & "            (CASE WHEN  M_社員.社員区分 = 0 Then '" & apstGatudoJ_FromDate & "' ELSE '" & apstGatudoP_FromDate & "' END)"
		xSql = xSql & "        AND (CASE WHEN  M_社員.社員区分 = 0 Then '" & apstGatudoJ_ToDate & "' ELSE '" & apstGatudoP_ToDate & "' END)"
	End If
	
	xSql = xSql & " AND E_応援F.実労働時間 <> 0 "
	
	xSql = xSql & "                   ) E応援F "
	xSql = xSql & " ON E応援F.企業CD = WK_社員.企業CD  "
	xSql = xSql & " AND E応援F.社員CD = WK_社員.社員CD  "
	xSql = xSql & " AND E応援F.年月日 = WK_社員.年月日 "
	
	xSql = xSql & " LEFT JOIN M_社員 WITH (NOLOCK) "
	xSql = xSql & "        ON M_社員.企業CD = WK_社員.企業CD "
	xSql = xSql & "       AND M_社員.社員CD = WK_社員.社員CD "
	xSql = xSql & " LEFT JOIN M_店舗 WITH (NOLOCK) "
	xSql = xSql & "        ON M_店舗.企業CD = WK_社員.企業CD "
		'本部・店舗ログイン時
	If apintFcKbn = 0 Then
		xSql = xSql & "    AND M_店舗.店舗CD = " & apstrTempTenpoCd & ""
	Else
		xSql = xSql & "    AND M_店舗.店舗CD = " & Mid(apstrTempTenpoCd,10,4) & ""
	End If
	xSql = xSql & " LEFT JOIN M_部署 WITH (NOLOCK) "
	xSql = xSql & "        ON M_部署.企業CD = WK_社員.企業CD "
	xSql = xSql & "       AND M_部署.部署CD = " & apstrReqSelBusyoCd & ""
	xSql = xSql & " LEFT JOIN VM_店舗別勤怠設定 WITH (NOLOCK)  "
	xSql = xSql & "        ON VM_店舗別勤怠設定.企業CD = WK_社員.企業CD "
	xSql = xSql & "       AND VM_店舗別勤怠設定.店舗CD = WK_社員.名称取得店舗CD "
	xSql = xSql & " LEFT JOIN M_店舗 M名称取得店舗 WITH (NOLOCK)"
	xSql = xSql & "        ON M名称取得店舗.企業CD = WK_社員.企業CD "
	xSql = xSql & "       AND M名称取得店舗.店舗CD = WK_社員.名称取得店舗CD "
	xSql = xSql & " LEFT JOIN M_部署 M名称取得部署 WITH (NOLOCK)"
	xSql = xSql & "        ON M名称取得部署.企業CD = WK_社員.企業CD "
	xSql = xSql & "       AND M名称取得部署.部署CD = WK_社員.名称取得部署CD "
		xSql = xSql & xJoinSql
	'条件
	xWhereSql = ""
	If apstrReqEmployee <> "2" Then
		xWhereSql = " WHERE "
		If apstrReqEmployee = "0" Then
			'社員
			xWhereSql = xWhereSql & " M_社員.社員区分 = 0 "
		Else
			'PA	
			xWhereSql = xWhereSql & " M_社員.社員区分 <> 0 "
		End If
	End If

	'ｼﾞｰ・ｻﾞｰログイン時
	If apintFcKbn <> 0 Then
		'企業選択時
		If apstrReqSelKigyoCd <> "0" Then
			If xWhereSql = "" Then
				xWhereSql = " WHERE "
			Else
				xWhereSql = xWhereSql & " AND "
			End If
			xWhereSql = xWhereSql & " WK_社員.企業CD = " & apstrReqSelKigyoCd & " "
		End If
	End If

	'従業員CD指定時
	If aplngReqEmployeeCD <> "" Then
		If xWhereSql = "" Then
			xWhereSql = " WHERE "
		Else
			xWhereSql = xWhereSql & " AND "
		End If
		xWhereSql = xWhereSql & " M_社員.表示用社員CD = " & aplngReqEmployeeCD & " "
	ElseIf aplnglinkEmployeeCD <> "" Then
		If xWhereSql = "" Then
			xWhereSql = " WHERE "
		Else
			xWhereSql = xWhereSql & " AND "
		End If
		xWhereSql = xWhereSql & " M_社員.表示用社員CD = " & aplnglinkEmployeeCD & " "
	End If
	xSql = xSql & xWhereSql

	xSql = xSql & " GROUP BY "
	xSql = xSql & "        WK_社員.企業CD"
	xSql = xSql & "       ,WK_社員.名称取得店舗CD"
	xSql = xSql & "       ,WK_社員.名称取得部署CD"
	xSql = xSql & "       ,WK_社員.社員CD"
	xSql = xSql & "       ,WK_社員.年月日"
	xSql = xSql & "       ,M_社員.氏名"
	xSql = xSql & "       ,M_社員.社員区分"
	xSql = xSql & "       ,M_店舗.店舗名称"
	xSql = xSql & "       ,M_部署.部署名称"
	xSql = xSql & "       ,VM_店舗別勤怠設定.開始時間"
	xSql = xSql & "       " & cfIIf(xItemTenpoNM = "NULL" ,"", "," & xItemTenpoNM)
	xSql = xSql & "       " & cfIIf(xItemKigyoCD_L = "NULL" ,"", "," & xItemKigyoCD_L)
	xSql = xSql & "       " & cfIIf(xItemKigyoNM_L = "NULL" ,"", "," & xItemKigyoNM_L)
	xSql = xSql & "       " & cfIIf(xItemKigyoDisp_R = "NULL" ,"", "," & xItemKigyoDisp_R)
	xSql = xSql & "       ,WK_社員.祝祭日ﾌﾗｸﾞ"

	'----------------------------------------------
	'　ｼﾌﾄﾃﾞｰﾀ
	'----------------------------------------------
	xSql = xSql & "       ,人員配置F.勤務区分 "
	xSql = xSql & "       ,人員配置F.出勤時間 "
	xSql = xSql & "       ,人員配置F.退勤時間 "
	xSql = xSql & "       ,人員配置F.労働時間 "
	xSql = xSql & "       ,人員配置F.VM_勤怠基本勤務区分設定種別 "
	xSql = xSql & "       ,人員配置F.VM_勤怠基本勤務区分設定名称 "
	xSql = xSql & "       ,M名称取得店舗.店舗名称 "
	xSql = xSql & "       ,M名称取得部署.部署名称 "
	
	'----------------------------------------------
	'　実績(勤怠)ﾃﾞｰﾀ
	'----------------------------------------------
	xSql = xSql & "       ,勤怠F.出勤時間 "
	xSql = xSql & "       ,勤怠F.退勤時間 "
	xSql = xSql & "       ,勤怠F.休憩1開始時間 "
	xSql = xSql & "       ,勤怠F.休憩1終了時間 "
	xSql = xSql & "       ,勤怠F.休憩2開始時間 "
	xSql = xSql & "       ,勤怠F.休憩2終了時間 "
	xSql = xSql & "       ,勤怠F.休憩3開始時間 "
	xSql = xSql & "       ,勤怠F.休憩3終了時間 "
	xSql = xSql & "       ,勤怠F.勤務区分 "
	xSql = xSql & "       ,勤怠F.VM_勤怠基本勤務区分設定種別 "
	xSql = xSql & "       ,勤怠F.VM_勤怠基本勤務区分設定名称 "
	
	'----------------------------------------------
	'　ｼﾌﾄﾃﾞｰﾀ
	'----------------------------------------------
	xSql = xSql & "          ,人員配置F.休憩1開始時間"
	xSql = xSql & "          ,人員配置F.休憩1終了時間"
	xSql = xSql & "          ,人員配置F.休憩2開始時間"
	xSql = xSql & "          ,人員配置F.休憩2終了時間"
	xSql = xSql & "          ,人員配置F.休憩3開始時間"
	xSql = xSql & "          ,人員配置F.休憩3終了時間"

	Call csOutputSqlLogDebug("afGetJyugyoin_jugyoin(crw.asp)", xSql, apblnConst_DebugMode)


	'SQL実行
	xResult = cfMkArraySearchData(xSql,xCnt,apstrJyugyoinData,False)
	Select Case xResult
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetJyugyoin_jugyoin(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			asEditError(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
			asEditError(SQL_DATA_NONE)
			Exit Function
	End Select

	afGetJyugyoin_jugyoin = true

End Function



Function afCreateSQL_jugyoin()
'************************************************************************
'*  関数名      : Function afCreateSQL_jugyoin()
'*  機能概要    : 明細取得SQLの作成
'*  引数        : 無し
'*  戻り値      : True:成功 / False:失敗
'*  備考        : 
'*  更新履歴    : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*              : Rev15.9.1 自動チェックツールの判定箇所を修正 by 力久
'*              : Rev15.9.7 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*              : Rev16.6.2 60進表示の不具合対応 by 福岡
'*              : Rev 21.8.9  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by tamura
'************************************************************************
Dim xCnt
Dim xAddIdx			'ｼﾌﾄ出勤時間加算用ｲﾝﾃﾞｯｸｽ
Dim xTimeIdx		'時間用ｲﾝﾃﾞｯｸｽ
Dim xResult

	'----------------------------------------------
	'　結果表示処理(1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ)分岐
	'----------------------------------------------
	If CLng(apintDispMode) = 1 Then
		apstrSql = ""
		apstrSql = apstrSql & "SELECT "
		apstrSql = apstrSql & "   SVE_ｼﾌﾄ予定実績表.部署名称 "
		apstrSql = apstrSql & " , CASE "
		apstrSql = apstrSql & "     WHEN SVE_ｼﾌﾄ予定実績表.社員区分 = '0' Then '社員' "
		apstrSql = apstrSql & "     WHEN SVE_ｼﾌﾄ予定実績表.社員区分 = '1' Then 'パート' "
		apstrSql = apstrSql & "     WHEN SVE_ｼﾌﾄ予定実績表.社員区分 = '2' Then 'ｱﾙﾊﾞｲﾄ' "
		apstrSql = apstrSql & "   End AS 社員区分"
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.社員名称 "

		'ｼﾌﾄ時間の取得
		For xAddIdx = 1 To 9
			apstrSql = apstrSql & ", SVE_ｼﾌﾄ予定実績表.ｼﾌﾄ出勤時間" & xAddIdx
		Next

		'ｼﾌﾄ時間の取得
		For xAddIdx = 1 To 9
			apstrSql = apstrSql & ", SVE_ｼﾌﾄ予定実績表.ｼﾌﾄ退勤時間" & xAddIdx
		Next

		'実績時間の取得
		For xAddIdx = 1 To 9
			apstrSql = apstrSql & ", SVE_ｼﾌﾄ予定実績表.実績出勤時間" & xAddIdx
		Next

		'実績時間の取得
		For xAddIdx = 1 To 9
			apstrSql = apstrSql & ", SVE_ｼﾌﾄ予定実績表.実績退勤時間" & xAddIdx
		Next

		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.ｼﾌﾄ時間 "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.実績時間 "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.ｼﾌﾄ勤務区分名称 "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.勤務区分名称 "

		'合計(来客人数)の取得
		For xTimeIdx = 0 To P_CON_TIME_COUNT
			apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.来客人数_時間別" & xTimeIdx
		next

		'合計(売上実績(千円))の取得
		For xTimeIdx = 0 To P_CON_TIME_COUNT
			apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.売上実績_時間別" & xTimeIdx
		next

		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.所属店舗CD"
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.所属店舗名称 "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.所属部署CD"
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.所属部署名称 "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.ｼﾌﾄ表示不可ﾌﾗｸﾞ"
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.実績表示不可ﾌﾗｸﾞ"
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.店舗名称 "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.企業CD "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.店舗CD "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.部署CD "

		apstrSql = apstrSql & " , CASE WHEN 勤務区分差異.企業CD IS NULL THEN '0' "
		apstrSql = apstrSql & "        ELSE '1' "
		apstrSql = apstrSql & "   END AS 勤務区分 "
		apstrSql = apstrSql & " , CASE WHEN 表示不可ﾌﾗｸﾞ.企業CD IS NULL THEN '0' "
		apstrSql = apstrSql & "        ELSE '1' "
		apstrSql = apstrSql & "   END AS 表示不可ﾌﾗｸﾞ "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.ｼﾌﾄ勤務区分 "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.勤務区分 "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.開始時間 "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.表示用社員CD "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.乖離時間 "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.曜日 "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.年月日 "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.祝祭日ﾌﾗｸﾞ "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.着地予測時間ﾌﾗｸﾞ "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.着地予測時間 "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.応援表示ﾌﾗｸﾞ "
		apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.対象期間 "
        apstrSql = apstrSql & "," & cfConvertDecimalToSexagesimalSql("SVE_ｼﾌﾄ予定実績表.ｼﾌﾄ時間","ｼﾌﾄ時間_60")
        apstrSql = apstrSql & "," & cfConvertDecimalToSexagesimalSql("SVE_ｼﾌﾄ予定実績表.実績時間","実績時間_60")
        apstrSql = apstrSql & "," & cfConvertDecimalToSexagesimalSql("SVE_ｼﾌﾄ予定実績表.乖離時間","乖離時間_60")
        apstrSql = apstrSql & "," & cfConvertDecimalToSexagesimalSql("SVE_ｼﾌﾄ予定実績表.着地予測時間","着地予測時間_60")
	    apstrSQL = apstrSQL & ",VM_店舗別勤怠設定.時間表示方法"

	Else
		apstrSql = "SELECT * "
		apstrSql = apstrSql & " , CASE WHEN (SVE_ｼﾌﾄ予定実績表.所属店舗CD = SVE_ｼﾌﾄ予定実績表.店舗CD) AND "
		apstrSql = apstrSql & "             (SVE_ｼﾌﾄ予定実績表.所属部署CD = SVE_ｼﾌﾄ予定実績表.部署CD) THEN NULL "
		apstrSql = apstrSql & "        ELSE   '応援元店舗名：' +  SVE_ｼﾌﾄ予定実績表.所属店舗名称 + '　　'"
		apstrSql = apstrSql & "             + '応援元部署名：' +  SVE_ｼﾌﾄ予定実績表.所属部署名称 "
		apstrSql = apstrSql & "   END AS 応援元名称 "
		'注意書き表示判断
		If apintChuiMsgFlg Then
			apstrSql = apstrSql & " , 1 AS 注意書き "
		Else
			apstrSql = apstrSql & " , 0 AS 注意書き "
		End If
        apstrSql = apstrSql & "," & cfConvertDecimalToSexagesimalSql("SVE_ｼﾌﾄ予定実績表.ｼﾌﾄ時間","ｼﾌﾄ時間_60")
        apstrSql = apstrSql & "," & cfConvertDecimalToSexagesimalSql("SVE_ｼﾌﾄ予定実績表.実績時間","実績時間_60")
        apstrSql = apstrSql & "," & cfConvertDecimalToSexagesimalSql("SVE_ｼﾌﾄ予定実績表.乖離時間","乖離時間_60")
        apstrSql = apstrSql & "," & cfConvertDecimalToSexagesimalSql("SVE_ｼﾌﾄ予定実績表.着地予測時間","着地予測時間_60")
	    apstrSQL = apstrSQL & ",VM_店舗別勤怠設定.時間表示方法"
	End If
	'********  改ページ処理'
	apstrSql = apstrSql & " , RIGHT('00000000' + CONVERT(VARCHAR,SVE_ｼﾌﾄ予定実績表.企業CD), 8) + RIGHT('00000000' + CONVERT(VARCHAR,SVE_ｼﾌﾄ予定実績表.表示用社員CD), 8) AS 改ページキー "
	apstrSql = apstrSql & " , SVE_ｼﾌﾄ予定実績表.開始時間 AS ﾌｯﾀｰ用開始時間 "

	apstrSql = apstrSql & " , CASE WHEN SVE_ｼﾌﾄ予定実績表.企業CD = " & aplngKigyoCd & " THEN 0 "
	apstrSql = apstrSql & "        ELSE SVE_ｼﾌﾄ予定実績表.企業CD "
	apstrSql = apstrSql & "   END AS 並び順企業CD "

	apstrSql = apstrSql & " , CASE WHEN SVE_ｼﾌﾄ予定実績表.店舗CD = SVE_ｼﾌﾄ予定実績表.所属店舗CD THEN 0 "
	apstrSql = apstrSql & "        ELSE SVE_ｼﾌﾄ予定実績表.所属店舗CD "
	apstrSql = apstrSql & "   END AS 並び順店舗CD "

	apstrSql = apstrSql & " , CASE WHEN SVE_ｼﾌﾄ予定実績表.部署CD = SVE_ｼﾌﾄ予定実績表.所属部署CD THEN 0 "
	apstrSql = apstrSql & "        ELSE SVE_ｼﾌﾄ予定実績表.所属部署CD "
	apstrSql = apstrSql & "   END AS 並び順部署CD "
	apstrSql = apstrSql & " , CASE WHEN SVE_ｼﾌﾄ予定実績表.祝祭日ﾌﾗｸﾞ = 1"
	apstrSql = apstrSql & "        THEN '2'"
	apstrSql = apstrSql & "        WHEN CAST(DATEPART(w, CAST(SVE_ｼﾌﾄ予定実績表.[年月日] AS DATETIME)) AS VARCHAR) = '1'"
	apstrSql = apstrSql & "        THEN '2'"
	apstrSql = apstrSql & "        WHEN CAST(DATEPART(w, CAST(SVE_ｼﾌﾄ予定実績表.[年月日] AS DATETIME)) AS VARCHAR) = '7'"
	apstrSql = apstrSql & "        THEN '1'"
	apstrSql = apstrSql & "        ELSE '0'"
	apstrSql = apstrSql & "   END AS 曜日区分"

	'** FROM **
	apstrSql = apstrSql & "  FROM SVE_ｼﾌﾄ予定実績表 "

	'勤務区分差異、表示不可ﾌﾗｸﾞを取得
	If CLng(apintDispMode) = 1 Then
		'勤務区分差異
		apstrSql = apstrSql & " LEFT JOIN ( "
		apstrSql = apstrSql & "   SELECT 企業CD "
		apstrSql = apstrSql & "     FROM SVE_ｼﾌﾄ予定実績表 "
		apstrSql = apstrSql & "    WHERE SESSIONID = '" & apstrSessionID & "' "
		apstrSql = apstrSql & "      AND 作成日時 = '" & apstrSysDate & "' "
        apstrSql = apstrSql & "      AND ｻｰﾊﾞｰ名 = '" & agstrServerName & "'"

		'明細HTML表示時は、店舗コード/対象日を条件に含める
		If (apintAddJyoken = "1") Then
	'		apstrSql = apstrSql & "   AND CONVERT(NUMERIC,RIGHT('00000000' + CONVERT(VARCHAR,企業CD), 8) + RIGHT('0000' + CONVERT(VARCHAR,店舗CD), 4)) = " & apstrSelectTenpoCd
			apstrSql = apstrSql & "      AND 表示用社員CD = '" & apstrTaisyoEmployee & "' "
		End If
		apstrSql = apstrSql & "      AND ｼﾌﾄ勤務区分 <> 勤務区分 "
		apstrSql = apstrSql & " GROUP BY 企業CD "
		apstrSql = apstrSql & " ) 勤務区分差異 "
		apstrSql = apstrSql & " ON SVE_ｼﾌﾄ予定実績表.企業CD = 勤務区分差異.企業CD "

		'表示不可ﾌﾗｸﾞ
		apstrSql = apstrSql & " LEFT JOIN ( "
		apstrSql = apstrSql & "   SELECT 企業CD "
		apstrSql = apstrSql & "     FROM SVE_ｼﾌﾄ予定実績表 "
		apstrSql = apstrSql & "    WHERE SESSIONID = '" & apstrSessionID & "' "
		apstrSql = apstrSql & "      AND 作成日時 = '" & apstrSysDate & "' "
        apstrSql = apstrSql & "      AND ｻｰﾊﾞｰ名 = '" & agstrServerName & "'"

		'明細HTML表示時は、店舗コード/対象日を条件に含める
		If (apintAddJyoken = "1") Then
	'		apstrSql = apstrSql & "   AND CONVERT(NUMERIC,RIGHT('00000000' + CONVERT(VARCHAR,企業CD), 8) + RIGHT('0000' + CONVERT(VARCHAR,店舗CD), 4)) = " & apstrSelectTenpoCd
			apstrSql = apstrSql & "      AND 表示用社員CD = '" & apstrTaisyoEmployee & "' "
		End If
		apstrSql = apstrSql & "      AND ｼﾌﾄ表示不可ﾌﾗｸﾞ+ 実績表示不可ﾌﾗｸﾞ > 0 "
		apstrSql = apstrSql & " GROUP BY 企業CD "
		apstrSql = apstrSql & " ) 表示不可ﾌﾗｸﾞ "
		apstrSql = apstrSql & " ON SVE_ｼﾌﾄ予定実績表.企業CD = 表示不可ﾌﾗｸﾞ.企業CD "
	End If

	'店舗別勤怠設定
    apstrSQL = apstrSQL & " LEFT JOIN VM_店舗別勤怠設定 ON "
	apstrSQL = apstrSQL & "      SVE_ｼﾌﾄ予定実績表.企業CD = VM_店舗別勤怠設定.企業CD  "
	apstrSQL = apstrSQL & " AND  SVE_ｼﾌﾄ予定実績表.店舗CD = VM_店舗別勤怠設定.店舗CD  "
	'店舗部署設定
	apstrSQL = apstrSQL & " LEFT JOIN M_店舗部署設定 ON "
	apstrSQL = apstrSQL & "      SVE_ｼﾌﾄ予定実績表.企業CD = M_店舗部署設定.企業CD  "
	apstrSQL = apstrSQL & " AND  SVE_ｼﾌﾄ予定実績表.店舗CD = M_店舗部署設定.店舗CD  "
	apstrSQL = apstrSQL & " AND  SVE_ｼﾌﾄ予定実績表.部署CD = M_店舗部署設定.部署CD  "

	apstrSql = apstrSql & " WHERE SVE_ｼﾌﾄ予定実績表.SESSIONID = '" & apstrSessionID & "' "
	apstrSql = apstrSql & "   AND SVE_ｼﾌﾄ予定実績表.作成日時 = '" & apstrSysDate & "' "
    apstrSql = apstrSql & "   AND SVE_ｼﾌﾄ予定実績表.ｻｰﾊﾞｰ名 = '" & agstrServerName & "'"


	'------------------------------------------------------
	'明細HTML表示時は、店舗コード/対象日を条件に含める
	'------------------------------------------------------
	If (apintAddJyoken = "1") Then
'		apstrSql = apstrSql & "   AND CONVERT(NUMERIC,RIGHT('00000000' + CONVERT(VARCHAR,SVE_ｼﾌﾄ予定実績表.企業CD), 8) + RIGHT('0000' + CONVERT(VARCHAR,SVE_ｼﾌﾄ予定実績表.店舗CD), 4)) = " & apstrSelectTenpoCd
		apstrSql = apstrSql & "      AND 表示用社員CD = '" & apstrTaisyoEmployee & "' "
	End If

	'** ORDER BY **
	'応援元店舗区分が「表示」の場合
'	If apstrReqOoEndisp = "0" Then
		apstrSql = apstrSql & " ORDER BY 改ページキー,SVE_ｼﾌﾄ予定実績表.表示用社員CD " 
		apstrSql = apstrSql & "        , SVE_ｼﾌﾄ予定実績表.年月日 "
		apstrSql = apstrSql & "        , 並び順企業CD "
		apstrSql = apstrSql & "        , 並び順店舗CD "
        apstrSQL = apstrSQL & "        , CASE WHEN VM_店舗別勤怠設定.部署管理単位 = 1 THEN M_店舗部署設定.部署表示順"
        apstrSQL = apstrSQL & "          ELSE 0 END"
		apstrSql = apstrSql & "        , 並び順部署CD "
		apstrSql = apstrSql & "        , SVE_ｼﾌﾄ予定実績表.店舗CD "
		apstrSql = apstrSql & "        , SVE_ｼﾌﾄ予定実績表.部署CD "
'	Else
' 		apstrSql = apstrSql & " ORDER BY 並び順企業CD ASC "
'		apstrSql = apstrSql & "        , SVE_ｼﾌﾄ予定実績表.年月日 "
'		apstrSql = apstrSql & "        , SVE_ｼﾌﾄ予定実績表.店舗CD "
'		apstrSql = apstrSql & "        , SVE_ｼﾌﾄ予定実績表.部署CD "
'	End If
	'apstrSql = apstrSql & "        , SVE_ｼﾌﾄ予定実績表.社員区分 "
	'apstrSql = apstrSql & "        , SVE_ｼﾌﾄ予定実績表.表示用社員CD "
	Call csOutputSqlLogDebug("afCreateSQL_jugyoin(crw.asp)", apstrSql, apblnConst_DebugMode)
	
	If apintDispMode = 1 Then
	'明細の場合ﾃﾞｰﾀを取得
		Select Case cfMkArraySearchData(apstrSql, xCnt, apstrMeisaiData, False)
		Case SQL_DATA_NONE
		'データ無し処理
			Call asEditError(SQL_DATA_NONE)
			Exit Function
		Case SQL_NG
		'Dbエラー時処理
			Call asEditError(SQL_NG)
			Call csOutputLogTxt(Err.Number, "afCreateSQL_jugyoin(crw.asp):" & Err.Description & "【SQL】" & apstrSql, "Error", apstrPgID)
			Exit Function
		End Select
	Else
		'帳票データの存在チェック
		xResult = csIsReportDataExist(apstrSql, False)
		Select Case xResult
			Case SQL_NG
				'SQLエラー
				Call asEditError(SQL_NG)
				Call csOutputLogTxt(Err.Number, "afCreateSQL_jugyoin(crw.asp):" & Err.Description & "【SQL】" & apstrSql, "Error", apstrPgID)
				Exit Function
			Case SQL_DATA_NONE
				'データ無し
				Call asEditError(SQL_DATA_NONE)
				Exit Function
		End Select
	End If

	afCreateSQL_jugyoin = True


End Function


Function afGetEmployeeData()
'************************************************************************
'*  関数名      : Function afGetEmployeeData()
'*  機能概要    : 明細の従業員セレクトボックス内容を取得する
'*  引数        : 無し
'*  戻り値      : True:成功 / False:失敗
'*  備考        : 
'*  更新履歴　  : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*              : Rev 21.8.9  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by tamura
'************************************************************************
Dim xSql
Dim xCnt
Dim xResult

	afGetEmployeeData = False

	'SQL作成
	xSql = "SELECT "
	xSql = xSql & "   表示用社員CD"
	xSql = xSql & "  ,社員名称"
	xSql = xSql & " FROM SVE_ｼﾌﾄ予定実績表 "
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
    xSql = xSql & "   AND ｻｰﾊﾞｰ名 = '" & agstrServerName & "'"
	xSql = xSql & " GROUP BY "
	xSql = xSql & "   表示用社員CD"
	xSql = xSql & "  ,社員名称"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "    表示用社員CD"
	Call csOutputSqlLogDebug("afGetEmployeeData(crw.asp)", xSql, apblnConst_DebugMode)
	
	'SQL実行
	xResult = cfMkArraySearchData(xSql,xCnt,apstrSelEmployeeData,False)
	Select Case xResult
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetEmployeeData(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			asEditError(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
			asEditError(SQL_DATA_NONE)
			Exit Function
	End Select

	aplngEmployeeCnt = xCnt -1
	
	If Cstr(apstrTaisyoEmployee) = "" Then
		'初回起動時の場合、検索対象の社員CDを設定
		apstrTaisyoEmployee = apstrSelEmployeeData(0,0)
	End If

	afGetEmployeeData = True

End Function

Sub asMakeKensakuInfoHTML_jugyoin()
'************************************************************************
'*  関数名　　: Sub asMakeKensakuInfoHTML_jugyoin() 
'*  機能概要　: 明細HTML作成(検索条件表示部)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*  　　　　　: Rev 15.1.16 勤怠シフト改修５次 by 内田
'*            : Rev15.9.1 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************	
Dim xSort
Dim xSelectIdx
Dim xVal
Dim xDispPDFTbl		'PDF出力ﾎﾞﾀﾝﾃｰﾌﾞﾙ表示切替
Dim xDispPDFAll		'PDF(全ﾃﾞｰﾀ出力)ﾎﾞﾀﾝ表示切替
Dim xDispPDFSel		'PDF(選択ﾃﾞｰﾀ出力)ﾎﾞﾀﾝ表示切替
Dim xDispPDF		'PDF(ﾃﾞｰﾀ出力)ﾎﾞﾀﾝ表示切替
Dim xDispReturn		'戻るﾎﾞﾀﾝ表示切替
Dim xDataCount		'ﾃﾞｰﾀ件数

Dim apblnBackBtn
Dim apblnNextBtn
Dim apblnBtnTable
Dim xIdx
Dim xstrMeisaiDate
Dim xTenpoIndex

Dim xFromDate
Dim xToDate
Dim xDateIndex
Dim xForDays
Dim xTargetKikanKubun

Dim xstrShimeDay     '締日
Dim xintGatsudoFlg   '月度Flg
Dim xGetsudoYM       '月度

	
	'次へ/前へボタン表示制御
	'初期化
	apblnBackBtn = "hidden"
	apblnNextBtn = "hidden"
	apblnBtnTable = "display:none;"	

	'従業員セレクトボックスの現在選択されているデータ位置を取得
	For xIdx = 0 To aplngEmployeeCnt
		xVal = apstrSelEmployeeData(0,xIdx)
		If Cstr(xVal) = Cstr(apstrTaisyoEmployee) Then 
			xSelectIdx = xIdx
		End If
	Next
	
	'現在の選択位置が0よりも大きい場合は、「前へ」を表示
	If 0 < xSelectIdx Then
		apblnBackBtn = "visible"
	End If 

	'現在の選択位置が総選択肢件数よりも小さい場合は、「次へ」を表示
	If xSelectIdx < aplngEmployeeCnt Then
		apblnNextBtn = "visible"
	End If

	'いずれかのボタンが表示されている場合はボタン領域を表示
	If apblnBackBtn = "visible" Or apblnNextBtn = "visible" Then
		apblnBtnTable = "display:block;"
	End If
	
	'PDF出力ﾎﾞﾀﾝ表示制御
	xDispPDFTbl = "display:none;"
	xDispPDFAll = "display:none;"
	xDispPDFSel = "display:none;"
	xDispPDF = "display:none;"
	xDispReturn = "display:none;"

	xDataCount = aplngEmployeeCnt

	'複数ﾃﾞｰﾀ存在する場合
	If xDataCount > 0 Then
		xDispPDFAll = "display:block;"
		xDispPDFSel = "display:block;"
	Else
		'対象が1件の場合、「データ出力」ﾎﾞﾀﾝを表示
		xDispPDF = "display:block;"
	End If
	
	If xDispPDFAll = "display:block;" Or xDispPDFSel = "display:block;" Or xDispPDF = "display:block;" Then
		xDispPDFTbl = "display:block;"
	End If
	
	If apintReturnbtnFlg = "1" Then
		xDispReturn = "display:block;"
	End If
	
	If apintKensakuFlg <> "1" Then
		If apintKbn <> 1 Then
'			xTenpoIndex = Right("00000000" & apstrMeisaiData(P_CON_COL_KIGYO_CD, 0), 8) & Right("0000" & apstrMeisaiData(P_CON_COL_SYOZOKU_TENPO_CD, 0), 4)
			xTenpoIndex = Right("0000" & apstrMeisaiData(P_CON_COL_SYOZOKU_TENPO_CD, 0), 4)
			Call afHyouji_Tenpo(xTenpoIndex)
		Else
			xTenpoIndex = Right("0000" & apstrMeisaiData(P_CON_COL_SYOZOKU_TENPO_CD, 0), 4)
			Call afHyouji_Tenpo(xTenpoIndex)
		End If
	Else
		xTenpoIndex = apstrReqSelTenpoCd
	End If
	
%>
<!-- ページ遷移用hidden -->
  <input type="hidden" name="hidSelPos" value="<%=xSelectIdx%>">
  
  
<div id="divMeisai_jouken" style="width:750px;">
<br>
<!-- 前へ / 次へ ボタン -->	
	<table style="<%=apblnBtnTable%>">
		<tr>
			<td>
				<img src="<%=G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_butTon img_left" id="btnPrevData" alt="前のデータ"
				     onclick="asjBtnMovePage('0');" style="visibility:<%=apblnBackBtn%>" />
			</td>  
			<td>
				<img src="<%=G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_butTon img_right" id="btnNextData" alt="次のデータ"
				     onclick="asjBtnMovePage('1');" style="visibility:<%=apblnNextBtn%>" />
			</td>
		</tr>
	</table>

<!-- 検索条件表示部 -->
	<div class="divKensakuFrame" >
	<table class="tbl_link">

<%
	xstrMeisaiDate = apstrMeisaiData(P_CON_CO_TAISYO_KIKAN, 0)
	If apintReqJoken = "0" Then
	'【月度指定】
	
	    If apintWkCreate <> 1 Then
	        If apintKensakuFlg = "1" Then
	        '【検索実行ボタン等押下時】【店舗ログイン時】
		        '対象店舗の取得
		        If Not(afChkTenpo) Then
			        Exit Sub
		        End If
	        Else
		        If apintFcKbn = 0 Then
			        apstrTempTenpoCd = "'" & Right(apstrReqSelTenpoCd,4) & "'"
		        Else
			        apstrTempTenpoCd ="'" & apstrReqSelTenpoCd & "'"
		        End If
	        End If
	        
	        Dim xFcTenpoFlg				'FCオーナー店舗チェック

		    xFcTenpoFlg = apstrTempTenpoCd
		    If apintFcKbn <> 0 Then
			    xFcTenpoFlg = MID(apstrTempTenpoCd,10,4)
			    apstrKigyoCD_Gatudo = MID(apstrTempTenpoCd,2,8)
		    Else
			    apstrKigyoCD_Gatudo = CLng(Trim(CStr(Session("wk_ComCD"))))
		    End If
    		
		    If Not afGetFCExistKintaiKihon(xFcTenpoFlg, apstrKigyoCD_Gatudo) Then
			    Exit Sub
		    Else
			    If Clng(xFcTenpoFlg) = 0 Then
				    apstrKigyoCD_Gatudo = apstrKigyoCD_Gatudo
			    Else
				    apstrKigyoCD_Gatudo = Clng(xFcTenpoFlg)
			    End If
		    End If
    	
	    End If
    	
	    xTargetKikanKubun = 1
		If apstrMeisaiData(P_CON_COL_JYUGYOINKBN, 0) = "社員" Then
			'[社員]締日・月度フラグ・月度・月度開始日・月度終了日の取得
			If Not(afGetGatsudoDay(apstrKigyoCD_Gatudo, apstrReqGetudoDate, 0, xstrShimeDay, xintGatsudoFlg, xGetsudoYM, xFromDate, xToDate)) Then
			'	apintErrorCd = SQL_NG
				Exit Sub	
			End If
		Else
			'[パート]締日・月度フラグ・月度・月度開始日・月度終了日の取得
			If Not(afGetGatsudoDay(apstrKigyoCD_Gatudo, apstrReqGetudoDate, 1, xstrShimeDay, xintGatsudoFlg, xGetsudoYM, xFromDate, xToDate)) Then
			'	apintErrorCd = SQL_NG
				Exit Sub	
			End If
		End If
	Else
	'【期間指定】
	    xTargetKikanKubun = 4
		xFromDate = apstrReqFromDate
		xToDate = apstrReqToDate
	End If
	'対象期間(日数)を算出
	xForDays = DateDiff("d", xFromDate, xToDate) + 1

	xDateIndex = Ubound(apstrMeisaiData,2)
//	xFromDate = Left(apstrMeisaiData(P_CON_COL_YEAR_MONTH_DAY,0),4) & "/" & Mid(apstrMeisaiData(P_CON_COL_YEAR_MONTH_DAY,0),5,2) & "/" & Right(apstrMeisaiData(P_CON_COL_YEAR_MONTH_DAY,0),2)
//	xToDate   = Left(apstrMeisaiData(P_CON_COL_YEAR_MONTH_DAY,xDateIndex),4) & "/" & Mid(apstrMeisaiData(P_CON_COL_YEAR_MONTH_DAY,xDateIndex),5,2) & "/" & Right(apstrMeisaiData(P_CON_COL_YEAR_MONTH_DAY,xDateIndex),2)
%>
		<input type="hidden" id="selDate_meisai"   name="selDateMeisai"   value="<%=xFromDate%>">
		<input type="hidden" id="selDate_meisaiTo" name="selDateMeisaiTo" value="<%=xToDate%>">
		<input type="hidden" id="selDate_meisaiFor"   name="selDate_meisaiFor"   value="<%=xForDays%>">
		<input type="hidden" id="hidGetdo_meisai" name="hidGetdo_meisai"   value="<%=apstrReqGetudoDate%>">
			<tr>
				<td width="60px">対象期間</td>
				<td width="650px">：&nbsp;&nbsp;<%=xstrMeisaiDate%></td>
			</tr>
<%  'FCｼﾞｰ・ｻﾞｰ時、企業名を表示する
		If (CLng(apintFcKbn) = 1 or CLng(apintFcKbn) = 2) Then 
%>
			<tr>
			    <%  If CLng(apintFcKbn) = 1 Then %>
					<td>企業名(R)</td>
			    <%  Else %>
					<td>企業名(E)</td>
			    <%  End If %>
			    <td colspan="3">：&nbsp;&nbsp;<%=apstrDispKigyoNm%></td>
			</tr>
	<%  End If %>
			<tr>
				<td>従業員</td>
			    <td colspan="3">：&nbsp;
					<select id="selEmployee_meisai" name="selEnployeeMeisai" class="sel_MeisaiDate" onchange="asjSelMeisaiEmployeeChange(this.value)">
					<%	For xIdx = 0 To aplngEmployeeCnt
							xVal = apstrSelEmployeeData(0,xIdx)
							'If Cstr(xVal) = Cstr(apstrSelectTaisyobi) Then
							 If Cstr(xVal) = Cstr(apstrTaisyoEmployee) Then  %>
								<option value="<%=xVal%>" selected>
								  <%=apstrSelEmployeeData(1, xIdx)%></option>
			         <%     Else %>
						        <option value="<%=xVal%>">
						          <%=apstrSelEmployeeData(1, xIdx)%></option>
			          <%    End If %>
			       <%   Next %>
					</select>
			    </td>
			</tr>
		</table>
		<input type="hidden" id="selTenpo_meisai" name="selTenpoMeisai" value='<% = Right("00000000" & apstrMeisaiData(P_CON_COL_KIGYO_CD, 0), 8) & Right("0000" & apstrMeisaiData(P_CON_COL_SYOZOKU_TENPO_CD, 0), 4)%>'>
		<input type="hidden" id="selTenpo_meisaiIdx" name="selTenpoMeisaiIdx" value='<% = xTenpoIndex%>'>
	</div>
	
	<!-- PDF出力ﾎﾞﾀﾝ表示 -->
	<br>
	<table width="100%">
	  <tr><td>
		<table style="<%=xDispPDFTbl%>">
			<tr>
				<!-- 全データ出力 -->
				<td style="<%=xDispPDFAll%>">
					<img src="<%=G_CON_IMG_BTN_ALLDATA_PDF%>" class="img_butTon" id="btnOutPDFAll" alt="全データ出力"
					onclick="asjOutPDFAllOnClick();" />&nbsp;&nbsp;&nbsp;
				</td>
				<!-- 選択データ出力 -->
				<td style="<%=xDispPDFSel%>">
					<img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_butTon" id="btnOutPDF" alt="選択データ出力"
					onclick="asjOutPDFOnClick_jugyoin();" />
				</td>
				<!-- データ出力 -->
				<td style="<%=xDispPDF%>">
					<img src="<%=G_CON_IMG_BTN_DATA_PDF%>" class="img_butTon" id="btnOutPDFTenpo" alt="データ出力"
					onclick="asjOutPDFOnClick_jugyoin();" />
				</td>
			</tr>
		</table>
	  </td><td  class="cell_right">
		<table style="<%=xDispReturn%>">
			<tr>
				<!-- 戻る -->
				<td>
					<img src="<%=G_CON_IMG_BTN_SUB_RETURN%>" class="img_butTon" id="btnReturn" alt="戻る"
						 onclick="asClickNameLink(2,0,1,0,0,0)">
				</td>
			</tr>
		</table>
	  </td></tr>
	</table>

	<!-- 引継用隠し項目 -->
	<input type="hidden" name="hidWkCreateDate" value="<%=apstrSysDate%>">
	<input type="hidden" name="hidselTenpo" value="<%=apstrReqSelTenpoCd%>">
	
	<input type="hidden" name="hidselMeisaiTenpo" value="<%=apstrSelectTenpoCd%>">
	<input type="hidden" name="hidselMeisaiDate" value="<%=apstrSelectTaisyobi%>">
	<input type="hidden" name="hidselMeisaiEmployee" value="<%=apstrTaisyoEmployee%>">

	<input type="hidden" name="hidJoken" value="<%=apintReqJoken%>">
	
	<input type="hidden" name="hidOoenDisp" value="<%=apstrReqOoEndisp%>">
    <input type="hidden" name="hidReqEmployee" value="<%=apstrReqEmployee%>">
    <input type="hidden" name="hidReqSelBusyoCd" value="<%=apstrReqSelBusyoCd%>">
    <input type="hidden" name="hidSelKigyoCD" value="<%=apstrMeisaiData(P_CON_COL_KIGYO_CD, 0)%>">
	
    <input type="hidden" name="hidTargetKikanKubun" value="<%=xTargetKikanKubun%>">

<%
    '★画面遷移時戻ってくるためにPageMoveUtilにデータを設定する
    Call apPageMoveUtil.SetItem("strKiten", Request("kitenbi"))
    Call apPageMoveUtil.SetItem("strReqSelKigyoCd", apstrReqSelKigyoCd)
    Call apPageMoveUtil.SetItem("strReqSelTenpoCd", apYjtTenpoList)
    Call apPageMoveUtil.SetItem("strReqSelBusyoCd", apstrReqSelBusyoCd)
    Call apPageMoveUtil.SetItem("strSelectTenpoCd", apstrSelectTenpoCd)
    Call apPageMoveUtil.SetItem("strSelectTaisyobi", apstrSelectTaisyobi)
    Call apPageMoveUtil.SetItem("strTaisyoEmployee", apstrTaisyoEmployee)
    Call apPageMoveUtil.SetItem("strReqFromDate", apstrKensakuFromDate)
    Call apPageMoveUtil.SetItem("strReqToDate", apstrKensakuToDate)
    Call apPageMoveUtil.SetItem("strReqGetudoDate", apstrReqGetudoDate)
    Call apPageMoveUtil.SetItem("strReqEmployee", apstrReqEmployee)
    Call apPageMoveUtil.SetItem("strReqOoEndisp", apstrReqOoEndisp)
    Call apPageMoveUtil.SetItem("strReqBudRet", apstrReqBudRet)
    Call apPageMoveUtil.SetItem("intReqHyojiJoken", apintReqHyojiJoken)
    Call apPageMoveUtil.SetItem("lngReqEmployeeCD", aplngReqEmployeeCD)
%>
	<input type="hidden" name="hidWkBackInfo"   value="<% cwStr(apPageMoveUtil.GetStringPageInfo()) %>">

<%
End sub

Sub asMakeMeisaiHTML_jugyoin()
'************************************************************************
'*  関数名　　: Sub asMakeMeisaiHTML_jugyoin() 
'*  機能概要　: 明細HTML作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*            : Rev15.9.1 自動チェックツールの判定箇所を修正 by 力久
'*            : Rev15.9.7 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'************************************************************************
Dim xIdx
Dim xIdx_1
Dim xIdx_2
Dim xIdx_3
Dim xCalcDate					'表示時間計算用日付(固定値+M_ｼﾌﾄ基本の開始時間)
Dim xCalcTime					'画面表示計算用
Dim xDispTime					'表示時間(M_ｼﾌﾄ基本より取得)
Dim xLine()						'ラインの配列
Dim xLineCount					'ラインの配列数
Dim xBusyoName					'部署名称表示用(ﾏｯﾁﾝｸﾞ)
Dim xBusyoDisp					'部署名称表示用(画面表示)

Dim xKinmuKbn_ShIft				'ｼﾌﾄ勤務区分
Dim xKinmuKbn_Jisseki			'勤務区分
Dim xKinmuKbn					'勤務区分

Dim xKinmuDispFlg				'勤務区分差異説明表示ﾌﾗｸﾞ(0:説明なし、1:説明あり)
Dim xErrLabelDispFlg			'10件以上ｴﾗｰﾗﾍﾞﾙ説明表示ﾌﾗｸﾞ(0:説明なし、1:説明あり)
Dim xErrDisp					'ｴﾗｰ表示用(「※」「勤」)
Dim xErrDispFlg					'ｴﾗｰ表示判定用ﾌﾗｸﾞ
Dim xErrDispFooter				'ｴﾗｰ文言表示内容(フッター)
Dim xErrLabelDispFlg_Shift		'ｼﾌﾄｴﾗｰ
Dim xErrLabelDispFlg_Jisseki	'実績ｴﾗｰ
Dim xOuenDispFlg				'応援ﾃﾞｰﾀ表示判定用ﾌﾗｸﾞ
Dim xOuenDispMsg				'応援ﾃﾞｰﾀ表示文言表示内容(フッター)
Dim xYosokuChuiMsg              '着地注意書き表示/非表示判断

Dim xSyozokuTenpoBusyo			'所属店舗部署
Dim xTenpoBusyo					'店舗部署
Dim xOuen_Hikaku				'応援店舗比較用
Dim xTenpoIndex					'店舗Index

'---------------------------------
' 合計計算用
Dim xShIftGokei(23)				'ｼﾌﾄ合計計算用
Dim xJissekiGokei(23)			'実績合計計算用
'---------------------------------

Dim xTableWidth
Dim xColWidth

Dim xWeekdayColor    '曜日カラー
Dim xChakuchiColor   '着地予測カラー
Dim xKairiTime       '乖離時間表示内容
Dim xSumShihutoTime  'ｼﾌﾄ時間
Dim xSumJitudoTime   '実働時間
Dim xSumKairiTime    '乖離時間
Dim xChakuchiYosoku  '着地予測

	xSumShihutoTime = 0 'ｼﾌﾄ時間
	xSumJitudoTime  = 0 '実働時間
	xSumKairiTime   = 0 '乖離時間
	xChakuchiYosoku = 0 '着地予測
%>

<%
If cfEqDeviceType(G_CON_DEVICE_PC) Then
	xTableWidth = "1200"
Else
	xTableWidth = "1800"
End If
%>

<Form name="frmMeisai">
<!-- 検索条件部作成 -->
	<% Call asMakeKensakuInfoHTML_jugyoin %>
	<input type="hidden" id="hidstrSyainNm" value="<%= apstrSyainNm %>">
<%
xKinmuDispFlg = apstrMeisaiData(P_CON_COL_KINMU_SAI_KEI, 0)
xErrLabelDispFlg = apstrMeisaiData(P_CON_COL_ERROR_KEI, 0)
xErrDispFlg = afChkErrDisp()
xOuenDispFlg = False
%>
<!-- 明細部 -->

	<div id="divMeisaiTable">
	
	<table width="<%=xTableWidth%>px">
	<tr><td>
		<table align="right">

		<tr>
			<%If apWeekShihutoInputSeniFlg Then%>
				<td width="150px" class="cell_left" rowspan="2" nowrap><a href="#" id="idLinkWeekShift" onclick="asClickWeekShiftLink()">期間シフト入力へ遷移</a></td>
			<%End If%>
			<%If apShihutoInputSeniFlg Then%>
				<td width="120px" class="cell_left" rowspan="2" nowrap><a href="#" id="idLinkShift"     onclick="asClickShiftLink()">シフト入力へ遷移</a></td>
			<%End If%>
			<td width="40px" class="cell_right" bgcolor="#00ffff" nowrap>&nbsp;</td>
			<td width="30px" class="cell_right" nowrap>&nbsp;…&nbsp;</td>
			<td width="60px" class="cell_right" nowrap>ｼﾌﾄ時間</td>
		</tr>
		<tr>
			<td class="cell_right" bgcolor="#0000ff" nowrap>&nbsp;</td>
			<td class="cell_right" nowrap>&nbsp;…&nbsp;</td>
			<td class="cell_right" nowrap>実績時間</td>
		</tr>
		</table>
	</td><td style="width:20px;">&nbsp;</td>
	</tr>
	</table>

	<table width="<%=xTableWidth%>px">
	  <tr>
<%
		'勤務区分、ｴﾗｰﾗﾍﾞﾙを表示する場合
		If CLng(xKinmuDispFlg) + CLng(xErrLabelDispFlg) >= 1 Then

		    Select Case CLng(xErrDispFlg)
		    Case 1
			    '勤務区分またはｴﾗｰﾗﾍﾞﾙのみ
%>
                <td width="20px" nowrap>&nbsp;</td>
<%
		    Case 2
			    '勤務区分、ｴﾗｰﾗﾍﾞﾙ
%>
			    <td width="35px" nowrap>&nbsp;</td>
<%
		    End Select

		End If
%>
		<td width="50px" class="cell_header cell_center" nowrap>月日</td>
		<td width="40px" class="cell_header cell_center" nowrap>曜日</td>
<%		For xIdx = 0 To P_CON_TIME_COUNT
			'時間計算用文字列
			xCalcDate = "2000/01/01 " & apstrTenpoStartTime & ":00"
			xDispTime = Hour(DateAdd("h", xIdx, xCalcDate))
%>
			<td width="30px" class="cell_header cell_center"><%=xDispTime%></td>
<%		Next
%>
		<td width="60px" class="cell_header cell_center" nowrap>ｼﾌﾄ時間</td>
		<td width="70px" class="cell_header cell_center" nowrap>実働時間</td>
		<%If apintReqKairiTime = 1 Then%>
			<td width="70px" class="cell_header cell_center" nowrap><span class="btnLink" onclick="asjOpenKairiTime();">乖離時間</span></td><%End If%>
		<%If apintReqChakuchi = 1 Then%>
			<td width="70px" class="cell_header cell_center" nowrap><span class="btnLink" onclick="asjOpenChakuchiYosoku();">着地予測</span></td><%End If%>
		<td width="90px" class="cell_header cell_center" nowrap>勤務区分</td>
		<td width="20px" nowrap>&nbsp;</td>
	  </tr>

<%
	  For xIdx = 0 To Ubound(apstrMeisaiData, 2)

			'10件以上ｴﾗｰﾗﾍﾞﾙ
			xErrDisp = ""
			If CLng(cfNullToZero(apstrMeisaiData(P_CON_COL_SHIFT_FUKA, xIdx))) > 0 Or _
			   CLng(cfNullToZero(apstrMeisaiData(P_CON_COL_JISSEKI_FUKA, xIdx))) > 0 Then
			   xErrDisp = "※"
			End If

			'ｼﾌﾄ10件以上
			If CLng(cfNullToZero(apstrMeisaiData(P_CON_COL_SHIFT_FUKA, xIdx))) > 0 Then
			   xErrLabelDispFlg_Shift = true
			End If
			'実績10件以上
			If CLng(cfNullToZero(apstrMeisaiData(P_CON_COL_JISSEKI_FUKA, xIdx))) > 0 Then
			   xErrLabelDispFlg_Jisseki = true
			End If

			'勤務区分取得
			xKinmuKbn_ShIft = cfNullToDefault(apstrMeisaiData(P_CON_COL_SHIFT_NM, xIdx),"")
			xKinmuKbn_Jisseki = cfNullToDefault(apstrMeisaiData(P_CON_COL_JISSEKI_NM, xIdx),"")

			'勤務区分(ｼﾌﾄ) = 勤務区分(実績)
			If xKinmuKbn_ShIft = xKinmuKbn_Jisseki Then
				xKinmuKbn = xKinmuKbn_ShIft
			Else
				If xKinmuKbn_ShIft <> "" And _
				   xKinmuKbn_Jisseki <> "" Then
				   xErrDisp = xErrDisp & "勤"
				   xKinmuKbn = xKinmuKbn_ShIft & "/" & xKinmuKbn_Jisseki
				Else 
					If xKinmuKbn_ShIft = "" Then
						xKinmuKbn = xKinmuKbn_Jisseki
					Else
						xKinmuKbn = xKinmuKbn_ShIft
					End If
				End If
			End If
			
			'曜日カラー取得
			If apstrMeisaiData(P_CON_COL_HOLIDAY,xIdx) = "1" Then
				xWeekdayColor = "red"
			ElseIf apstrMeisaiData(P_CON_COL_WEEK_NAME,xIdx) = "土" Then
				xWeekdayColor = "blue"
			ElseIf apstrMeisaiData(P_CON_COL_WEEK_NAME,xIdx) = "日" Then
				xWeekdayColor = "red"
			Else
				xWeekdayColor = "black"
			End If
			
			'着地予測カラー取得
			If apstrMeisaiData(P_CON_COL_CHAKUCHI_FLG,xIdx) = "1" Then
				xChakuchiColor = "red"
			Else
				xChakuchiColor = "black"
			End If
			
			'乖離時間表示内容
			If apstrMeisaiData(P_CON_COL_KAIRI_TIME, xIdx) = 0 Then
				xKairiTime     = ""
			Else
				xKairiTime     = cfRoundFormatNumber(apstrMeisaiData(P_CON_COL_KAIRI_TIME, xIdx), 2)
			End If
%>
	  <tr>
<%
		'勤務区分、ｴﾗｰﾗﾍﾞﾙを表示する場合
		If CLng(xKinmuDispFlg) + CLng(xErrLabelDispFlg) >= 1 Then
%>
			<!-- 「※」「勤」 -->
			<td align="right"><span style="color:red;"><%=xErrDisp%></span></td>
<%
		End If
%>
			<!-- 月日 -->
			<td class="cell_center <%=afColorDispClass(xIdx)%>">
				<%If apintFcKbn = 0 Then%>
					<a href="#" onclick='asClickNameLink(1,1,1,0,<%=apstrMeisaiData(P_CON_COL_YEAR_MONTH_DAY, xIdx)%>,"<% = Right("0000" & apstrMeisaiData(P_CON_COL_SYOZOKU_TENPO_CD, xIdx), 4)%>")'>
				<%Else%>
					<a href="#" onclick='asClickNameLink(1,1,1,0,<%=apstrMeisaiData(P_CON_COL_YEAR_MONTH_DAY, xIdx)%>,"<% = Right("00000000" & apstrMeisaiData(P_CON_COL_KIGYO_CD, xIdx), 8) & Right("0000" & apstrMeisaiData(P_CON_COL_SYOZOKU_TENPO_CD, xIdx), 4)%>")'>
				<%End If%>
					<%=MID(apstrMeisaiData(P_CON_COL_YEAR_MONTH_DAY, xIdx),5,2) + "/" + RIGHT(apstrMeisaiData(P_CON_COL_YEAR_MONTH_DAY, xIdx),2)%>
				</a>
			</td>
			<!-- 曜日 -->
			<td class="cell_center <%=afColorDispClass(xIdx)%>" style="color:<% = xWeekdayColor%>;"><%=apstrMeisaiData(P_CON_COL_WEEK_NAME,xIdx)%></td>
<%
			For xIdx_1 = 0 To P_CON_TIME_COUNT
				'時間計算用文字列
				xCalcDate = "2000/01/01 " & Right(Cstr("00" & xIdx_1), 2) & ":00"
				xCalcTime = Right("00" & Cstr(Hour(xCalcDate)) , 2) & "00"
%>
			<td class="cell_field <%=afColorDispClass(xIdx)%>" style="padding:0px;">
			  <table height="100%" width="100%">
<%
			'-----------------------------------
			'           ライン作成
			'       0：シフト、1：実績
			'-----------------------------------
			For xIdx_2 = 0 To 1
%>
				<tr>
				  <td height="50%" style="padding:0px;">
<%					
				
					'ライン作成
					Call asGetLine(xIdx_2 _
							       ,xCalcTime _
								   ,xIdx _
								   ,xLineCount  _
								   ,xLine)
						
					If xLineCount > 0 Then
%>
					<table height="100%" width="100%">
					<tr>
<%
						For xIdx_3 = 0 To xLineCount -1
%>
							<td class="<%=xLine(1, xIdx_3)%>" width="<%=xLine(0, xIdx_3)%>%"></td>
<%
							If xIdx_2 = 0 Then
								'色をつけるパターンのとき
								If xLine(1, xIdx_3) = "cell_field_shift" Then
									xShIftGokei(xIdx_1) = Ccur(xShIftGokei(xIdx_1)) + CCur(xLine(0, xIdx_3) / 100)
								End If
							Else
								If xLine(1, xIdx_3) = "cell_field_jitudo" Then
									xJissekiGokei(xIdx_1) = Ccur(xJissekiGokei(xIdx_1)) + CCur(xLine(0, xIdx_3) / 100)
								End If
							End If
						Next 
%>
					</tr>
					</table>
<%
					Else
%>
					<table height="100%" width="100%">
					<tr>
					  <td width="100%"></td>
					</tr>
					</table>
					
<%
					End If
%>
			      </td>
                </tr>
<%
			Next
%>
              </table>
	        </td>
<%
			Next
			xSumShihutoTime = xSumShihutoTime + apstrMeisaiData(P_CON_COL_SHIFT, xIdx)
			xSumJitudoTime  = xSumJitudoTime  + apstrMeisaiData(P_CON_COL_JISSEKI, xIdx)
			xSumKairiTime   = xSumKairiTime   + apstrMeisaiData(P_CON_COL_KAIRI_TIME, xIdx)
			xChakuchiYosoku = cfRoundFormatNumber(apstrMeisaiData(P_CON_COL_CHAKUCHI_TIME, xIdx), 2)
%>
			<!-- ｼﾌﾄ時間 -->
            <td class="cell_right <%=afColorDispClass(xIdx)%>">
                <% = afDecimalOrSexagesimal(apstrMeisaiData(P_CON_COL_SHIFT, xIdx), apstrMeisaiData(P_CON_CO_JIKAN_HYOJI, xIdx)) %>
            </td>
			<!-- 実績時間 -->
            <td class="cell_right <%=afColorDispClass(xIdx)%>">
                <% = afDecimalOrSexagesimal(apstrMeisaiData(P_CON_COL_JISSEKI, xIdx), apstrMeisaiData(P_CON_CO_JIKAN_HYOJI, xIdx)) %>
            </td>
			<%If apintReqKairiTime = 1 Then%>
			<!-- 乖離時間 -->
                <td class="cell_right <%=afColorDispClass(xIdx)%>">
                    <% = afDecimalOrSexagesimal(xKairiTime, apstrMeisaiData(P_CON_CO_JIKAN_HYOJI, xIdx)) %>
                </td>
			<%End If%>
			<%If apintReqChakuchi = 1 Then%>
			<!-- 着地予測 -->
			<td class="cell_right <%=afColorDispClass(xIdx)%>" style="color:<%=xChakuchiColor%>;">
                <%If Not(apintChuiMsgFlg) Then%>
                    <% = afDecimalOrSexagesimal(apstrMeisaiData(P_CON_COL_CHAKUCHI_TIME, xIdx), apstrMeisaiData(P_CON_CO_JIKAN_HYOJI, xIdx)) %>
                <%End If%>
			</td>
			<%End If%>
			<!-- 勤務区分-->
			<td class="cell_center <%=afColorDispClass(xIdx)%>"><%=xKinmuKbn%></td>
			<%
			Select Case CLng(apstrMeisaiData(P_CON_COL_OUENHYOJI_FLG, xIdx))
				Case 1
				'ｼﾌﾄに応援ﾃﾞｰﾀあり
					xOuenDispFlg = True
			%>
					<td align="right"><span style="font-weight:bold;color:red;">◎</span></td>
			<%
				Case 2
				'実働に応援ﾃﾞｰﾀあり
					xOuenDispFlg = True
			%>
					<td align="right"><span style="font-weight:bold;color:red;">◇</span></td>
			<%
				Case 3
				'ｼﾌﾄ・実働に応援ﾃﾞｰﾀあり
					xOuenDispFlg = True
			%>
					<td align="right"><span style="font-weight:bold;color:red;">☆</span></td>
			<%
				Case Else
				'応援ﾃﾞｰﾀなし
			%>
					<td align="right">&nbsp;</td>
			<%
			End Select
			%>
	  </tr>
<%
	  Next
%>
	   <tr>
<%
		'勤務区分、ｴﾗｰﾗﾍﾞﾙを表示する場合
		If CLng(xKinmuDispFlg) + CLng(xErrLabelDispFlg) >= 1 Then
%>
		<td nowrap>&nbsp;</td>
<%
		End If
%>
		<td class="cell_header cell_right" colspan="26">計</td>
    	<td class="cell_field_odd cell_right" nowrap><% = afDecimalOrSexagesimal(cfRoundFormatNumber(xSumShihutoTime, 2), apstrMeisaiData(P_CON_CO_JIKAN_HYOJI, 0)) %></td>
		<td class="cell_field_odd cell_right" nowrap><% = afDecimalOrSexagesimal(cfRoundFormatNumber(xSumJitudoTime, 2), apstrMeisaiData(P_CON_CO_JIKAN_HYOJI, 0)) %></td>
		<%If apintReqKairiTime = 1 Then%>
           <td class="cell_field_odd cell_right" nowrap><% = afDecimalOrSexagesimal(cfRoundFormatNumber(xSumKairiTime, 2), apstrMeisaiData(P_CON_CO_JIKAN_HYOJI, 0)) %></td>
        <%End If%>
		<%If apintReqChakuchi = 1 Then%>
			<td class="cell_field_odd cell_right"  style="color:<%=xChakuchiColor%>;" nowrap>
				<%If Not(apintChuiMsgFlg) Then%>
                    <% = afDecimalOrSexagesimal(xChakuchiYosoku, apstrMeisaiData(P_CON_CO_JIKAN_HYOJI, 0)) %>
                <%End If%>
			</td>
		<%End If%>
		<td class="cell_field_odd cell_right" nowrap>&nbsp;</td>
		<td nowrap>&nbsp;</td>
	  </tr>
	</table>
	
	
	<!-- エラー時の文言 -->
	<table width="<%=xTableWidth%>px">

      <tr>
<%
		'勤務区分、ｴﾗｰﾗﾍﾞﾙを表示する場合
		If CLng(xKinmuDispFlg) + CLng(xErrLabelDispFlg) >= 1 Then

		    Select Case CLng(xErrDispFlg)
		    Case 1
			    '勤務区分またはｴﾗｰﾗﾍﾞﾙのみ
%>
                <td width="8px" nowrap rowspan="3">&nbsp;</td>
<%
		    Case 2
			    '勤務区分、ｴﾗｰﾗﾍﾞﾙ
%>
			    <td width="15px" nowrap rowspan="3">&nbsp;</td>
<%
		    End Select

		End If

		'勤務区分差異ﾒｯｾｰｼﾞ
		xErrDispFooter = ""
		If xKinmuDispFlg = 1 Then
			xErrDispFooter = "勤：シフトの勤務区分と実績の勤務区分に差異があります。" & _
							 "&nbsp;" & "&nbsp;" & "&nbsp;" & "&nbsp;" & "&nbsp;" & "&nbsp;" & "&nbsp;"
		End If
			
		'10件以上ｴﾗｰﾗﾍﾞﾙ
		If xErrLabelDispFlg_Shift = true And _
		   xErrLabelDispFlg_Jisseki = true Then
		Else
			If xErrLabelDispFlg_Jisseki = true Then
				xErrDispFooter = xErrDispFooter & "※実績時間が10分割以上のデータは反映されません。"
			End If
		End If
%>
		
		<td width="600px" class="cell_left" nowrap><span style="color:red;"><%=xErrDispFooter%></span></td>
      </tr>
      <tr>
<%
		'応援ﾃﾞｰﾀ存在メッセージ
		xOuenDispMsg = ""
		If xOuenDispFlg Then
			xOuenDispMsg = "◎：シフト時間に応援時間が含まれています　◇：実績時間に応援時間が含まれています　☆：シフト時間・勤怠時間に応援時間が含まれています"
		End If 
%>
		<td class="cell_left" nowrap><span style="color:red;"><%=xOuenDispMsg%></span></td>
      </tr>
      <tr>
<%
		'着地予測表示ﾃﾞｰﾀ存在メッセージ
		xYosokuChuiMsg = ""
		If apintChuiMsgFlg Then
			xYosokuChuiMsg = "※検索条件の「予実検索」にて絞込み条件が入っているため、着地予測時間は表示することができません。"
		End If 
%>
		<td class="cell_left" nowrap><span style="color:red;"><%=xYosokuChuiMsg%></span></td>
      </tr>
	</table>
	</div>
</Form>

<%
End sub
%>
<%
Function afMakeWorkInsData_jugyoin()
'************************************************************************
'*  関数名      : Function afMakeWorkInsData_jugyoin()
'*  機能概要    : ﾜｰｸﾃｰﾌﾞﾙ登録用配列作成
'*  引数        : 無し
'*  戻り値      : True:正常,False:異常
'*  備考        : 
'*  更新履歴    : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*              : Rev15.9.1 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xIdx_Jyugyoin
Dim xIdx

Dim xKaisiTime				'勤怠開始時間(HHNN)(判断用)

Dim xSetFromTime			'出勤時間-開始時間 (HHNN)(配列セット用)
Dim xSetToTime				'退勤時間-開始時間 (HHNN)(配列セット用)
Dim xKFromTime1				'休憩1開始時間-開始時間 (HHNN)(配列セット用)
Dim xKToTime1				'休憩1終了時間-開始時間 (HHNN)(配列セット用)
Dim xKFromTime2				'休憩2開始時間-開始時間 (HHNN)(配列セット用)
Dim xKToTime2				'休憩2終了時間-開始時間 (HHNN)(配列セット用)
Dim xKFromTime3				'休憩3開始時間-開始時間 (HHNN)(配列セット用)
Dim xKToTime3				'休憩3終了時間-開始時間 (HHNN)(配列セット用)
Dim xCnt					'カウント同企業・店舗・社員が同じ場合カウントされる(同年月日、複数シフト有時用)
Dim xShIftJikanKei_Disp		'シフト時間計(表示用)
Dim xShIftJikanKei			'シフト時間計
Dim xTaisyoCnt
Dim xKarIfrom				'一時使用変数(From) apstrKintaifromTbl(xTaisyoCnt)を引数で渡し、関数の中でredimするとエラーとなるため
Dim xKariTo					'一時使用変数(To) apstrKintaiToTbl(xTaisyoCnt)を引数で渡し、関数の中でredimするとエラーとなるため

Dim xOenIndex
Dim xShiftDataSonyuSumIflg	'ﾚｽﾎﾟﾝｽのため一度trueとなった後ﾌﾞﾚｲｸするとexit Forする
Dim xOenDataSonyuSumIflg	'ﾚｽﾎﾟﾝｽのため一度trueとなった後ﾌﾞﾚｲｸするとexit Forする

Dim xTaisyoDate				'対象日(yyyy年mm月dd日(aaa)

'------- 出退勤差異あり　比較用----------
Dim xShiftSyukkin			'ｼﾌﾄ出勤時間
Dim xJissekiSyukkin			'実績出勤時間
Dim xShiftTaikin			'ｼﾌﾄ退勤時間
Dim xJissekiTaikin			'実績退勤時間

Dim xShiftComp				'ｼﾌﾄ比較用(出勤)
Dim xJissekiComp			'実績比較用(出勤)
Dim xShiftKbnComp			'ｼﾌﾄ区分(出勤/休暇)
Dim xJissekiKbnComp			'実績区分(出勤/休暇)

'------- 出退勤差異あり　比較用----------

Dim xSaiInsFlg				'差異対象登録フラグ

Dim xInsTaisyoFlg			'登録対象フラグ(True：登録/False：登録しない)
Dim xFirstKintaiIdx			'勤怠ﾃﾞｰﾀ最初のﾏｯﾁﾝｸﾞﾋｯﾄｲﾝﾃﾞｯｸｽ

Dim xTaishoKikan
Dim xKintaiKihonCnt			'勤怠基本データ数
Dim xKintaiKihonTbl()		'勤怠基本データ(8:日付切替時刻、9:日付切替区分)
Dim xSysDate_Format
Dim xTenIdx
Dim xKeepSyainCD			'社員CD
Dim xSumChakuchiYosoku      '着地予測
Dim xTenpoCD
Dim xKigyoCD

	afMakeWorkInsData_jugyoin = false
	
	If apintFcKbn <> 0 Then
		xTenpoCD = MID(apstrTempTenpoCd,10,4)
		xKigyoCD = Mid(apstrTempTenpoCd,2,8)
	Else
		xTenpoCD =  apstrTempTenpoCd
		xKigyoCD =  aplngKigyoCd
	End If
	'勤怠基本マスタ取得
	If Not(afGetKintaiKihon(xKigyoCD, xTenpoCD, xKintaiKihonCnt, xKintaiKihonTbl)) Then
		Exit Function
	End If
	
	'社員CD・着地予測初期値設定
	xKeepSyainCD = 0
	xSumChakuchiYosoku = 0
	
	'■本日日付を取得（※日付切替区分対応） 
    If xKintaiKihonTbl(8,0) = "00:00" Then
        xSysDate_Format = Format(apstrSysDate,"YYYYMMDD")
    Else        
        If xKintaiKihonTbl(9,0) = "0" Then
            If Format(apstrSysDate,"HH:NN") < xKintaiKihonTbl(8,0) Then
                xSysDate_Format = Format(DateAdd("d", -1, apstrSysDate),"YYYYMMDD")
            Else                
                xSysDate_Format = Format(apstrSysDate,"YYYYMMDD")
            End If            
        Else
            If Format(apstrSysDate,"HH:NN") < xKintaiKihonTbl(8,0) Then
                xSysDate_Format = Format(apstrSysDate,"YYYYMMDD")
            Else
                xSysDate_Format = Format(DateAdd("d", 1, apstrSysDate),"YYYYMMDD")
            End If            
        End If    
    End If
	
	
	For xIdx_Jyugyoin = 0 To Ubound(apstrJyugyoinData,2)
		Redim apstrInsData(115, 0)
		'比較ﾁｪｯｸ用変数ｸﾘｱ
		xShiftKbnComp = ""
		xJissekiKbnComp = ""
		xShiftComp = ""
		xJissekiComp = ""
		xShiftSyukkin = ""
		xJissekiSyukkin = ""
		xShiftTaikin = ""
		xJissekiTaikin = ""
		xShiftJikanKei = 0
		xShIftJikanKei_Disp = 0
		
		'勤怠基本マスタが存在しない(VM_店舗別勤怠設定.開始時間が存在しない)
		If apstrJyugyoinData(9, xIdx_Jyugyoin) = "" Then
			asEditError(5)
			Exit Function
		End If
		xKaisiTime = Right("0000" & CLng(Left(CStr(apstrJyugyoinData(9, xIdx_Jyugyoin)),2)) * 100,4)
		
		apstrInsData(0,0) = apstrSessionID                       'SESSIONID
		apstrInsData(1,0) = apstrSysDate                         '作成日時
		xTaisyoDate = left(apstrJyugyoinData(4,xIdx_Jyugyoin),4) & "年" & mid(apstrJyugyoinData(4,xIdx_Jyugyoin),6,2) & "月" & right(apstrJyugyoinData(4,xIdx_Jyugyoin),2) & "日" & _
					 " (" & Format(apstrJyugyoinData(4,xIdx_Jyugyoin),"aaa") & ")"
		apstrInsData(2,0) = xTaisyoDate   '対象日
		
		apstrInsData(3,0) = apstrJyugyoinData(0,xIdx_Jyugyoin)	 '企業CD
		apstrInsData(4,0) = apstrJyugyoinData(14,xIdx_Jyugyoin)	 '企業CDL
		apstrInsData(5,0) = apstrJyugyoinData(15,xIdx_Jyugyoin)	 '企業名称L
		apstrInsData(6,0) = apstrJyugyoinData(1,xIdx_Jyugyoin)   '店舗CD
		apstrInsData(7,0) = apstrJyugyoinData(7,xIdx_Jyugyoin)   '店舗名称
		apstrInsData(8,0) = apstrJyugyoinData(25,xIdx_Jyugyoin)   '所属店舗CD
		apstrInsData(9,0) = apstrJyugyoinData(27,xIdx_Jyugyoin)   '所属店舗名称
		apstrInsData(10,0) = apstrJyugyoinData(16,xIdx_Jyugyoin) '企業名称R
		apstrInsData(11,0) = apstrJyugyoinData(2,xIdx_Jyugyoin)  '部署CD
		apstrInsData(12,0) = apstrJyugyoinData(8,xIdx_Jyugyoin)  '部署名称
		apstrInsData(13,0) = apstrJyugyoinData(26,xIdx_Jyugyoin)  '所属部署CD
		apstrInsData(14,0) = apstrJyugyoinData(28,xIdx_Jyugyoin)  '所属部署名称
		apstrInsData(15,0) = apstrJyugyoinData(3,xIdx_Jyugyoin)  '社員CD
		apstrInsData(16,0) = apstrJyugyoinData(5,xIdx_Jyugyoin)  '社員名称
		apstrInsData(17,0) = Replace(apstrJyugyoinData(4,xIdx_Jyugyoin),"/","")  '年月日
		apstrInsData(63,0) = CLng(Left(apstrJyugyoinData(9,xIdx_Jyugyoin),2))	 '開始時間
		apstrInsData(115,0) = 0                                   '応援表示ﾌﾗｸﾞ
		
		If apintReqHyojiJoken = "0" Then
		'日別
			apstrInsData(112,0) =  ""	 '曜日
			apstrInsData(113,0) =  0     '祝祭日ﾌﾗｸﾞ
			apstrInsData(114,0) =  0     '対象期間ﾞ
		Else
		'従業員別
			apstrInsData(112,0) =  Format(apstrJyugyoinData(4,xIdx_Jyugyoin),"aaa")	 '曜日
			apstrInsData(113,0) =  apstrJyugyoinData(17,xIdx_Jyugyoin)	             '祝祭日ﾌﾗｸﾞ
			'▼【月度】
			If apintReqJoken = "0" Then
				If apstrJyugyoinData(6,xIdx_Jyugyoin) = "0" Then
				'従業員
					xTaishoKikan = left(xGetsudoYM_Syain,4) & "年" & mid(xGetsudoYM_Syain,6,2) & "月度　"
					xTaishoKikan = xTaishoKikan & left(apstGatudoJ_FromDate,4) & "年" & mid(apstGatudoJ_FromDate,6,2) & "月" & mid(apstGatudoJ_FromDate,9,2) & "日(" & Format(apstGatudoJ_FromDate,"aaa") & ")～"
					xTaishoKikan = xTaishoKikan & left(apstGatudoJ_ToDate,4) & "年" & mid(apstGatudoJ_ToDate,6,2) & "月" & mid(apstGatudoJ_ToDate,9,2) & "日(" & Format(apstGatudoJ_ToDate,"aaa") & ")"
				Else
				'パート
					xTaishoKikan = left(xGetsudoYM_PA,4) & "年" & mid(xGetsudoYM_PA,6,2) & "月度　"
					xTaishoKikan = xTaishoKikan & left(apstGatudoP_FromDate,4) & "年" & mid(apstGatudoP_FromDate,6,2) & "月" & mid(apstGatudoP_FromDate,9,2) & "日(" & Format(apstGatudoP_FromDate,"aaa") & ")～"
					xTaishoKikan = xTaishoKikan & left(apstGatudoP_ToDate,4) & "年" & mid(apstGatudoP_ToDate,6,2) & "月" & mid(apstGatudoP_ToDate,9,2) & "日(" & Format(apstGatudoP_ToDate,"aaa") & ")"
				End If
		    Else
				xTaishoKikan = left(apstrReqFromDate,4) & "年" & mid(apstrReqFromDate,6,2) & "月" & mid(apstrReqFromDate,9,2) & "日(" & Format(apstrReqFromDate,"aaa") & ")～"
				xTaishoKikan = xTaishoKikan & left(apstrReqToDate,4) & "年" & mid(apstrReqToDate,6,2) & "月" & mid(apstrReqToDate,9,2) & "日(" & Format(apstrReqToDate,"aaa") & ")"
			End If
			apstrInsData(114,0) = xTaishoKikan

		End If

		If apstrJyugyoinData(6,xIdx_Jyugyoin) <> "" Then
		'社員区分
			apstrInsData(18,0) = apstrJyugyoinData(6,xIdx_Jyugyoin)
		Else
			apstrInsData(18,0) = -1	'データはあるがM_社員にいない人対応のため 並び順も旧プログラムと合わせるため -1 としている
		End If
		
		'配列をクリアする
		Redim apstrShihutofromTbl(0)
		Redim apstrShihutoToTbl(0)
		Redim apstrShihutoDelTbl(0)
		Redim apstrShihutoSortFromTbl(0)
		Redim apstrShihutoSortToTbl(0)
		
		'------------------------------------------------
		'シフトデータが存在する場合(ｼﾌﾄﾃﾞｰﾀﾌﾗｸﾞが"1")
		'------------------------------------------------
		'ｼﾌﾄ区分(出勤/休暇)
		xShiftKbnComp = apstrJyugyoinData(23,xIdx_Jyugyoin)
		If apstrJyugyoinData(10, xIdx_Jyugyoin) = "1" Then
			xSetFromTime = ""
			xSetToTime = ""

			'企業・店舗・社員が同じ場合のカウンタクリア
			xCnt = 0
			xShiftJikanKei = 0
			xShIftJikanKei_Disp = 0
			xShiftDataSonyuSumIflg = false

			'ｼﾌﾄ勤務区分
			apstrInsData(19,0) = apstrJyugyoinData(18,xIdx_Jyugyoin)
			'ｼﾌﾄ勤務区分名称
			apstrInsData(21,0) = apstrJyugyoinData(24,xIdx_Jyugyoin)
				
				If apstrJyugyoinData(29,xIdx_Jyugyoin) = "1"  And apstrInsData(115,0) <> 2 Then
				'ｼﾌﾄに応援ﾃﾞｰﾀあり
					apstrInsData(115,0) = 1
				End If
				
				'値セット
				If CStr(apstrJyugyoinData(19,xIdx_Jyugyoin)) <> "" Then
					xSetFromTime = afGetTime(apstrJyugyoinData(19,xIdx_Jyugyoin),xKaisiTime,true)
				End If
		
				If CStr(apstrJyugyoinData(20,xIdx_Jyugyoin)) <> "" Then
					xSetToTime = afGetTime(apstrJyugyoinData(20,xIdx_Jyugyoin),xKaisiTime,false)
				End If

				'差異比較のために時間を取得しておく
				If xShiftDataSonyuSumIflg = false Then
					'ｼﾌﾄ出勤時間
					xShiftSyukkin = apstrJyugyoinData(19,xIdx_Jyugyoin)
				End If
				'ｼﾌﾄ退勤時間
				xShiftTaikin = apstrJyugyoinData(20,xIdx_Jyugyoin)

				'休憩1時間
			If apstrJyugyoinData(41,xIdx_Jyugyoin) <> "" And apstrJyugyoinData(42,xIdx_Jyugyoin) <> "" Then
				xKFromTime1 = afGetTime(apstrJyugyoinData(41,xIdx_Jyugyoin),xKaisiTime,true)
				xKToTime1 = afGetTime(apstrJyugyoinData(42,xIdx_Jyugyoin),xKaisiTime,false)
			Else
				xKFromTime1 = ""
				xKToTime1 = ""
			End If
			'休憩2時間
			If apstrJyugyoinData(43,xIdx_Jyugyoin) <> "" And apstrJyugyoinData(44,xIdx_Jyugyoin) <> "" Then
				xKFromTime2 = afGetTime(apstrJyugyoinData(43,xIdx_Jyugyoin),xKaisiTime,true)
				xKToTime2 = afGetTime(apstrJyugyoinData(44,xIdx_Jyugyoin),xKaisiTime,false)
			Else
				xKFromTime2 = ""
				xKToTime2 = ""
			End If
			'休憩3時間
			If apstrJyugyoinData(45,xIdx_Jyugyoin) <> "" And apstrJyugyoinData(46,xIdx_Jyugyoin) <> "" Then
				xKFromTime3 = afGetTime(apstrJyugyoinData(45,xIdx_Jyugyoin),xKaisiTime,true)
				xKToTime3 = afGetTime(apstrJyugyoinData(46,xIdx_Jyugyoin),xKaisiTime,false)
			Else
				xKFromTime3 = ""
				xKToTime3 = ""
			End If
					
			'出勤時間～休憩1開始、休憩1終了～休憩2開始、休憩2終了～休憩3開始、休憩3終了～退勤時間
			'となるように、「apstrShihutofromTbl」「apstrShihutoToTbl」に設定。
			'日またぎも考慮。
			'（※既存のソートロジックがダメダメだったので新規ロジックで実装しなおし）
			Call asSetShihutoTime_NewLogic(xSetFromTime, xSetToTime, xKFromTime1, xKToTime1, xKFromTime2, xKToTime2, xKFromTime3, xKToTime3, xCnt)
			
			'差異チェック有時
			If apstrReqBudRet <> "0" Then
				If xShiftSyukkin <> "" And  xShiftTaikin <> "" Then
					'勤怠ﾃﾞｰﾀ配列並び替え
					Call afGetShihutoSortData
				End If
			End If
			
			If xShiftSyukkin <> "" And  xShiftTaikin <> "" Then
				'apstrInsDataに勤怠登録ﾃﾞｰﾀをｾｯﾄする
				Call afSetShihutoDataToapstrInsData()
			End If

		End If
		
		'配列ｸﾘｱ
		Redim apstrKintaifromTbl(0)
		Redim apstrKintaiToTbl(0)
		Redim apstrKintaiDelTbl(0)
		Redim apstrKintaiSortFromTbl(0)
		Redim apstrKintaiSortToTbl(0)
		apstrKintaiDelIndex = 0
		xFirstKintaiIdx = false

		'------------------------------------------------
		'勤怠データが存在する場合(勤怠ﾃﾞｰﾀﾌﾗｸﾞが"1")
		'------------------------------------------------
		'実績区分(出勤/休暇)
		xJissekiKbnComp = apstrJyugyoinData(39,xIdx_Jyugyoin)
		If apstrJyugyoinData(11, xIdx_Jyugyoin) = "1" Then
			xSetFromTime = ""
			xSetToTime = ""
			
			'企業・店舗・社員が同じ場合のカウンタクリア
			xCnt = 0
					
			If apstrJyugyoinData(12,xIdx_Jyugyoin) = "1" And apstrInsData(115,0) = "1" Then
				apstrInsData(115,0) = 3
			ElseIf  apstrJyugyoinData(12,xIdx_Jyugyoin) = "1" Then
			'実働に応援ﾃﾞｰﾀあり
				apstrInsData(115,0) = 2
			End If

			'勤務区分
			apstrInsData(20,0) = apstrJyugyoinData(38,xIdx_Jyugyoin)
			'勤務区分名称
			apstrInsData(22,0) = apstrJyugyoinData(40,xIdx_Jyugyoin)
					
			'値セット
			'出退勤時間
			If apstrJyugyoinData(30,xIdx_Jyugyoin) <> "" Then
				xSetFromTime = afGetTime(apstrJyugyoinData(30,xIdx_Jyugyoin),xKaisiTime,true)
			End If
			If apstrJyugyoinData(31,xIdx_Jyugyoin) <> "" Then
				xSetToTime = afGetTime(apstrJyugyoinData(31,xIdx_Jyugyoin),xKaisiTime,false)
			End If

			'差異比較のために時間を取得しておく
			If xFirstKintaiIdx = false Then
				'実績出勤時間
				xJissekiSyukkin = apstrJyugyoinData(30,xIdx_Jyugyoin)
				xFirstKintaiIdx = true
			End If
			'実績退勤時間
			xJissekiTaikin = apstrJyugyoinData(31,xIdx_Jyugyoin)
			'休憩1時間
			If apstrJyugyoinData(32,xIdx_Jyugyoin) <> "" And apstrJyugyoinData(33,xIdx_Jyugyoin) <> "" Then
				xKFromTime1 = afGetTime(apstrJyugyoinData(32,xIdx_Jyugyoin),xKaisiTime,true)
				xKToTime1 = afGetTime(apstrJyugyoinData(33,xIdx_Jyugyoin),xKaisiTime,false)
			Else
				xKFromTime1 = ""
				xKToTime1 = ""
			End If
			'休憩2時間
			If apstrJyugyoinData(34,xIdx_Jyugyoin) <> "" And apstrJyugyoinData(35,xIdx_Jyugyoin) <> "" Then
				xKFromTime2 = afGetTime(apstrJyugyoinData(34,xIdx_Jyugyoin),xKaisiTime,true)
				xKToTime2 = afGetTime(apstrJyugyoinData(35,xIdx_Jyugyoin),xKaisiTime,false)
			Else
				xKFromTime2 = ""
				xKToTime2 = ""
			End If
			'休憩3時間
			If apstrJyugyoinData(36,xIdx_Jyugyoin) <> "" And apstrJyugyoinData(37,xIdx_Jyugyoin) <> "" Then
				xKFromTime3 = afGetTime(apstrJyugyoinData(36,xIdx_Jyugyoin),xKaisiTime,true)
				xKToTime3 = afGetTime(apstrJyugyoinData(37,xIdx_Jyugyoin),xKaisiTime,false)
			Else
				xKFromTime3 = ""
				xKToTime3 = ""
			End If
					
			'出勤時間～休憩1開始、休憩1終了～休憩2開始、休憩2終了～休憩3開始、休憩3終了～退勤時間
			'となるように、「apstrKintaifromTbl」「apstrKintaiToTbl」に設定。
			'日またぎも考慮。
			'（※既存のソートロジックがダメダメだったので新規ロジックで実装しなおし）
			Call asSetKintaiTime_NewLogic(xSetFromTime, xSetToTime, xKFromTime1, xKToTime1, xKFromTime2, xKToTime2, xKFromTime3, xKToTime3, xCnt)

			'---勤怠削除ﾃﾞｰﾀ(応援ﾃﾞｰﾀ)(始)---
			'勤怠データ削除対象(勤怠ﾃﾞｰﾀ削除ﾌﾗｸﾞが"1")
			If apstrJyugyoinData(13, xIdx_Jyugyoin) = "1" Then
				xOenDataSonyuSumIflg = false
				For xOenIndex = 0 To Ubound(apstrOuEndata, 2)
					If CLng(apstrOuEndata(0,xOenIndex)) = CLng(apstrJyugyoinData(0,xIdx_Jyugyoin)) And _
					   CLng(apstrOuEndata(3,xOenIndex)) = CLng(apstrJyugyoinData(3,xIdx_Jyugyoin)) And _
					   CStr(apstrOuEndata(4,xOenIndex)) = CStr(apstrJyugyoinData(4,xIdx_Jyugyoin)) Then

						xSetFromTime = afGetTime(apstrOuEndata(5,xOenIndex),xKaisiTime,true)
						xSetToTime = afGetTime(apstrOuEndata(6,xOenIndex),xKaisiTime,false)

						If xSetFromTime <= xSetToTime Then
							call afSeToEndelData(xSetFromTime,xSetToTime,xCnt)
						Else
						'応援ﾃﾞｰﾀが日またぎの場合 応援ﾃﾞｰﾀ開始～24 ,0～応援ﾃﾞｰﾀ終了 二つのｲﾒｰｼﾞで分別
							call afSeToEndelData(xSetFromTime,"2400",xCnt)

							call afSeToEndelData("0000",xSetToTime,xCnt)
						End If
						xOenDataSonyuSumIflg = true
					Else
						If xOenDataSonyuSumIflg = true Then
							Exit For
						End If
					End If
				Next
			End If

			'差異チェック有時
			If apstrReqBudRet <> "0" Then
				If xJissekiSyukkin <> "" And  xJissekiTaikin <> "" Then
					'勤怠ﾃﾞｰﾀ配列並び替え
					Call afGetKintaiSortData
				End If
			End If
			
			If xJissekiSyukkin <> "" And  xJissekiTaikin <> "" Then
				'apstrInsDataに勤怠登録ﾃﾞｰﾀをｾｯﾄする
				Call afSetKintaiDataToapstrInsData()
			End If
		End If

		'差異データが選択されていない場合、登録
		xInsTaisyoFlg = true

		Call csOutputLogDebug("afMakeWorkInsData_jugyoin(crw.asp)", "apstrReqBudRet=" & apstrReqBudRet, apblnConst_DebugMode)

		'差異データチェック
		'予実検索で「合計時間差異」を選択した場合
		If (apstrReqBudRet = "1") Then
			'ｼﾌﾄ時間と実績時間に差異がない場合、登録処理を行わない
			If Abs(CCur(cfNullToZero(apstrInsData(61,0))) - _
			       CCur(cfNullToZero(apstrInsData(62,0)))) * 60 < CCur(apstrReqWorkTimeDIff) Then
			   xInsTaisyoFlg = false
			End If

			If apintReqJitudoTimeChoka = 1 And apintReqJitudoTimeHusoku = 1 Then
			'超過分・不足分をチェックの場合
				If (CCur(cfNullToZero(apstrInsData(62,0))) - CCur(cfNullToZero(apstrInsData(61,0)))) * 60 < CCur(apstrReqWorkTimeDIff) AND _ 
			       (CCur(cfNullToZero(apstrInsData(61,0))) - CCur(cfNullToZero(apstrInsData(62,0)))) * 60 < CCur(apstrReqWorkTimeDIff) Then
			       xInsTaisyoFlg = false
				End If
			ElseIf apintReqJitudoTimeChoka = 1 Then
			'超過分をチェックの場合
				If (CCur(cfNullToZero(apstrInsData(62,0))) - CCur(cfNullToZero(apstrInsData(61,0)))) * 60 < CCur(apstrReqWorkTimeDIff) Then
			      xInsTaisyoFlg = false
				End If
			ElseIf apintReqJitudoTimeHusoku = "1" Then
			'不足分をチェックの場合
				If (CCur(cfNullToZero(apstrInsData(61,0))) - CCur(cfNullToZero(apstrInsData(62,0)))) * 60 < CCur(apstrReqWorkTimeDIff) Then
			      xInsTaisyoFlg = false
				End If
			End If
		End If
		'予実検索で「出退勤時間差異」「差異有り」を選択した場合
		If (apstrReqBudRet = "2") Then
			'初期クリア(登録あり)
			xSaiInsFlg = 0
			'選択予実検索(差異対象)・出勤にチェック
			If apstrReqSaiOn = "1" Then
			   'ｼﾌﾄ、実績ともに「休暇」でない場合
			   If CLng(cfNullToDefault(xShiftKbnComp,"1")) <> "1" And _
			      (CLng(cfNullToDefault(xJissekiKbnComp,"1")) <> "1") Then
			 		xShiftComp = CON_CAL_DATE & " " & xShiftSyukkin
			 		xJissekiComp = CON_CAL_DATE & " " & xJissekiSyukkin
					'ｼﾌﾄ出勤時間-実績出勤時間 < 予実検索(分指定)の場合
					If CLng(Abs(DateDiff("n", xShiftComp, xJissekiComp))) >= CLng(apstrReqWorkTimeDIff) Then
						'登録処理を行う
						xSaiInsFlg = CLng(xSaiInsFlg) + 1
					End If
				Else
					If (CLng(cfNullToDefault(xShiftKbnComp,"1")) <> CLng(cfNullToDefault(xJissekiKbnComp,"1"))) Then
						'登録処理を行う
						xSaiInsFlg = CLng(xSaiInsFlg) + 1
					End If
				End If
			End If
			'選択予実検索(差異対象)・退勤にチェック
			If apstrReqSaiOut = "1" Then
			   'ｼﾌﾄ、実績ともに「休暇」でない場合
			   If CLng(cfNullToDefault(xShiftKbnComp,"1")) <> "1" And _
			      (CLng(cfNullToDefault(xJissekiKbnComp,"1")) <> "1") Then
			 		xShiftComp = CON_CAL_DATE & " " & xShiftTaikin
			 		xJissekiComp = CON_CAL_DATE & " " & xJissekiTaikin
					'ｼﾌﾄ出勤時間-実績出勤時間 < 予実検索(分指定)の場合
					If CLng(Abs(DateDiff("n", xShiftComp, xJissekiComp))) >= CLng(apstrReqWorkTimeDIff) Then
						'登録処理を行う
						xSaiInsFlg = CLng(xSaiInsFlg) + 1
					End If
				Else
					If (CLng(cfNullToDefault(xShiftKbnComp,"99")) <> CLng(cfNullToDefault(xJissekiKbnComp,"99"))) Then
						'登録処理を行う
						xSaiInsFlg = CLng(xSaiInsFlg) + 1
					End If
				End If
			End If
			'対象データが存在しない
			If CLng(xSaiInsFlg) = 0 Then 
				xInsTaisyoFlg = false
			End If
		End If
		'予実検索で「差異有り」を選択した場合
		If (apstrReqBudRet = "3") Then
			'初期クリア(登録あり)
			xInsTaisyoFlg = false
			'ｼﾌﾄ勤務区分<>勤務区分
			If CLng(cfNullToDefault(apstrInsData(19,0) ,2)) <> CLng(cfNullToDefault(apstrInsData(20,0) ,2)) Then
				xInsTaisyoFlg = true
			Else
				For xIdx = 0 To 8
					'ｼﾌﾄ出勤時間<>実績出勤時間
					If apstrInsData(23 + (xIdx * 4),0) <> apstrInsData(25 + (xIdx * 4),0) Then
						xInsTaisyoFlg = true
						Exit For
					End If
					'ｼﾌﾄ退勤時間<>実績退勤時間
					If apstrInsData(24 + (xIdx * 4),0) <> apstrInsData(26 + (xIdx * 4),0) Then
						xInsTaisyoFlg = true
						Exit For
					End If
				Next
			End If
		End If
		
		'社員CD判断(着地予測時間のため)
		If Clng(xKeepSyainCD) <> Clng(apstrInsData(15,0)) Then
			xKeepSyainCD = Clng(apstrInsData(15,0)) 
			xSumChakuchiYosoku = 0
		End If

		If  apstrInsData(17,0) < xSysDate_Format Then
		'過去日
			xSumChakuchiYosoku = xSumChakuchiYosoku + cfNullToZero(apstrInsData(62,0))
		ElseIf apstrInsData(17,0) = xSysDate_Format Then
		'当日
			If cfNullToZero(apstrInsData(62,0)) <> 0 Then
				xSumChakuchiYosoku = xSumChakuchiYosoku + cfNullToZero(apstrInsData(62,0))
			Else
				xSumChakuchiYosoku = xSumChakuchiYosoku + cfNullToZero(apstrInsData(61,0))
			End If
		ElseIf apstrInsData(17,0) > xSysDate_Format Then
		'未来日
			xSumChakuchiYosoku = xSumChakuchiYosoku + cfNullToZero(apstrInsData(61,0))
		End If

		If xInsTaisyoFlg = true  Then
			'登録処理を行う
			If afMakeWk(xSysDate_Format, xSumChakuchiYosoku) = false Then
		        Exit Function
		    End If
		End If
	Next

	afMakeWorkInsData_jugyoin = true

End Function
%>

<%
Function afGetFCExistKintaiKihon(ByRef rFcTenpoFlg, ByVal vKigyoCD)
'************************************************************************
'*  関数名　　　  : Function afGetFCExistKintaiKihon()
'*  機能概要　　  : 勤怠基本マスタのFC店舗設定を取得
'*  引数　　　　  : rFcTenpoFlg FCオーナー企業CD
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴      : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'************************************************************************
Dim xSql
Dim xWhere
Dim xCnt
Dim xList()

	afGetFCExistKintaiKihon = False
	
	xSql = ""
	xSql = xSql & "SELECT M_勤怠基本.企業CD "
	xSql = xSql & "  FROM M_勤怠基本 "
	xSql = xSql & " INNER JOIN M_企業修正 "
	xSql = xSql & "    ON M_勤怠基本.企業CD = M_企業修正.企業CD "	
	xWhere = ""
	xWhere = xWhere & " WHERE M_勤怠基本.企業CD IN " 
	xWhere = xWhere & "		 (SELECT FCｵｰﾅｰ企業CD FROM M_店舗 "
	xWhere = xWhere & "		   WHERE 企業CD = " & vKigyoCD
	xWhere = xWhere & "		   AND   店舗CD = " & rFcTenpoFlg & ") "
	xWhere = xWhere & "   AND M_企業修正.ＦＣ店舗設定 = 1 "

	Select Case cfMkArraySearchData(xSql & xWhere, xCnt, xList, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetFCExistKintaiKihon(meisai_sql.asp):" & err.Description & "【SQL】" & xSql & xWhere, "Error", Session("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			rFcTenpoFlg = 0
		Case SQL_SUCCESS
			rFcTenpoFlg = xList(0,0)
	End Select
	
	afGetFCExistKintaiKihon = True

End Function
%>

<%
Sub asMakeKensakuInfoHTML_NoDate()
'************************************************************************
'*  関数名　　: Sub asMakeKensakuInfoHTML_NoDate() 
'*  機能概要　: 明細HTML作成(検索条件表示部)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*            : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*            : Rev15.9.1 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************	
Dim xSelectIdx
Dim xVal
Dim xIdx
Dim xstrMeisaiDate

	'店舗セレクトボックスが表示される場合
	If ((apintReqJoken = "0") Or _
	    (apintReqJoken = "1") And (apstrReqFromDate = apstrReqToDate)) And _ 
	   (CLng(apintKbn) = 1 Or CLng(apintFcKbn) = 1 Or CLng(apintFcKbn) = 2) Then 
		'店舗セレクトボックスの現在選択されているデータ位置を取得
		For xIdx = 0 To apintTenpoCnt
			xVal = Right("00000000" & apstrSelTenpoData(2,xIdx), 8) & Right("0000" & apstrSelTenpoData(0,xIdx), 4)
			If Cstr(xVal) = Cstr(apstrSelectTenpoCd) Then 
				xSelectIdx = xIdx
			End If
		Next
	End If

	'期間指定の場合、選択対象日設定
	If apintReqJoken = "1" And (apstrReqFromDate <> apstrReqToDate) Then
		'対象日セレクトボックスの現在選択されているデータ位置を取得
		For xIdx = 0 To apintTaisyobiCnt
			xVal = Left(apstrSelTaisyobiData(0,xIdx),4) & "/" & Mid(apstrSelTaisyobiData(0,xIdx),5,2) & "/" & Right(apstrSelTaisyobiData(0,xIdx),2)
			If Cstr(xVal) = Cstr(apstrSelectTaisyobi) Then 
				xSelectIdx = xIdx
			End If
		Next
	End If	
%>
<!-- ページ遷移用hidden -->
  <input type="hidden" name="hidSelPos" value="<%=xSelectIdx%>">
  
  
<div id="divMeisai_jouken" style="width:750px;">
<br>
<!-- 検索条件表示部 -->
	<div class="divKensakuFrame" >
	<table class="tbl_link">

<%
		'日付指定/対象期間でFrom-Toが同じ場合、対象日設定		   
			'画面表示日付の編集
			xstrMeisaiDate = left(apstrReqFromDate,4) & "年" & mid(apstrReqFromDate,6,2) & "月" & right(apstrReqFromDate,2) & "日" & _
							  "(" & Format(apstrReqFromDate,"aaa") & ")"
%>
			<tr>
				<td width="60px">対象日</td>
				<td width="650px">：&nbsp;&nbsp;<%=xstrMeisaiDate%></td>
			</tr>
			<input type="hidden" id="selDate_meisai" name="selDateMeisai" value="<%=apstrReqFromDate%>">

<%  'FCｼﾞｰ・ｻﾞｰ時、企業名を表示する
		If (CLng(apintFcKbn) = 1 or CLng(apintFcKbn) = 2) Then 
%>
			<tr>
			    <%  If CLng(apintFcKbn) = 1 Then %>
					<td>企業名(R)</td>
			    <%  Else %>
					<td>企業名(E)</td>
			    <%  End If %>
			    
			    <td colspan="3">：&nbsp;&nbsp;<%=apstrDispKigyoNm%></td>
			</tr>
	<%  End If %>		  
	<%
	If ((apintReqJoken = "0") Or _
	    (apintReqJoken = "1") And (apstrReqFromDate = apstrReqToDate)) And _ 
	   (CLng(apintKbn) = 1 Or CLng(apintFcKbn) = 1 Or CLng(apintFcKbn) = 2) Then 
	%>
		<tr>
			<td>店舗名</td>
		    <td colspan="3">：&nbsp;
				<select id="selTenpo_meisai" name="selTenpoMeisai" class="sel_MeisaiTenpo">
				</select>
		    </td>
		</tr>
	<%  Else %>
	<%
			If apintReqJoken = "1" And _
			   CLng(apintKbn) = 1 Then
	%>
				<tr>
					<td>店舗名</td>
					<td>：&nbsp;&nbsp;<%=apstrMeisaiData(P_CON_COL_TENPO, 0)%></td>
				</tr>
	<%
			End If
	%>
		<input type="hidden" id="selTenpo_meisai" name="selTenpoMeisai" value="<%=apstrSelectTenpoCd%>">
	<%  End If %>
		</table>
	</div>
	
	<!-- 戻るﾎﾞﾀﾝ表示 -->
	<br>
	<table width="100%">
	  <tr><td  class="cell_right">
		<table style="display:block;">
			<tr>
				<!-- 戻る -->
				<td>
					<img src="<%=G_CON_IMG_BTN_SUB_RETURN%>" class="img_butTon" id="btnReturn" alt="戻る"
						onclick="asClickNameLink(2,0,1,0,0,0)"/>
				</td>
			</tr>
		</table>
	  </td></tr>
	</table>
	
	<table align="center" height="100px" width="98%">
		<tr valign="center">
			<td nowrap align="center">
				<span class="forMessage">検索データはありませんでした。</span>
			</td>
		</tr>
	</table>

	<!-- 引継用隠し項目 -->
	<input type="hidden" name="hidWkCreateDate" value="<%=apstrSysDate%>">
	<input type="hidden" name="hidselTenpo" value="<%=apstrReqSelTenpoCd%>">
	
	<input type="hidden" name="hidselMeisaiTenpo" value="<%=apstrSelectTenpoCd%>">
	<input type="hidden" name="hidselMeisaiDate" value="<%=apstrSelectTaisyobi%>">
	<input type="hidden" name="hidselMeisaiEmployee" value="">
	<input type="hidden" name="hidJoken" value="<%=apintReqJoken%>">
	
	<input type="hidden" name="hidOoenDisp" value="<%=apstrReqOoEndisp%>">
	
<%
End sub
%>
<%
Sub afHyouji_Tenpo(ByRef rTenpoIndex)
'************************************************************************
'*  関数名      : function afHyouji_Tenpo()
'*  機能概要    : 店舗表示順取得
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'************************************************************************	

	Dim xParameterList
	Dim xCnt
	Dim xSql
	Dim xList()
	Dim xintResult

	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "      表示順"
	Select Case apintFcKbn
		Case "0"
			xSql = xSql & "  FROM MT_店舗選択表示"
		Case "1"
			xSql = xSql & "  FROM MT_店舗選択表示_See"
		Case "2"
			xSql = xSql & "  FROM MT_店舗選択表示_Sor"
		Case "3"
			xSql = xSql & "  FROM MT_店舗選択表示_Svr"
	End Select
	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & aplngKigyoCd
	If apintFcKbn = "3" Then
		xSql = xSql & "   AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & apstrLogonId & "'"
	End If
	xSql = xSql & "   AND 表示切替日 >= '" & apstrReqFromDate & "'"
	If apstrReqSelKigyoCd <> "0" Then
		xSql = xSql & "   AND 表示企業CD = " & apstrReqSelKigyoCd
	End If
	'Select Case xstrTenpoKbn
	'	Case "0" '店舗
			xSql = xSql & "   AND 表示店舗区分 = 0"
	'	Case "1" '店舗+本部
	'		xSql = xSql & "   AND 表示店舗区分 IN (0, 1)"
	'	Case "2" '店舗+配送
	'		xSql = xSql & "   AND 表示店舗区分 IN (0, 2)"
	'	Case "3" '本部+配送
	'		xSql = xSql & "   AND 表示店舗区分 IN (1, 2)"
	'	Case "4" '配送
	'		xSql = xSql & "   AND 表示店舗区分 = 2"
	'End Select
	xSql = xSql & "   AND 表示店舗CD = " & rTenpoIndex
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       表示順"
	
	Call csOutputSqlLogDebug("afHyouji_Tenpo(crw.asp)", xSql, apblnConst_DebugMode)
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xCnt, xList, False)
		Case SQL_DATA_NONE
			Exit Sub
		Case SQL_DATA_DEL
			Exit Sub
		Case SQL_NG
			Exit Sub
		Case Else
			rTenpoIndex = xList(0,0)
	End Select
End Sub


Sub asSetShihutoTime_NewLogic(ByVal vWorkTime_F, ByVal vWorkTime_T, ByVal vRestTime1_F, ByVal vRestTime1_T, ByVal vRestTime2_F, ByVal vRestTime2_T, ByVal vRestTime3_F, ByVal vRestTime3_T, ByRef rCnt)
'************************************************************************
'*  関数名      : Function asSetShihutoTime_NewLogic()
'*  機能概要    : 勤ｼﾌﾄ登録ﾃﾞｰﾀを一時配列「apstrShihutofromTbl」、「apstrShihutoToTbl」に挿入する
'*  引数        : ByVal vWorkTime_F  : 出勤時間 (IN) 
'*              : ByVal vWorkTime_T  : 退勤時間 (IN) 
'*              : ByVal vRestTime1_F : 休憩時間1(開始) (IN) 
'*              : ByVal vRestTime1_T : 休憩時間1(終了) (IN) 
'*              : ByVal vRestTime2_F : 休憩時間2(開始) (IN) 
'*              : ByVal vRestTime2_T : 休憩時間2(終了) (IN) 
'*              : ByVal vRestTime3_F : 休憩時間3(開始) (IN) 
'*              : ByVal vRestTime3_T : 休憩時間3(終了) (IN) 
'*              : ByRef rCnt         : 現在の配列Maxｲﾝﾃﾞｯｸｽ (IN/OUT) 
'*  備考        : 
'*  更新履歴    : : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*              : Rev15.9.1 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xintWorkTime_F
Dim xintWorkTime_T
Dim xintRestTime1_F
Dim xintRestTime1_T
Dim xintRestTime2_F
Dim xintRestTime2_T
Dim xintRestTime3_F
Dim xintRestTime3_T
Dim xTemp
Dim xIdx
	If vWorkTime_F = "" Or  vWorkTime_T = "" Then Exit Sub
	xintWorkTime_F = CLng(vWorkTime_F)
	xintWorkTime_T = CLng(vWorkTime_T)
	xintRestTime1_F = CLng(cfIIf(vRestTime1_F = "", vWorkTime_F , cfTryCLng(vRestTime1_F, vWorkTime_F)))
	xintRestTime1_T = CLng(cfIIf(vRestTime1_T = "", xintRestTime1_F, cfTryCLng(vRestTime1_T, xintRestTime1_F)))
	If xintRestTime1_T = 2400 Then
		xintRestTime1_T = 0
	End If
	xintRestTime2_F = CLng(cfIIf(vRestTime2_F = "", xintRestTime1_T, cfTryCLng(vRestTime2_F, xintRestTime1_T)))
	xintRestTime2_T = CLng(cfIIf(vRestTime2_T = "", xintRestTime2_F, cfTryCLng(vRestTime2_T, xintRestTime2_F)))
	If xintRestTime2_T = 2400 Then
		xintRestTime2_T = 0
	End If
	xintRestTime3_F = CLng(cfIIf(vRestTime3_F = "", xintRestTime2_T, cfTryCLng(vRestTime3_F, xintRestTime2_T)))
	xintRestTime3_T = CLng(cfIIf(vRestTime3_T = "", xintRestTime3_F, cfTryCLng(vRestTime3_T, xintRestTime3_F)))
	If xintRestTime3_T = 2400 Then
		xintRestTime3_T = 0
	End If
	xIdx = rCnt
	
	If xintWorkTime_F = xintWorkTime_T Then
		'エラーデータ：出勤時間＝退勤時間の場合（労働時間＝0）
		Call csOutputLogDebug("asSetShihutoTime_NewLogic(crw.asp)", "出勤時間＝退勤時間", apblnConst_DebugMode)
		Call asSetShihutofromTblShihutoToTbl(xintWorkTime_F, xintWorkTime_F, xIdx, rCnt)
		Exit Sub
	End If
	If xintWorkTime_F = xintRestTime1_F And xintRestTime1_T = xintRestTime2_F And xintRestTime2_T = xintRestTime3_F And xintRestTime3_T = xintWorkTime_T Then
		'エラーデータ：全て休憩時間の場合（労働時間＝0）
		Call csOutputLogDebug("asSetShihutoTime_NewLogic(crw.asp)", "全て休憩時間", apblnConst_DebugMode)
		Call asSetShihutofromTblShihutoToTbl(xintWorkTime_F, xintWorkTime_F, xIdx, rCnt)
		Exit Sub
	End If
	If xintRestTime1_F = 0 And xintWorkTime_F <> 0 Then
		xintRestTime1_F = 2400
	End If
	If xintRestTime2_F = 0 And xintRestTime1_T <> 0 Then
		xintRestTime2_F = 2400
	End If
	If xintRestTime3_F = 0 And xintRestTime2_T <> 0 Then
		xintRestTime3_F = 2400
	End If
	xTemp = 0
	xTemp = xTemp + cfIIf(xintWorkTime_F > xintRestTime1_F, 1, 0)
	xTemp = xTemp + cfIIf(xintRestTime1_F > xintRestTime1_T, 1, 0)
	xTemp = xTemp + cfIIf(xintRestTime1_T > xintRestTime2_F, 1, 0)
	xTemp = xTemp + cfIIf(xintRestTime2_F > xintRestTime2_T, 1, 0)
	xTemp = xTemp + cfIIf(xintRestTime2_T > xintRestTime3_F, 1, 0)
	xTemp = xTemp + cfIIf(xintRestTime3_F > xintRestTime3_T, 1, 0)
	xTemp = xTemp + cfIIf(xintRestTime3_T > xintWorkTime_T, 1, 0)
	If apblnConst_DebugMode Then
		Call csOutputLogDebug("asSetShihutoTime_NewLogic(crw.asp)", "xintWorkTime_F =" & xintWorkTime_F, apblnConst_DebugMode)
		Call csOutputLogDebug("asSetShihutoTime_NewLogic(crw.asp)", "xintRestTime1_F=" & xintRestTime1_F, apblnConst_DebugMode)
		Call csOutputLogDebug("asSetShihutoTime_NewLogic(crw.asp)", "xintRestTime1_T=" & xintRestTime1_T, apblnConst_DebugMode)
		Call csOutputLogDebug("asSetShihutoTime_NewLogic(crw.asp)", "xintRestTime2_F=" & xintRestTime2_F, apblnConst_DebugMode)
		Call csOutputLogDebug("asSetShihutoTime_NewLogic(crw.asp)", "xintRestTime2_T=" & xintRestTime2_T, apblnConst_DebugMode)
		Call csOutputLogDebug("asSetShihutoTime_NewLogic(crw.asp)", "xintRestTime3_F=" & xintRestTime3_F, apblnConst_DebugMode)
		Call csOutputLogDebug("asSetShihutoTime_NewLogic(crw.asp)", "xintRestTime3_T=" & xintRestTime3_T, apblnConst_DebugMode)
		Call csOutputLogDebug("asSetShihutoTime_NewLogic(crw.asp)", "xintWorkTime_T =" & xintWorkTime_T, apblnConst_DebugMode)
	End If
	
	If xintWorkTime_F < xintWorkTime_T Then
		'日またぎなし
		If xTemp > 0 Then
			'エラーデータ：途中で日またぎ
			Call csOutputLogDebug("asSetShihutoTime_NewLogic(crw.asp)", "途中で日またぎ", apblnConst_DebugMode)
			Call asSetShihutofromTblShihutoToTbl(xintWorkTime_F, xintWorkTime_F, xIdx, rCnt)
			Exit Sub
		End If
	Else
		'日またぎあり
		If xTemp > 1 Then
			'エラーデータ：日またぎ２回以上
			Call csOutputLogDebug("asSetShihutoTime_NewLogic(crw.asp)", "日またぎ２回以上", apblnConst_DebugMode)
			Call asSetShihutofromTblShihutoToTbl(xintWorkTime_F, xintWorkTime_F, xIdx, rCnt)
			Exit Sub
		End If
	End If
	
	'出勤時間～休憩1開始
	If xintWorkTime_F < xintRestTime1_F Then
		Call csOutputLogDebug("asSetShihutoTime_NewLogic(crw.asp)", "出勤時間～休憩1開始", apblnConst_DebugMode)
		Call asSetShihutofromTblShihutoToTbl(xintWorkTime_F, xintRestTime1_F, xIdx, rCnt)
	ElseIf xintWorkTime_F > xintRestTime1_F Then
		Call csOutputLogDebug("asSetShihutoTime_NewLogic(crw.asp)", "出勤時間～休憩1開始：日またぎ", apblnConst_DebugMode)
		Call asSetShihutofromTblShihutoToTbl(xintWorkTime_F, 2400, xIdx, rCnt)
		Call asSetShihutofromTblShihutoToTbl(0, xintRestTime1_F, xIdx, rCnt)
	End If
	
	'休憩1終了～休憩2開始
	If xintRestTime1_T < xintRestTime2_F Then
		Call csOutputLogDebug("asSetShihutoTime_NewLogic(crw.asp)", "休憩1終了～休憩2開始", apblnConst_DebugMode)
		Call asSetShihutofromTblShihutoToTbl(xintRestTime1_T, xintRestTime2_F, xIdx, rCnt)
	ElseIf xintRestTime1_T > xintRestTime2_F Then
		Call csOutputLogDebug("asSetShihutoTime_NewLogic(crw.asp)", "休憩1終了～休憩2開始：日またぎ", apblnConst_DebugMode)
		Call asSetShihutofromTblShihutoToTbl(xintRestTime1_T, 2400, xIdx, rCnt)
		Call asSetShihutofromTblShihutoToTbl(0, xintRestTime2_F, xIdx, rCnt)
	End If
	
	'休憩2終了～休憩3開始
	If xintRestTime2_T < xintRestTime3_F Then
		Call csOutputLogDebug("asSetShihutoTime_NewLogic(crw.asp)", "休憩2終了～休憩3開始", apblnConst_DebugMode)
		Call asSetShihutofromTblShihutoToTbl(xintRestTime2_T, xintRestTime3_F, xIdx, rCnt)
	ElseIf xintRestTime2_T > xintRestTime3_F Then
		Call csOutputLogDebug("asSetShihutoTime_NewLogic(crw.asp)", "休憩2終了～休憩3開始：日またぎ", apblnConst_DebugMode)
		Call asSetShihutofromTblShihutoToTbl(xintRestTime2_T, 2400, xIdx, rCnt)
		Call asSetShihutofromTblShihutoToTbl(0, xintRestTime3_F, xIdx, rCnt)
	End If
	
	'休憩3終了～退勤時間
	If xintRestTime3_T < xintWorkTime_T Then
		Call csOutputLogDebug("asSetShihutoTime_NewLogic(crw.asp)", "休憩3終了～退勤時間", apblnConst_DebugMode)
		Call asSetShihutofromTblShihutoToTbl(xintRestTime3_T, xintWorkTime_T, xIdx, rCnt)
	ElseIf xintRestTime3_T > xintWorkTime_T Then
		Call csOutputLogDebug("asSetShihutoTime_NewLogic(crw.asp)", "休憩3終了～退勤時間：日またぎ", apblnConst_DebugMode)
		Call asSetShihutofromTblShihutoToTbl(xintRestTime3_T, 2400, xIdx, rCnt)
		Call asSetShihutofromTblShihutoToTbl(0, xintWorkTime_T, xIdx, rCnt)
	End If
	
	If apblnConst_DebugMode Then
		Call csOutputLogDebug("asSetShihutoTime_NewLogic(crw.asp)", "rCnt=" & rCnt, apblnConst_DebugMode)
		For xIdx = 0 To UBound(apstrShihutofromTbl)
			If xIdx <= UBound(apstrShihutofromTbl) Then
				Call csOutputLogDebug("asSetShihutoTime_NewLogic(crw.asp)", "apstrShihutofromTbl(" & xIdx & ")=" & apstrShihutofromTbl(xIdx), apblnConst_DebugMode)
			End If
			If xIdx <= UBound(apstrShihutoToTbl) Then
				Call csOutputLogDebug("asSetShihutoTime_NewLogic(crw.asp)", "apstrShihutoToTbl  (" & xIdx & ")=" & apstrShihutoToTbl(xIdx), apblnConst_DebugMode)
			End If
		Next
	End If
	
End Sub


Sub asSetShihutofromTblShihutoToTbl(ByVal vintValue_F, ByVal vintValue_T, ByRef rIdx, ByRef rCnt)
'************************************************************************
'*  関数名      : Function asSetShihutofromTblShihutoToTbl()
'*  機能概要    : ｼﾌﾄ登録ﾃﾞｰﾀを一時配列「apstrShihutofromTbl」、「apstrShihutoToTbl」に挿入する
'*  引数        : ByVal vintValue_F : apstrShihutofromTblに設定する値 (IN) 
'*              : ByVal vintValue_T : apstrShihutoToTblに設定する値 (IN) 
'*              : ByRef rIdx        : 判定用インデックス (IN/OUT) 
'*              : ByRef rCnt        : 現在の配列Maxｲﾝﾃﾞｯｸｽ (IN/OUT) 
'*  備考        : 
'*  更新履歴    : : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'************************************************************************
	If rIdx > 0 Then
		rCnt = rCnt + 1
	End If
	Redim Preserve apstrShihutofromTbl(rCnt)
	Redim Preserve apstrShihutoToTbl(rCnt)
	apstrShihutofromTbl(rCnt) = Right("0000" & vintValue_F, 4)
	apstrShihutoToTbl(rCnt) = Right("0000" & vintValue_T, 4)
	rIdx = rIdx + 1
End Sub


function afSetShihutoDataToapstrInsData()
'************************************************************************
'*  関数名      : function afSetShihutoDataToapstrInsData()
'*  機能概要    : ｼﾌﾄ登録一時ﾃﾞｰﾀをapstrInsDataの配列にｾｯﾄする
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*              : Rev15.9.1 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
'ｼﾌﾄﾃﾞｰﾀ配列(apstrshihutoFromTbl())を 登録配列(apstrInsData())に挿入
Dim xShihutoDataIndex	'ｼﾌﾄ登録ﾃﾞｰﾀ配列ループのインデックス
Dim xShihutoDelIndex		'ｼﾌﾄ登録ﾃﾞｰﾀ使用しないインデックス配列ループのインデックス
Dim xShihutoDelFlg		'ｼﾌﾄ登録ﾃﾞｰﾀ使用しないインデックス可否
Dim xShihutoInsIndex	'ｼﾌﾄ登録ﾃﾞｰﾀ実数
Dim xKeisan1			'一時計算用
Dim xKeisan2			'一時計算用
Dim xKeisan3			'一時計算用
Dim xYoteiKei
Dim xIdx
	
	xShihutoInsIndex = 0
	xKeisan1 = 0
	xKeisan2 = 0
	xKeisan3 = 0
	xYoteiKei = 0
	If apblnConst_DebugMode Then
		For xIdx = 0 To UBound(apstrShihutoSortFromTbl)
			If xIdx <= UBound(apstrShihutoSortFromTbl) Then
				Call csOutputLogDebug("afSetShihutoDataToapstrInsData(crw.asp)", "apstrShihutoSortFromTbl(" & xIdx & ")=" & apstrShihutoSortFromTbl(xIdx), apblnConst_DebugMode)
			End If
			If xIdx <= UBound(apstrShihutoSortToTbl) Then
				Call csOutputLogDebug("afSetShihutoDataToapstrInsData(crw.asp)", "apstrShihutoSortToTbl  (" & xIdx & ")=" & apstrShihutoSortToTbl(xIdx), apblnConst_DebugMode)
			End If
		Next
	End If
	
	If apstrReqBudRet <> "0" Then
		For xShihutoDataIndex = 0 To Ubound(apstrShihutoSortFromTbl,1)
		'ｼﾌﾄ登録ﾃﾞｰﾀ並び替え後配列(不要なﾃﾞｰﾀは省いてある)ループ
			If xShihutoInsIndex < 9 Then
				apstrInsData(23 + xShihutoInsIndex*4,0) = apstrShihutoSortFromTbl(xShihutoDataIndex)
				apstrInsData(24 + xShihutoInsIndex*4,0) = apstrShihutoSortToTbl(xShihutoDataIndex)
				xShihutoInsIndex = xShihutoInsIndex + 1
				
				'実績時間集計
				xKeisan1 = CLng(right(apstrShihutoSortToTbl(xShihutoDataIndex),2)) - CLng(right(apstrShihutoSortFromTbl(xShihutoDataIndex),2))
				xKeisan2 = CLng(left(apstrShihutoSortToTbl(xShihutoDataIndex),2)) - CLng(left(apstrShihutoSortFromTbl(xShihutoDataIndex),2))
				If xKeisan1 < 0 Then
					xKeisan3 = 1
					xKeisan1 = 60 + xKeisan1
				Else
					xKeisan3 = 0
				end If
										
				xYoteiKei = xYoteiKei + ccur((CLng(xKeisan2 - xKeisan3) * 60 + xKeisan1) / 60) 
			Else
				apstrInsData(59,0) = 1	'ｼﾌﾄﾃﾞｰﾀ表示不可
			End If
		next
	Else
		For xShihutoDataIndex = 0 to Ubound(apstrshihutoFromTbl,1)
		'ｼﾌﾄ登録ﾃﾞｰﾀ配列ループ
			If xShihutoInsIndex < 9 Then
				xShihutoDelFlg = false
				If apstrShihutoDelTbl(0) <> "" Then
					For xShihutoDelIndex = 0 to Ubound(apstrShihutoDelTbl,1)
					'ｼﾌﾄﾃﾞｰﾀ使用しないｲﾝﾃﾞｯｸｽ確認
						If apstrShihutoDelTbl(xShihutoDelIndex) = xShihutoDataIndex Then
							xShihutoDelFlg = true
							'exit for
						End If
					Next
				End If
				If xShihutoDelFlg = false Then
				'ｼﾌﾄﾃﾞｰﾀ使用しないｲﾝﾃﾞｯｸｽでない場合登録
					apstrInsData(23 + xShihutoInsIndex*4,0) = apstrshihutoFromTbl(xShihutoDataIndex)
					apstrInsData(24 + xShihutoInsIndex*4,0) = apstrShihutoToTbl(xShihutoDataIndex)
					xShihutoInsIndex = xShihutoInsIndex + 1
					
					'実績時間集計
					xKeisan1 = CLng(right(cfNullToZero(apstrShihutoToTbl(xShihutoDataIndex)),2)) - CLng(right(cfNullToZero(apstrshihutoFromTbl(xShihutoDataIndex)),2))
					xKeisan2 = CLng(left(cfNullToZero(apstrShihutoToTbl(xShihutoDataIndex)),2)) - CLng(left(cfNullToZero(apstrshihutoFromTbl(xShihutoDataIndex)),2))
					If xKeisan1 < 0 Then
						xKeisan3 = 1
						xKeisan1 = 60 + xKeisan1
					Else
						xKeisan3 = 0
					End If
					
					xYoteiKei = xYoteiKei + CCur((CLng(xKeisan2 - xKeisan3) * 60 + xKeisan1) / 60) 			
				End If
			Else
				apstrInsData(59,0) = 1	'ｼﾌﾄﾃﾞｰﾀ表示不可
			End If
		Next
	End If
	
	apstrInsData(61,0) = xYoteiKei
	
End Function

Function afGetShihutoSortData()
'************************************************************************
'*  関数名      : function afGetShihutoSortData()
'*  機能概要    : 勤怠登録ﾃﾞｰﾀの並び替えを行う
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*              : Rev15.9.1 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xSortIndex		'勤怠登録一時ﾃﾞｰﾀ並び替え後のｲﾝﾃﾞｯｸｽ
Dim xZenTorokuFrom	'前配列ｾｯﾄﾃﾞｰﾀ(並び替え用)
Dim xIdx
Dim xIdx2
Dim xHikakuFrom		'比較From(並び替え用)
Dim xHikakuIndex
Dim xxIndex	
Dim xxShihutoDelIndex
Dim xxShihutoDelFlg

Dim xFlg			'true データ有、 false データ無 (全て削除時用)
	
	If apblnConst_DebugMode Then
		For xIdx = 0 To UBound(apstrShihutofromTbl)
			If xIdx <= UBound(apstrShihutofromTbl) Then
				Call csOutputLogDebug("afGetShihutoSortData(crw.asp)", "apstrShihutofromTbl(" & xIdx & ")=" & apstrShihutofromTbl(xIdx), apblnConst_DebugMode)
			End If
			If xIdx <= UBound(apstrShihutoToTbl) Then
				Call csOutputLogDebug("afGetShihutoSortData(crw.asp)", "apstrShihutoToTbl  (" & xIdx & ")=" & apstrShihutoToTbl(xIdx), apblnConst_DebugMode)
			End If
		Next
		
		For xIdx = 0 To UBound(apstrShihutoSortFromTbl)
			If xIdx <= UBound(apstrShihutoSortFromTbl) Then
				Call csOutputLogDebug("afGetShihutoSortData(crw.asp)", "apstrShihutoSortFromTbl(" & xIdx & ")=" & apstrShihutoSortFromTbl(xIdx), apblnConst_DebugMode)
			End If
			If xIdx <= UBound(apstrShihutoSortToTbl) Then
				Call csOutputLogDebug("afGetShihutoSortData(crw.asp)", "apstrShihutoSortToTbl  (" & xIdx & ")=" & apstrShihutoSortToTbl(xIdx), apblnConst_DebugMode)
			End If
		Next
	End If
	
	Redim apstrShihutoSortFromTbl(0)
	Redim apstrShihutoSortToTbl(0)
	xSortIndex = 0
	xZenTorokuFrom = -1
	xFlg = false
	'シフトデータに合わせ、To時間が2400のものをワークの実績出勤時間1に登録する
	For xIdx = 0 To Ubound(apstrShihutofromTbl,1)
		xxShihutoDelFlg = false
		If apstrShihutoDelTbl(0) <> "" Then
			For xxShihutoDelIndex = 0 To Ubound(apstrShihutoDelTbl,1)
			'勤怠ﾃﾞｰﾀ使用しないｲﾝﾃﾞｯｸｽ確認
				If CLng(apstrShihutoDelTbl(xxShihutoDelIndex)) = xIdx Then
					xxShihutoDelFlg = true
					Exit For
				End If
			Next
		End If
		If xxShihutoDelFlg = false Then
			xFlg = true
			If CLng(apstrShihutoToTbl(xIdx)) = 2400 Then
				apstrShihutoSortFromTbl(0) = apstrShihutofromTbl(xIdx)
				apstrShihutoSortToTbl(0) = apstrShihutoToTbl(xIdx)
				xSortIndex = xSortIndex +1
				Exit For
			End If
		End If
	Next
	
	'並び替え
	For xIdx = 0 To Ubound(apstrShihutofromTbl,1)
		xHikakuFrom = "9999"
		For xIdx2 = 0 To Ubound(apstrShihutofromTbl,1)
			xxShihutoDelFlg = false
			If apstrShihutoDelTbl(0) <> "" Then
				For xxShihutoDelIndex = 0 To Ubound(apstrShihutoDelTbl,1)
				'勤怠ﾃﾞｰﾀ使用しないｲﾝﾃﾞｯｸｽ確認
					If CLng(apstrShihutoDelTbl(xxShihutoDelIndex)) = xIdx2 Then
						xxShihutoDelFlg = true
						Exit For
					End If
				Next
			End If
			If xxShihutoDelFlg = false Then
				If (CLng(apstrShihutofromTbl(xIdx2)) < CLng(xHikakuFrom)) and (CLng(apstrShihutofromTbl(xIdx2)) > CLng(xZenTorokuFrom)) Then
					xHikakuFrom = apstrShihutofromTbl(xIdx2)
					xHikakuIndex = xIdx2
				End If
			End If
		Next
		If xFlg = true Then	'データがある場合(全て削除されている場合考慮)のみ
			If (apstrShihutoSortFromTbl(0) = "" or CLng(apstrShihutoSortFromTbl(0))) <> CLng(apstrShihutofromTbl(xHikakuIndex)) and CLng(apstrShihutofromTbl(xHikakuIndex)) > CLng(xZenTorokuFrom) Then
				Redim Preserve apstrShihutoSortFromTbl(xSortIndex)
				Redim Preserve apstrShihutoSortToTbl(xSortIndex)
				apstrShihutoSortFromTbl(xSortIndex) = apstrShihutofromTbl(xHikakuIndex)
				apstrShihutoSortToTbl(xSortIndex) = apstrShihutoToTbl(xHikakuIndex)
				xSortIndex = xSortIndex +1
				xZenTorokuFrom = apstrShihutofromTbl(xHikakuIndex)
			End If
		End If
	Next
	
	If Ubound(apstrShihutofromTbl,1) = 0 Then
		apstrShihutoSortFromTbl(0) = apstrShihutofromTbl(0)
		apstrShihutoSortToTbl(0) = apstrShihutoToTbl(0)
	End If
	
End Function
%>
<%
Function afDecimalOrSexagesimal(ByVal vDecimalTime, ByVal vTimeDisplayMethod)
'************************************************************************
'*  関数名　　    : Function afDecimalOrSexagesimal() 
'*  機能概要　    : 10進数または60進数に変換した値を取得
'*  引数　　　    : vData:変換する値
'*  引数　　　    : vTimeDisp:時間表示単位(IN)
'*  戻り値　　    : 10進数または60進数で変換された値
'*  備考　　　    :
'*  更新履歴　　  : Rev 15.9.7 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'************************************************************************
Dim xValue

    If vDecimalTime = "" Then
        afDecimalOrSexagesimal = ""
        Exit Function
    End If

    If CLng(vTimeDisplayMethod) = P_CON_JIKAN_HYOUKI_60 Then
        afDecimalOrSexagesimal = cfConvertDecimalToSexagesimal(vDecimalTime)
    Else
        afDecimalOrSexagesimal = FormatNumber(vDecimalTime,2,-1,0,-1)
    End If

End Function
%>
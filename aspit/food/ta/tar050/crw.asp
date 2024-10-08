<!-- crw.asp -->
<%
'************************************************************************
'*  ファイル名      : crw.asp
'*  機能概要        : レポート表示
'*  備考            :
'*  更新履歴　      :Rev 11.6.16 新規作成 by 佐藤
'*                  :Rev 13.1.22 直営/FC別の表示機能追加 by 井上
'*                  : Rev 14.10.21 includeファイルの変更  by 末永
'*                  : Rev 17.8.10 【保守対応】返品伝票をマイナスで計算するよう修正  by 末永
'*                　: Rev 24.9.11 V2A9-1027 売上報告書への人件費率追加（s-1314） by 吉田
'************************************************************************
%>
Response.Charset = "Shift_JIS"
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/fccommon.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->

<!--#INCLUDE FILE="crw_js.asp"-->
<!--#INCLUDE FILE="../../../food/common/multidevice.asp"-->
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>

<%

'ページ遷移時Wk抽出条件
Dim apstrSelectSysDate      'Wk作成日時
Dim apstrPgID				'TAR050;通常 TAR051;FCｼﾞｰ TAR052;FCｻﾞｰ TAR053;SVR

Dim apstrMeisaiData()       '明細表示用取得データ
Dim apintTenpoKbn			'店舗区分
Dim apstrSvrUserId          'ﾛｸﾞｲﾝﾕｰｻﾞｰID
Dim apstrSql                '明細取得用SQL
Dim apintWkCreate
Dim apHeaderDispFlg         '明細作成時、ヘッダ部分を表示するか否か
Dim apstrBaseDate			'基点日
Dim apintDispMode           '表示モード【1:検索実行 2:プレビュー】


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

Const COLNM_URI_Y				= "売上予算"
Const COLNM_URI_J				= "売上実績"
Const COLNM_URI_YOSANHI			= "売上予算比"
Const COLNM_HEIKIN				= "平均売上"
Const COLNM_ZEN_J				= "前年実績"
Const COLNM_URI_ZEN_H			= "売上前年比"
Const COLNM_KYAKUSU				= "客数"
Const COLNM_KYAKUTANKA			= "客単価"
Const COLNM_Y_RODOJIKAN			= "予定労働時間"
Const COLNM_J_RODOJIKAN			= "実労働時間"
Const COLNM_R_YOSANHI			= "労働予算比"
Const COLNM_Y_JINJIURI			= "予定人時売上"
Const COLNM_J_JINJIURI			= "実績人時売上"
Const COLNM_JINJIURI_YOSANHI	= "人時売上予算比"
Const COLNM_KAITENRITU			= "回転率"

Const COLNM_ZEN_KYAKUSU			= "前年客数"
Const COLNM_KYAKUSU_ZEN_H		= "客数前年比"
Const COLNM_JINKENHI			= "人件費"
Const COLNM_JINKENHIRITU        = "人件費率"
Const COLNM_ZEN_J_RODOJIKAN		= "前年実労働時間"
Const COLNM_RODOJIKANSAI		= "労働時間差異"
Const COLNM_SHIIRE				= "仕入"
Const COLNM_SHIIRERITU			= "仕入率"
Const COLNM_HYOJUNARARI			= "標準粗利"
Const COLNM_HYOJUNARARIRITU		= "標準粗利率"

Const COLNM_GOKEI				= "合計"
Const COLNM_K_GOKEI				= "企業合計"
Const COLNM_RUIKEI				= "累計"
Const COLNM_KIZON				= "既存"
Const COLNM_KIZON_RUIKEI		= "既存累計"
Const COLNM_ZENGOKEI			= "全合計"

'■ 変数宣言
Dim apintErrCd				'エラーコード
Dim aplngLogonKigyoCd		'ﾛｸﾞｵﾝ企業CD
Dim apstrSessionID			'SESSIONID
Dim apstrSysDate			'システム日付(帳票作成日付)
Dim apstrProcIdExtention	'処理IDの末尾(0:通常機能 1:FCｼﾞｰ機能 2:FCｻﾞｰ機能 3SVR機能)

'前画面入力値
Dim apintReqSort			'検索条件(1:地区別 2:業態別 3:店舗別 4:直営／ＦＣ別)

Dim apintReqJyoken			'出力条件(1:年度 2:月度 3:日)
Dim apintReqWeekDayJyoken	'出力条件(1:同日 2:同曜日)
Dim apintReqDateKikan		'出力条件(1:単日指定 2:範囲指定)

Dim apstrReqUriage			'表示金額(1:純売上(税込) 2:純売上(税抜) 3:総売上(税込)  4:総売上(税抜))

Dim apintReqSequence		'出力順(1:店舗順 2:金額順 3:客数順 4:客単価順)
Dim apintReqRuikei			'累計表示(1:有 0:無)
Dim apintReqKizon			'既存店合計(0:不要 1:店舗単位除外 2:日付単位除外)
Dim apintFormat				'出力ﾌｫｰﾏｯﾄ(0:No.1、1:No.2、2:No.3)
Dim apblnGenkaIncludeTax	'原価税込ﾌﾗｸﾞ(True:税込み False:税込みではない)
Dim apstrReqSelKigyoCd		'選択企業CD(0:選択無し その他:選択企業CD)
Dim apstrReqSelTenpoCd		'選択店舗CD(NOSELECT:選択なし、その他:選択店舗CDのCSV)

Dim apstrReqDateY_F			'選択対象年(From)
Dim apstrReqDateM_F			'選択対象月(From)
Dim apstrReqDateD_F			'選択対象日(From)

Dim apstrReqDateY_T			'選択対象年(To)
Dim apstrReqDateM_T			'選択対象月(To)
Dim apstrReqDateD_T			'選択対象日(To)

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
Dim apblnFlgDispFCGokei     'FC店計表示フラグ
Dim apblnFlgDispGokei		'合計表示フラグ
Dim apblnFlgExistTyokuei    '直営店有無フラグ
Dim apblnFlgExistFc         'FC店有無フラグ
Dim aplngFCKigyoCnt         'FC企業数
Dim apWk_DateF
Dim apWk_DateT
Dim apWk_RuiDateF
Dim apWk_RuiDateT
	
Dim apintZennenKbn			'前年実績表示ﾌﾗｸﾞ(0:非表示 1:表示)


	'----------------------------------------------
	'　ﾒｲﾝ処理
	'----------------------------------------------
	Call asMain

	'----------------------------------------------
	'　DB接続解除
	'----------------------------------------------
	Call cfCloseDatabase

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.16 新規作成 by 佐藤
'*            : Rev 13.1.22 直営/FC別の表示機能追加 by 井上
'*            : Rev 24.9.11 V2A9-1027 売上報告書への人件費率追加（s-1314） by 吉田
'************************************************************************
Dim xFlg			'データ有無ﾌﾗｸﾞ
Dim xIdx
Dim xSql
Dim xSqlFC
Dim xarrKigyoDataTbl()
Dim xintKigyoDataCnt
Dim xlngFCDataCnt
Dim xarrFCDataTbl()

	'----------------------------------------------
	'　セッションチェック
	'----------------------------------------------
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If

	'----------------------------------------------
	'　画面情報　取得
	'----------------------------------------------
	apintDispMode    = Request("dispMode")          '表示モード【1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ】
	apintWkCreate    = Request("wkCreateFlg")       'Wk作成ﾌﾗｸﾞ【0:作成しない 1:作成する】
	apstrSelectSysDate = Request("wkCreateDate")    'Wk作成日付

	
	'----------------------------------------------
	'　セッション/システム値を取得、変数初期化
	'----------------------------------------------
	aplngLogonKigyoCd     = CLng(Trim(CStr(Session("Wk_ComCd"))))
	apstrSessionID        = Session.SessionID
	apstrSysDate          = cfSetDatetime()
	apstrSvrUserId		  = Session("LogonId")			'ﾛｸﾞｲﾝﾕｰｻﾞｰID
	apblnFlgDispDateRange = True
	apblnFlgDispGokei     = False
	apWk_DateF            = ""
	apWk_DateT            = ""
	apWk_RuiDateF         = ""
	apWk_RuiDateT         = ""



	'----------------------------------------------
	'　前画面からの引継値を取得
	'----------------------------------------------	
	apintTenpoKbn	 = Request("tenpoKbn")			'店舗区分

	apstrProcIdExtention = Right(Trim(CStr(SESSION("PROCID"))), 1)			'処理IDの末尾(0:通常機能 1:FCｼﾞｰ機能 2:FCｻﾞｰ機能 3SVR機能)
	apstrPgID			 = Trim(CStr(SESSION("PROCID")))
	
	apintReqSort         = CInt(Trim(CStr(Request("rdoSort"))))				'1:地区別/2:業態別/3:店舗別/4:直営FC別
	
	apintReqJyoken       = CInt(Trim(CStr(Request("rdoDateJyoken"))))		'1:年度/2:月度/3:日(同日)
	apintReqWeekDayJyoken = CInt(Trim(CStr(Request("rdoWeekDayJyoken"))))	'1:同日/2:同曜日
	apintReqDateKikan	 = CInt(Trim(CStr(Request("rdoDateKikan"))))		'1:単日指定 2:範囲指定
	
	apintReqSequence     = CInt(Trim(CStr(Request("rdoSequence"))))			'1:店舗順/2:金額順/3:客数順/4:客単価順
	apstrReqUriage		 = CStr(CInt(Trim(CStr(Request("rdoUriage")))))		'表示金額(1:純売上(税込) 2:純売上(税抜) 3:総売上(税込)  4:総売上(税抜))

	
	apintReqRuikei       = CInt(Trim(CStr(Request("rdoRuikei"))))			'1:有/0:無
	apintReqKizon        = CInt(Trim(CStr(Request("rdoKizon"))))			'0:不要/1:店舗単位除外/2:日付単位除外
	apintFormat          = CInt(Trim(CStr(Request("rdoFormat"))))			'0:No.1/1:No.2/No.3
	apblnGenkaIncludeTax = Trim(CStr(Request("chkFormat"))) = "1"			'on:原価が税込
	apstrReqSelKigyoCd   = CStr(Request("selKigyoList"))					'選択企業CD
	apstrReqSelTenpoCd   = CStr(Request("selTenpoList"))					'選択店舗CD
	
	
	apstrReqDateY_F  = Request("TaisyoFrom_Year")
	apstrReqDateM_F  = Request("TaisyoFrom_Month")
	apstrReqDateD_F  = Request("TaisyoFrom_Day")
	
	
	if (apintReqDateKikan = 1) then
	'単日指定
		apstrReqDateY_T  = Request("TaisyoFrom_Year")
		apstrReqDateM_T  = Request("TaisyoFrom_Month")
		apstrReqDateD_T  = Request("TaisyoFrom_Day")
	else
	'範囲指定
		apstrReqDateY_T  = Request("TaisyoTo_Year")
		apstrReqDateM_T  = Request("TaisyoTo_Month")
		apstrReqDateD_T  = Request("TaisyoTo_Day")
	end if
	
	
	if (apstrReqSelTenpoCd ="0") or apintTenpoKbn <> 1 then
	'店舗選択なしまたは店舗ログインの場合は基点日は条件に入れない（閉店店舗も表示できるように）
		apstrBaseDate		= ""
	else
		apstrBaseDate		= Request("hidBaseDate")
	end if
	
	
	'企業選択無しの場合、合計表示ﾌﾗｸﾞを立てる
	If apstrReqSelKigyoCd = "0" Then
		apblnFlgDispGokei = True
	End If

	If (apstrReqSelTenpoCd <> "0") Then
		'本部ﾛｸﾞｲﾝ以外の場合、店舗選択ありの場合、総合計を出力しない
		apblnFlgDispGokei = False
	end if
	

	'累計表示フラグを設定
	apblnFlgDispRuikei = (apintReqRuikei = 1)
	
	
	if cstr(apstrSelectSysDate) <> "" then
		'引継時は引継日付を入れる
		apstrSysDate = apstrSelectSysDate
	end if
	
	
	apHeaderDispFlg = false							'明細ヘッダ非表示
	
	
	'----------------------------------------------
	'画面出力準備
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

	'----------------------------------------------
	'ＤＢ接続
	'----------------------------------------------
	if cfConnectDatabase = false then exit sub

	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,apstrSysDate)
	end if
	
	'本部ﾛｸﾞｲﾝ時、直営／FC別を指定時は直営、FC別の件数を取得する
	If apintReqSort = 4 Then
			
		xSqlFC = ""
		xSqlFC = xSqlFC & "SELECT 表示区分"
		xSqlFC = xSqlFC & "     , FC企業CD"
		xSqlFC = xSqlFC & "     , COUNT(*)"
		xSqlFC = xSqlFC & "  FROM ("
		'直営店
		xSqlFC = xSqlFC & "    SELECT 1 AS 表示区分"
		xSqlFC = xSqlFC & "         , M_店舗.店舗CD"
		xSqlFC = xSqlFC & "         , 0 AS FC企業CD"
		xSqlFC = xSqlFC & "      FROM M_店舗"
		xSqlFC = xSqlFC & "     INNER JOIN ("
		xSqlFC = xSqlFC &             cfGetSelectedTenpoSubQuery(apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrBaseDate, apstrReqSelKigyoCd, apstrReqSelTenpoCd)
		xSqlFC = xSqlFC & "                ) WK_選択店舗 "
		xSqlFC = xSqlFC & "        ON M_店舗.企業CD = WK_選択店舗.企業CD"
		xSqlFC = xSqlFC & "       AND M_店舗.店舗CD = WK_選択店舗.店舗CD"
		xSqlFC = xSqlFC & "     WHERE (M_店舗.真FC区分 = 0)"
		xSqlFC = xSqlFC & "        OR (M_店舗.真FC区分 = 1 AND M_店舗.FCｵｰﾅｰ企業CD = 0 AND M_店舗.FCｻﾞｰ企業CD <> 0)"
        'FC店
		xSqlFC = xSqlFC & "     UNION ALL"
		xSqlFC = xSqlFC & "    SELECT 2 AS 表示区分"
		xSqlFC = xSqlFC & "         , M_店舗.店舗CD"
		xSqlFC = xSqlFC & "         , M_店舗.FCｵｰﾅｰ企業CD AS FC企業CD"
		xSqlFC = xSqlFC & "      FROM M_店舗"
		xSqlFC = xSqlFC & "     INNER JOIN ("
		xSqlFC = xSqlFC &             cfGetSelectedTenpoSubQuery(apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrBaseDate, apstrReqSelKigyoCd, apstrReqSelTenpoCd)
		xSqlFC = xSqlFC & "                ) WK_選択店舗 "
		xSqlFC = xSqlFC & "        ON M_店舗.企業CD = WK_選択店舗.企業CD"
		xSqlFC = xSqlFC & "       AND M_店舗.店舗CD = WK_選択店舗.店舗CD"
		xSqlFC = xSqlFC & "     WHERE (M_店舗.真FC区分 = 1)"
		xSqlFC = xSqlFC & "       AND ((M_店舗.FCｵｰﾅｰ企業CD <> 0)"
		xSqlFC = xSqlFC & "        OR (M_店舗.FCｵｰﾅｰ企業CD = 0 and M_店舗.FCｻﾞｰ企業CD = 0))"
		xSqlFC = xSqlFC & "       ) WK_TBL"
		xSqlFC = xSqlFC & " GROUP BY 表示区分"
		xSqlFC = xSqlFC & "         ,FC企業CD"
		xSqlFC = xSqlFC & " ORDER BY 表示区分"
		
		'SQL実行
		Select Case cfMkArraySearchData(xSqlFC, xlngFCDataCnt, xarrFCDataTbl, False)	
			Case SQL_NG
				Call csOutputLogTxt(err.number, "asMain(crw.asp):" & err.Description & "【SQL】" & xSqlFC, "Error", apstrPgID)
				apintErrCd = 99
				call asErrorHTML(SQL_NG)
				Exit Sub
			Case SQL_DATA_NONE,SQL_DATA_DEL
				call asErrorHTML(SQL_DATA_NONE)
				Exit Sub
		End Select		

		'初期化
		apblnFlgExistTyokuei = False
		apblnFlgExistFc      = False
		aplngFCKigyoCnt      = 0
			
		'データ件数により表示判定
		For xIdx = 0 To xlngFCDataCnt - 1
				
			'直営店判定(直営店が存在する場合は1件目)
			If xarrFCDataTbl(0,0) = 1 Then
				If xarrFCDataTbl(2,0) = 0 Then
					apblnFlgExistTyokuei = false
				Else
					apblnFlgExistTyokuei = True
				End If
			Else
				apblnFlgExistTyokuei = false
			End If
				
			'FC店判定
			If xarrFCDataTbl(0,xIdx) = 2 Then
				If xarrFCDataTbl(2,xIdx) <> 0 Then
					apblnFlgExistFc = True
					aplngFCKigyoCnt = aplngFCKigyoCnt + 1
				End If
			End If
		Next

		'直営、FC店が共に存在する場合のみ総合計を表示
		If apblnFlgExistTyokuei = True and apblnFlgExistFc = True Then
			apblnFlgDispGokei = True
		Else
			apblnFlgDispGokei = False
		End If
			
		'FC企業が複数の場合のみFC店計を表示
		If aplngFCKigyoCnt > 1 Then
			apblnFlgDispFCGokei = True
		End If
		
	End If


	'Wk作成ﾌﾗｸﾞがONの場合のみWk作成処理を実施
	if cint(apintWkCreate) = 1 then
		
		xFlg = false
		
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

		xSql = xSql & " INNER JOIN ("
		xSql = xSql &   cfGetSelectedTenpoSubQuery(apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrBaseDate, apstrReqSelKigyoCd, apstrReqSelTenpoCd)
		xSql = xSql & " ) WK_選択店舗 "
		xSql = xSql & " ON "
		xSql = xSql & "  M_店舗.企業CD = WK_選択店舗.企業CD AND "
		xSql = xSql & "  M_店舗.店舗CD = WK_選択店舗.店舗CD "
		
		
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xintKigyoDataCnt, xarrKigyoDataTbl, False)	
			Case SQL_NG
				Call csOutputLogTxt(err.number, "asMain(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
				apintErrCd = 99
				call asErrorHTML(SQL_NG)
				Exit Sub
			Case SQL_DATA_NONE,SQL_DATA_DEL
				call asErrorHTML(SQL_DATA_NONE)
				Exit Sub
		End Select		
				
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
			
			'日付の範囲が異なる場合、ｴﾗｰﾒｯｾｰｼﾞを表示して終了
			If apintErrCd = 3 Then
				Call asErrorHTML(apintErrCd)
				Exit Sub
			End If
		
			'明細(店舗別)データの登録
			If Not afInsertMeisaiWorkData() Then
				Call asErrorHTML(apintErrCd)
				Exit Sub
			End If
		Next
		
		'----------------------------------------------
		'　ワークデータを更新
		'----------------------------------------------
		If Not afUpdateWorkData() Then
			Call asErrorHTML(apintErrCd)
			Exit Sub
		End If	

	end if
	

	'----------------------------------------------
	'　結果表示処理(1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ)分岐
	'----------------------------------------------
	if cint(apintDispMode) = 1 then
		'明細の検索部表示ﾌﾗｸﾞON
		apHeaderDispFlg = true
	end if
	
	
	'明細取得SQL作成 & 実行
	if Not (afCreateSQL) then exit sub

		
	if cint(apintDispMode) = 1 then
	'【1：明細表示】
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSysDate)
		end if
		
		'明細作成
		Call asMakeMeisaiHTML
	else
	'【2：帳票表示】
		
		if cint(apintWkCreate) = 0 then
			apstrLoopHeader = afDecode("hidDispHeader")
			apstrYoubi		= afDecode("hidDispYoubi")
			apintZennenKbn	= Request("hidZennenKbn")
			
			if (Request("hidFlgDispGokei")) then
				apblnFlgDispGokei = true
			else
				apblnFlgDispGokei = false
			end if		
			
			if (Request("hidFlgDispRuikei")) then
				apblnFlgDispRuikei = true
			else
				apblnFlgDispRuikei = false
			end if
		
		end if
	
		if Not(afOpenReportHTML) then exit sub
	end if
end sub
%>
<%
Sub asGetHiduke
'************************************************************************
'*  関数名      : Sub asGetHiduke()
'*  機能概要    : 対象日付・累積日付ｹﾞｯﾄ
'*  備考        :
'*  更新履歴	: Rev 11.6.16 新規作成 by 佐藤
'************************************************************************
	Dim xstrTemp
	Dim xFrom
	Dim xTo
	Dim xTemp
	Dim xWk_KessanM			'決算月
		
	apintZennenKbn = 1	'初期化
	
	Select Case apintReqJyoken
	Case 1	'【年度指定】
		
		'対象期間FROM/TO
		apstrLoopDateFrom = apstrReqDateY_F 
		apstrLoopDateTo   = apstrReqDateY_T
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
		If apstrLoopDateFrom = apstrLoopDateTo Then
			apstrLoopHeader = apstrLoopHeader & apstrLoopDateFrom & "年度　"
		Else
			'TOとFROMが同じ場合、"～"を表示しない
			apstrLoopHeader = apstrLoopHeader & apstrLoopDateFrom & "年度 ～ "
			apstrLoopHeader = apstrLoopHeader & apstrLoopDateTo   & "年度　　"
		End If
		
		If apblnFlgDispDateRange Then
			apstrLoopHeader = apstrLoopHeader & Left(xFrom,4) & "年" & Mid(xFrom,6,2) & "月" & Right(xFrom,2) & "日 ～ "
			apstrLoopHeader = apstrLoopHeader & Left(xTo,4)   & "年" & Mid(xTo,6,2)   & "月" & Right(xTo,2)   & "日"
		End If
			
		'累計表示無し
		apblnFlgDispRuikei = False
		
	Case 2	'【月度指定】
	
		'対象期間FROM/TO
		apstrLoopDateFrom = apstrReqDateY_F & "/" & apstrReqDateM_F
		apstrLoopDateTo   = apstrReqDateY_T   & "/" & apstrReqDateM_T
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
		If (apintLoopKessanM < CInt(apstrReqDateM_F)) Or (apintLoopKessanM = 12) Then
			apstrLoopRuikeiDateF = apstrReqDateY_F & "/" & xWk_KessanM
		Else
			apstrLoopRuikeiDateF = CStr(CInt(apstrReqDateY_F) - 1) & "/" & xWk_KessanM
		End If
			
		apstrLoopRuikeiDateT = apstrReqDateY_T & "/" & apstrReqDateM_T
			
		'対象日付が企業間で異なる場合、日付範囲を表示しない
		If apWk_DateF <> "" Then
			If apblnFlgDispDateRange Then
				apblnFlgDispDateRange = ((apWk_DateF = xFrom) And (apWk_DateT = xTo))
			End If
		End If
	
		'ヘッダ表示文字列を設定
		apstrLoopHeader = ""
		If apstrLoopDateFrom = apstrLoopDateTo Then
			apstrLoopHeader = apstrLoopHeader & Left(apstrLoopDateFrom,4) & "年" & Mid(apstrLoopDateFrom, 6, 2) & "月度　"
		Else
			apstrLoopHeader = apstrLoopHeader & Left(apstrLoopDateFrom,4) & "年" & Mid(apstrLoopDateFrom, 6, 2) & "月度 ～ "
			apstrLoopHeader = apstrLoopHeader & Left(apstrLoopDateTo,4)   & "年" & Mid(apstrLoopDateTo  , 6, 2) & "月度　　"
		End If
		
		If apblnFlgDispDateRange Then
			apstrLoopHeader = apstrLoopHeader & Left(xFrom,4) & "年" & Mid(xFrom,6,2) & "月" & Right(xFrom,2) & "日 ～ "
			apstrLoopHeader = apstrLoopHeader & Left(xTo,4)   & "年" & Mid(xTo,6,2)   & "月" & Right(xTo,2)   & "日"
		End If
	
	Case 3	'【日指定】
	
		'対象日FROM/TO
		apstrLoopDateFrom = apstrReqDateY_F & "/" & apstrReqDateM_F & "/" & apstrReqDateD_F
		apstrLoopDateTo   = apstrReqDateY_T   & "/" & apstrReqDateM_T   & "/" & apstrReqDateD_T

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
		
		apstrLoopRuikeiDateT = apstrReqDateY_T & "/" & apstrReqDateM_T & "/" & apstrReqDateD_T
			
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
			apintErrCd = 3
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
'*  機能概要    : 明細(店舗別)データ取得
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴	: Rev 11.6.16 新規作成 by 佐藤
'*              : Rev 13.1.22 直営/FC別の表示機能追加 by 井上
'*              : Rev 13.1.22 レスポンス改善 by 高木
'*              : Rev 17.8.10 【保守対応】返品伝票をマイナスで計算するよう修正  by 末永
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

Dim xDate_F
Dim xDate_T
	
	afInsertMeisaiWorkData = False
	
	
	
	'-------------------------------------------------
	' 店舗絞込み用のｻﾌﾞｸｴﾘを準備
	'-------------------------------------------------
	xSqlTenpo = ""
	xSqlTenpo = xSqlTenpo & " (SELECT M_店舗.* FROM M_店舗"
	xSqlTenpo = xSqlTenpo & " INNER JOIN ("
	xSqlTenpo = xSqlTenpo &   cfGetSelectedTenpoSubQuery(apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrBaseDate, apstrLoopKigyoCd, apstrReqSelTenpoCd)
	xSqlTenpo = xSqlTenpo & " ) WK_選択店舗 "
	xSqlTenpo = xSqlTenpo & " ON "
	xSqlTenpo = xSqlTenpo & "  M_店舗.企業CD = WK_選択店舗.企業CD AND "
	xSqlTenpo = xSqlTenpo & "  M_店舗.店舗CD = WK_選択店舗.店舗CD "	
	xSqlTenpo = xSqlTenpo & " ) M_店舗 "
	
	'-------------------------------------------------
	' 出力条件別に変数を設定
	'-------------------------------------------------
	Select Case apintReqJyoken
	Case 1 '【年度】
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
		
	Case 2 '【年月度】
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
		
	Case Else '【年月日】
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
	If (apstrReqUriage = "3") or (apstrReqUriage = "4") Then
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
			Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			apintErrCd = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = SQL_DATA_NONE
			Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):ｺﾝﾄﾛｰﾙﾏｽﾀ取得ｴﾗｰ【SQL】" & xSql, "Error", apstrPgID)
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
	Case 1'【地区別】
		xSql = xSql & "SELECT M_店舗.地区CD"	'0
		xSql = xSql & "     , M_地区.地区名称"	'1

	Case 2'【業態別】
		xSql = xSql & "SELECT M_店舗.業態CD"	'0
		xSql = xSql & "     , M_業態.業態名称"	'1

	Case 3'【店舗別】
		xSql = xSql & "SELECT 'NULL'"			'0
		xSql = xSql & "     , 'NULL'"			'1
	Case 4'【直営／ＦＣ別】
		xSql = xSql & "SELECT CASE WHEN (M_店舗.真FC区分 = 0)"
		xSql = xSql & "                 OR (M_店舗.真FC区分 = 1 AND M_店舗.FCｵｰﾅｰ企業CD = 0 AND M_店舗.FCｻﾞｰ企業CD <> 0) THEN 0"
		xSql = xSql & "            WHEN (M_店舗.真FC区分 = 1 AND M_店舗.FCｵｰﾅｰ企業CD <> 0) THEN M_店舗.FCｵｰﾅｰ企業CD"
		xSql = xSql & "            ELSE 999999999 END"         '0
		xSql = xSql & "     , CASE WHEN (M_店舗.真FC区分 = 0)"
		xSql = xSql & "                 OR (M_店舗.真FC区分 = 1 AND M_店舗.FCｵｰﾅｰ企業CD = 0 AND M_店舗.FCｻﾞｰ企業CD <> 0) THEN '直営店'"
		xSql = xSql & "            WHEN (M_店舗.真FC区分 = 1 AND M_店舗.FCｵｰﾅｰ企業CD <> 0) THEN ISNULL(M_企業.企業略称,'')"
		xSql = xSql & "            ELSE '企業設定なし' END"    '1	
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
	Case 1'【地区別】
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       M_地区"
		xSql = xSql & "    ON M_店舗.企業CD = M_地区.企業CD"
		xSql = xSql & "   AND M_店舗.地区CD = M_地区.地区CD"
	Case 2'【業態別】
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       M_業態"
		xSql = xSql & "    ON M_店舗.企業CD = M_業態.企業CD"
		xSql = xSql & "   AND M_店舗.業態CD = M_業態.業態CD"
	Case 4'【直営／ＦＣ別】
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_企業"
		xSql = xSql & "    ON M_店舗.FCｵｰﾅｰ企業CD = M_企業.企業CD"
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
	Case 1'【地区別】
		xSql = xSql & "       M_店舗.地区CD, M_店舗.店舗CD"
	Case 2'【業態別】
		xSql = xSql & "       M_店舗.業態CD, M_店舗.店舗CD"
	Case 3'【店舗別】
		xSql = xSql & "       M_店舗.店舗CD"
	Case 4'【直営／ＦＣ別】
		xSql = xSql & "       M_店舗.FCｵｰﾅｰ企業CD, M_店舗.店舗CD"
	End Select
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xarrTenpoDataTbl, False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		apintErrCd = SQL_NG
		Exit Function
	Case SQL_DATA_NONE
		apintErrCd = SQL_DATA_NONE
		exit Function
	End Select
	
	
	
	'-------------------------------------------------
	' 確保した配列に実績値をセットする
	'-------------------------------------------------
	
	'*-------------------------------------------------*
	'    売上予算Fから取得 - 【売上予算】
	'*-------------------------------------------------*
	
	xSql = ""
	xSql = xSql & "SELECT WK_売上.店舗CD"
	xSql = xSql & "     , SUM(金額)"
'-- ◆ﾚｽﾎﾟﾝｽ改善	
	xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("A_" & xSqlTable & "売上予算F", xstrDateFrom, xstrDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
	xSql = xSql & "  ) AS WK_売上"
''	xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("A_" & xSqlTable & "売上予算F", xstrDateFrom, xstrDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
''	xSql = xSql & "  ) AS WK_売上"
''	xSql = xSql & " INNER JOIN"
''	xSql = xSql & "       " & xSqlTenpo
''	xSql = xSql & "    ON M_店舗.企業CD = WK_売上.企業CD"
''	xSql = xSql & "   AND M_店舗.店舗CD = WK_売上.店舗CD"
	xSql = xSql & " WHERE " & xSqlItem & " BETWEEN '" & xstrDateFrom & "' AND '" & xstrDateTo & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       WK_売上.企業CD, WK_売上.店舗CD"
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		apintErrCd = SQL_NG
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

	'*-------------------------------------------------*
	'    既存売上予算
	'*-------------------------------------------------*
	'2:日付単位除外の場合
	If apintReqKizon = 2 Then
	
		'前年対比を同一期間で行う場合
		For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
			If CStr(xarrTenpoDataTbl(P_IDX_NEW_FLG, xTenpoLoop)) = "1" Then
				xSql = ""
				xSql = "SELECT 店舗CD,SUM(金額) "
				xSql = xSql & " FROM " & cfGetJissekiDataSubQuery("A_日別売上予算F", xstrWorkDateFrom, xstrWorkDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "" ,false)
				xSql = xSql & " WHERE 企業CD = " & apstrLoopKigyoCd 
				xSql = xSql & " AND 店舗CD = " & xarrTenpoDataTbl(P_IDX_TENPO_CD,xTenpoLoop) 
				xSql = xSql & " AND 売上日 >= '" & xstrWorkDateFrom & "'"
				xSql = xSql & " AND 売上日 <= '" & xstrWorkDateTo & "'"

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
					Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
					apintErrCd = SQL_NG
					Exit Function
				Case SQL_DATA_NONE
				Case SQL_SUCCESS
					xarrTenpoDataTbl(P_IDX_K_URI_Y,xTenpoLoop) = xTempTbl(1,0)	'既存売上予算
				End Select	
			End If
		Next
	End If
	
	
	'*--------------------------------------------------------------*
	'    売上Fから取得 - 【売上実績, 客数, 件数, 標準粗利(計算準備)】
	'*--------------------------------------------------------------*
	xSql = ""
	xSql = xSql & "SELECT WK_売上.店舗CD"
	xSql = xSql & "     , SUM(" & xSqlUriage & ")"
	xSql = xSql & "     , SUM(客数)"
		
	If apintReqJyoken = 3 Then
		xSql = xSql & "     , COUNT(*)"
	Else
		xSql = xSql & "     , SUM(売上件数)"
	End If
	
	xSql = xSql & "     , SUM(消費税)"
	xSql = xSql & "     , SUM(値割引税)"
	
'-- ◆ﾚｽﾎﾟﾝｽ改善	
	xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("A_" & xSqlTable & "売上F", xstrDateFrom, xstrDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
	xSql = xSql & "  ) AS WK_売上"
''	xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("A_" & xSqlTable & "売上F", xstrDateFrom, xstrDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
''	xSql = xSql & "  ) AS WK_売上"
''	xSql = xSql & " INNER JOIN"
''	xSql = xSql & "       " & xSqlTenpo
''	xSql = xSql & "    ON M_店舗.企業CD = WK_売上.企業CD"
''	xSql = xSql & "   AND M_店舗.店舗CD = WK_売上.店舗CD"
	xSql = xSql & " WHERE " & xSqlItem & " BETWEEN '" & xstrDateFrom & "' AND '" & xstrDateTo & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       WK_売上.企業CD, WK_売上.店舗CD"

	
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		apintErrCd = SQL_NG
		Exit Function
	Case SQL_DATA_NONE
	Case SQL_SUCCESS
		For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
			For xCol = 0 To UBound(xTempTbl, 2)
				If CStr(xarrTenpoDataTbl(P_IDX_TENPO_CD, xTenpoLoop)) = CStr(xTempTbl(0, xCol)) Then
					
					'税込みの場合は消費税を足す
					select case cint(apstrReqUriage)
					case 1	'1:純売上(税込)
						xarrTenpoDataTbl(P_IDX_URI_J, xTenpoLoop) = CCur(xTempTbl(1, xCol)) + CCur(xTempTbl(4, xCol))	'売上実績 + 消費税
					case 3	'3:総売上(税込)
						xarrTenpoDataTbl(P_IDX_URI_J, xTenpoLoop) = CCur(xTempTbl(1, xCol)) + CCur(xTempTbl(4, xCol)) + CCur(xTempTbl(5, xCol))	'売上実績 + 消費税 + 値割引税
					case else '2:純売上(税抜) 、4:総売上(税抜)
						xarrTenpoDataTbl(P_IDX_URI_J, xTenpoLoop) = xTempTbl(1, xCol)			'売上実績
					end select
					
					xarrTenpoDataTbl(P_IDX_ARARI, xTenpoLoop) = xTempTbl(1, xCol)			'標準粗利(計算準備)
					xarrTenpoDataTbl(P_IDX_KYAKU, xTenpoLoop) = xTempTbl(2, xCol)			'客数
					xarrTenpoDataTbl(P_IDX_KENSU, xTenpoLoop) = CCur(xTempTbl(3, xCol))		'件数
				End If
			Next
		Next
	End Select
	


	'*-------------------------------------------------*
	'    既存売上実績
	'*-------------------------------------------------*
	'2:日付単位除外の場合
	If apintReqKizon = 2 Then
		For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
			If CStr(xarrTenpoDataTbl(P_IDX_NEW_FLG, xTenpoLoop)) = "1" Then
			
				xSql = "SELECT 店舗CD,SUM(" & xSqlUriage & "),SUM(客数),COUNT(*), SUM(消費税), SUM(値割引税) "
				xSql = xSql & "  FROM " & cfGetJissekiDataSubQuery("A_日別売上F", xstrWorkDateFrom, xstrWorkDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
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
					Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
					apintErrCd = SQL_NG
					Exit Function
				Case SQL_DATA_NONE
				Case SQL_SUCCESS
				
					'税込みの場合は消費税を足す
					select case cint(apstrReqUriage)
					case 1	'1:純売上(税込)
						xarrTenpoDataTbl(P_IDX_K_URI_J, xTenpoLoop) = CCur(xTempTbl(1, 0)) + CCur(xTempTbl(4, 0))	'既存売上実績 + 消費税
					case 3	'3:総売上(税込)
						xarrTenpoDataTbl(P_IDX_K_URI_J, xTenpoLoop) = CCur(xTempTbl(1, 0)) + CCur(xTempTbl(4, 0)) + CCur(xTempTbl(5, 0))	'既存売上実績 + 消費税 + 値割引税
					case else'2:純売上(税抜) 、4:総売上(税抜)
						xarrTenpoDataTbl(P_IDX_K_URI_J, xTenpoLoop) = xTempTbl(1, 0)			'既存売上実績
					end select
										
							
					
					xarrTenpoDataTbl(P_IDX_K_ARARI, xTenpoLoop) = xTempTbl(1, 0)	'既存標準粗利(計算準備)
					xarrTenpoDataTbl(P_IDX_K_KAYKU, xTenpoLoop) = xTempTbl(2, 0)	'既存客数
					xarrTenpoDataTbl(P_IDX_K_KENSU, xTenpoLoop) = xTempTbl(3, 0)	'既存件数
				End Select
			End If
		Next
	End If
	
	'*-------------------------------------------------*
	'    売上Fから取得(前年分) - 【前年実績, 前年客数】
	'*-------------------------------------------------*
	xSql = ""
	xSql = xSql & "SELECT WK_売上.店舗CD"
	xSql = xSql & "     , SUM(" & xSqlUriage & ")"
	xSql = xSql & "     , SUM(客数)"
	xSql = xSql & "     , SUM(消費税)"
	xSql = xSql & "     , SUM(値割引税)"

'-- ◆ﾚｽﾎﾟﾝｽ改善	
	xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("A_" & xSqlTable & "売上F", xstrZenJskDateFrom, xstrZenJskDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
	xSql = xSql & "  ) AS WK_売上"
''	xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("A_" & xSqlTable & "売上F", xstrZenJskDateFrom, xstrZenJskDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
''	xSql = xSql & "  ) AS WK_売上"
''	xSql = xSql & " INNER JOIN"
''	xSql = xSql & "       " & xSqlTenpo
''	xSql = xSql & "    ON M_店舗.企業CD = WK_売上.企業CD"
''	xSql = xSql & "   AND M_店舗.店舗CD = WK_売上.店舗CD"
	xSql = xSql & " WHERE " & xSqlItem & " BETWEEN '" & xstrZenJskDateFrom & "' AND '" & xstrZenJskDateTo & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       WK_売上.企業CD, WK_売上.店舗CD"

	
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		apintErrCd = SQL_NG
		Exit Function
	Case SQL_DATA_NONE
	Case SQL_SUCCESS
		For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
			For xCol = 0 To UBound(xTempTbl, 2)
				If CStr(xarrTenpoDataTbl(P_IDX_TENPO_CD, xTenpoLoop)) = CStr(xTempTbl(0, xCol)) Then
					
					'税込みの場合は消費税を足す
					select case cint(apstrReqUriage)
					case 1	'1:純売上(税込)
						xarrTenpoDataTbl(P_IDX_ZEN_URI_J, xTenpoLoop) = CCur(xTempTbl(1, xCol)) + CCur(xTempTbl(3, xCol))	'前年実績 + 消費税
					case 3	'3:総売上(税込)
						xarrTenpoDataTbl(P_IDX_ZEN_URI_J, xTenpoLoop) = CCur(xTempTbl(1, xCol)) + CCur(xTempTbl(3, xCol)) + CCur(xTempTbl(4, xCol))	'前年実績 + 消費税 + 値割引税
					case else'2:純売上(税抜) 、4:総売上(税抜)
						xarrTenpoDataTbl(P_IDX_ZEN_URI_J, xTenpoLoop) = xTempTbl(1, xCol)			'前年実績
					end select					
					
					xarrTenpoDataTbl(P_IDX_ZEN_KYAKU, xTenpoLoop) = xTempTbl(2, xCol)	'前年客数
				End If
			Next
		Next
	End Select	
	

	'*-------------------------------------------------*
	'    既存前年実績
	'*-------------------------------------------------*

	'2:日付単位除外の場合
	If apintReqKizon = 2 Then
		For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
			If CStr(xarrTenpoDataTbl(P_IDX_NEW_FLG, xTenpoLoop)) = "1" Then
	
				xSql = "SELECT 店舗CD,SUM(" & xSqlUriage & "), SUM(客数), SUM(消費税), SUM(値割引税) "
				xSql = xSql & "  FROM " & cfGetJissekiDataSubQuery("A_日別売上F", afSetDate(xstrWorkDateFrom,-1), afSetDate(xstrWorkDateTo,-1), apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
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
					Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
					apintErrCd = SQL_NG
					Exit Function
				Case SQL_DATA_NONE
				Case SQL_SUCCESS
					
					'税込みの場合は消費税を足す
					select case cint(apstrReqUriage)
					case 1	'1:純売上(税込)
						xarrTenpoDataTbl(P_IDX_K_ZEN_URI_J, xTenpoLoop) = CCur(xTempTbl(1, 0)) + CCur(xTempTbl(3, 0))	'既存前年実績 + 消費税
					case 3	'3:総売上(税込)
						xarrTenpoDataTbl(P_IDX_K_ZEN_URI_J, xTenpoLoop) = CCur(xTempTbl(1, 0)) + CCur(xTempTbl(3, 0)) + CCur(xTempTbl(4, 0))	'既存前年実績 + 消費税 + 値割引税
					case else'2:純売上(税抜) 、4:総売上(税抜)
						xarrTenpoDataTbl(P_IDX_K_ZEN_URI_J, xTenpoLoop) = xTempTbl(1, 0)					'既存前年実績
					end select					
						
					xarrTenpoDataTbl(P_IDX_K_ZEN_KYAKU,xTenpoLoop) = xTempTbl(2,0)	'既存前年客数
				End Select
			End If
		Next
	End If


	'*-------------------------------------------------*
	'    仕入伝票HFから取得 - 【仕入】
	'*-------------------------------------------------*	
	'仕入伝票HFから取得 - 【仕入】
	xSql = ""
	xSql = xSql & "SELECT S_仕入伝票HF.店舗CD"
	xSql = xSql & "     , SUM(CASE WHEN 伝票区分 = 1 THEN -1 ELSE 1 END * 店舗伝票合計金額)"
'-- ◆ﾚｽﾎﾟﾝｽ改善	
	xSql = xSql & "  FROM " & cfGetJissekiDataSubQuery("S_仕入伝票HF", xstrWorkDateFrom, xstrWorkDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
''	xSql = xSql & "  FROM " & cfGetJissekiDataSubQuery("S_仕入伝票HF", xstrWorkDateFrom, xstrWorkDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
''	xSql = xSql & " INNER JOIN"
''	xSql = xSql & "       " & xSqlTenpo
''	xSql = xSql & "    ON M_店舗.企業CD = S_仕入伝票HF.企業CD"
''	xSql = xSql & "   AND M_店舗.店舗CD = S_仕入伝票HF.店舗CD"
	xSql = xSql & " WHERE 精算仕入日 BETWEEN '" & xstrWorkDateFrom & "' AND '" & xstrWorkDateTo & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       S_仕入伝票HF.企業CD, S_仕入伝票HF.店舗CD"

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPgID)
		apintErrCd = SQL_NG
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


	'*-------------------------------------------------*
	'    既存仕入
	'*-------------------------------------------------*	
	
	'2:日付単位除外の場合
	If apintReqKizon = 2 Then
		For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
			If CStr(xarrTenpoDataTbl(P_IDX_NEW_FLG, xTenpoLoop)) = "1" Then
		
				xSql = "SELECT 店舗CD,SUM(CASE WHEN 伝票区分 = 1 THEN -1 ELSE 1 END * 店舗伝票合計金額) "
				xSql = xSql & "  FROM " & cfGetJissekiDataSubQuery("S_仕入伝票HF", xstrWorkDateFrom, xstrWorkDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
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
					Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
					apintErrCd = SQL_NG
					Exit Function
				Case SQL_DATA_NONE
				Case SQL_SUCCESS
					xarrTenpoDataTbl(P_IDX_K_SIIRE, xTenpoLoop) = xTempTbl(1, 0)	'既存仕入
				End Select
			End If
		Next
	End If
	
	
	'*-------------------------------------------------*
	'    日別ﾒﾆｭｰFから取得 - 【標準粗利】
	'*-------------------------------------------------*	
	xSqlTemp = ""
	
	If (apintReqJyoken = 3) Then

		xSqlTemp = xSqlTemp & "("
		xSqlTemp = xSqlTemp & "SELECT A_日別ﾒﾆｭｰF.企業CD, A_日別ﾒﾆｭｰF.店舗CD, A_日別ﾒﾆｭｰF.売上日, A_日別ﾒﾆｭｰF.売上日 AS 消費税判断日, SUM(原価金額) AS 原価金額"
		
'-- ◆ﾚｽﾎﾟﾝｽ改善	
		xSqlTemp = xSqlTemp & "  FROM " & cfGetJissekiDataSubQuery("A_日別ﾒﾆｭｰF", xstrDateFrom, xstrDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
''		xSqlTemp = xSqlTemp & "  FROM " & cfGetJissekiDataSubQuery("A_日別ﾒﾆｭｰF", xstrDateFrom, xstrDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
''		xSqlTemp = xSqlTemp & " INNER JOIN"
''		xSqlTemp = xSqlTemp & "       " & xSqlTenpo
''		xSqlTemp = xSqlTemp & "    ON M_店舗.企業CD = A_日別ﾒﾆｭｰF.企業CD"
''		xSqlTemp = xSqlTemp & "   AND M_店舗.店舗CD = A_日別ﾒﾆｭｰF.店舗CD"
		xSqlTemp = xSqlTemp & " WHERE 売上日 BETWEEN '" & xstrDateFrom & "' AND '" & xstrDateTo & "'"
		xSqlTemp = xSqlTemp & " GROUP BY"
		xSqlTemp = xSqlTemp & "       A_日別ﾒﾆｭｰF.企業CD, A_日別ﾒﾆｭｰF.店舗CD, A_日別ﾒﾆｭｰF.売上日"
		xSqlTemp = xSqlTemp & ")"
		
	Else
		
		xSqlTemp = xSqlTemp & "("
		xSqlTemp = xSqlTemp & "SELECT A_月別ﾒﾆｭｰF.企業CD, A_月別ﾒﾆｭｰF.店舗CD, A_月別ﾒﾆｭｰF.売上年月, A_月別ﾒﾆｭｰF.売上年月 + '/01' AS 消費税判断日, SUM(原価金額) AS 原価金額"
		
'-- ◆ﾚｽﾎﾟﾝｽ改善	
		xSqlTemp = xSqlTemp & "  FROM " & cfGetJissekiDataSubQuery("A_月別ﾒﾆｭｰF", xstrDateFrom, xstrDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
''		xSqlTemp = xSqlTemp & "  FROM " & cfGetJissekiDataSubQuery("A_月別ﾒﾆｭｰF", xstrDateFrom, xstrDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
''		xSqlTemp = xSqlTemp & " INNER JOIN"
''		xSqlTemp = xSqlTemp & "       " & xSqlTenpo
''		xSqlTemp = xSqlTemp & "    ON M_店舗.企業CD = A_月別ﾒﾆｭｰF.企業CD"
''		xSqlTemp = xSqlTemp & "   AND M_店舗.店舗CD = A_月別ﾒﾆｭｰF.店舗CD"
		xSqlTemp = xSqlTemp & " WHERE 売上年月 BETWEEN '" & xstrDateFrom & "' AND '" & xstrDateTo & "'"
		xSqlTemp = xSqlTemp & " GROUP BY"
		xSqlTemp = xSqlTemp & "       A_月別ﾒﾆｭｰF.企業CD, A_月別ﾒﾆｭｰF.店舗CD, A_月別ﾒﾆｭｰF.売上年月"
		xSqlTemp = xSqlTemp & ")"

	End If
	
	xSql = ""
	
	If Not apblnGenkaIncludeTax Then
	'チェックなし
		'原価が税込みではない場合
		xSql = xSql & "SELECT WK_ﾒﾆｭｰ.店舗CD"
		xSql = xSql & "     , SUM(IsNull(原価金額,0))"
		xSql = xSql & "  FROM " & xSqlTemp & " WK_ﾒﾆｭｰ"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD"
	Else
	'チェックあり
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
		Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		apintErrCd = SQL_NG
		Exit Function
	Case SQL_DATA_NONE
	Case SQL_SUCCESS
		For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
			For xCol = 0 To UBound(xTempTbl, 2)
				If CStr(xarrTenpoDataTbl(P_IDX_TENPO_CD, xTenpoLoop)) = CStr(xTempTbl(0, xCol)) Then
					xarrTenpoDataTbl(P_IDX_ARARI, xTenpoLoop) = CCur(xarrTenpoDataTbl(P_IDX_ARARI, xTenpoLoop)) - CCur(xTempTbl(1, xCol))	'標準粗利
				End If
			Next
		Next
	End Select
	
	'2:日付単位除外の場合
	If apintReqKizon = 2 Then
		For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
			If CStr(xarrTenpoDataTbl(P_IDX_NEW_FLG, xTenpoLoop)) = "1" Then
				xSqlTemp = ""
				xSqlTemp = xSqlTemp & "("
				xSqlTemp = xSqlTemp & "SELECT 企業CD, 店舗CD, 売上日, 消費税判断日, 原価金額"
				xSqlTemp = xSqlTemp & "  FROM (SELECT A_日別ﾒﾆｭｰF.企業CD, A_日別ﾒﾆｭｰF.店舗CD, A_日別ﾒﾆｭｰF.売上日, A_日別ﾒﾆｭｰF.売上日 AS 消費税判断日, SUM(原価金額) AS 原価金額"
				
				xSqlTemp = xSqlTemp & "  FROM " & cfGetJissekiDataSubQuery("A_日別ﾒﾆｭｰF", xstrDateFrom, xstrDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
				xSqlTemp = xSqlTemp & "         WHERE 企業CD = " & apstrLoopKigyoCd
				xSqlTemp = xSqlTemp & "           AND 店舗CD = " & xarrTenpoDataTbl(P_IDX_TENPO_CD,xTenpoLoop) 
				xSqlTemp = xSqlTemp & "           AND 売上日 BETWEEN '" & xstrDateFrom & "' AND '" & xstrDateTo & "'"
				xSqlTemp = xSqlTemp & "         GROUP BY"
				xSqlTemp = xSqlTemp & "               A_日別ﾒﾆｭｰF.企業CD, A_日別ﾒﾆｭｰF.店舗CD, A_日別ﾒﾆｭｰF.売上日"
				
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
					Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
					apintErrCd = SQL_NG
					Exit Function
				Case SQL_DATA_NONE
				Case SQL_SUCCESS
					xarrTenpoDataTbl(P_IDX_K_ARARI, xTenpoLoop) = CCur(xarrTenpoDataTbl(P_IDX_K_ARARI, xTenpoLoop)) - CCur(xTempTbl(1, 0))	'既存標準粗利
				End Select
			End If
		Next
	End If
	
	'*-------------------------------------------------*
	'    勤怠予定を取得 - 【予定労働時間】
	'*-------------------------------------------------*	
	xSql = ""
	xSql = xSql & "SELECT WK_勤怠.店舗CD"
	
	If apintLoopKintaiKbn = 1 Then
		xSql = xSql & "     , SUM(労働時間)"

'-- ◆ﾚｽﾎﾟﾝｽ改善	
''		xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("E_人員配置F", xstrWorkDateFrom, xstrWorkDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
		xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("E_人員配置F", xstrWorkDateFrom, xstrWorkDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
		xSql = xSql & "  ) WK_勤怠 "
	Else
		xSql = xSql & "     , SUM(社員H+PAH)"
'-- ◆ﾚｽﾎﾟﾝｽ改善	
''		xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("B_勤怠予定ﾃﾞｰﾀ", xstrWorkDateFrom, xstrWorkDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
		xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("B_勤怠予定ﾃﾞｰﾀ", xstrWorkDateFrom, xstrWorkDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
		xSql = xSql & "  ) WK_勤怠 "
	End If
'-- ◆ﾚｽﾎﾟﾝｽ改善	
''	xSql = xSql & " INNER JOIN"
''	xSql = xSql & "       " & xSqlTenpo
''	xSql = xSql & "    ON M_店舗.企業CD = WK_勤怠.企業CD"
''	xSql = xSql & "   AND M_店舗.店舗CD = WK_勤怠.店舗CD"
	xSql = xSql & " WHERE 年月日 BETWEEN '" & xstrWorkDateFrom & "' AND '" & xstrWorkDateTo & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       WK_勤怠.企業CD, WK_勤怠.店舗CD"

	
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		apintErrCd = SQL_NG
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
	
	'2:日付単位除外の場合
	If apintReqKizon = 2 Then
		For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
			If CStr(xarrTenpoDataTbl(P_IDX_NEW_FLG, xTenpoLoop)) = "1" Then
				If apintLoopKintaiKbn = 1 Then
'-- ◆ﾚｽﾎﾟﾝｽ改善	
					xSql = "SELECT WK_勤怠.店舗CD,SUM(労働時間) "
					xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("E_人員配置F", xstrWorkDateFrom, xstrWorkDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
					xSql = xSql & "  ) WK_勤怠 "
''					xSql = "SELECT M_店舗.店舗CD,SUM(労働時間) "
''					xSql = xSql & "  FROM " & cfGetJissekiDataSubQuery("E_人員配置F", xstrWorkDateFrom, xstrWorkDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
''					xSql = xSql & " INNER JOIN " & xSqlTenpo
''					xSql = xSql & "  ON M_店舗.企業CD = E_人員配置F.企業CD"
''					xSql = xSql & " AND M_店舗.店舗CD = E_人員配置F.店舗CD"

				Else
'-- ◆ﾚｽﾎﾟﾝｽ改善	
					xSql = "SELECT WK_勤怠.店舗CD,SUM(社員H+PAH) "
					xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("B_勤怠予定ﾃﾞｰﾀ", xstrWorkDateFrom, xstrWorkDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
					xSql = xSql & "  ) WK_勤怠 "
''					xSql = "SELECT M_店舗.店舗CD,SUM(社員H+PAH) "
''					xSql = xSql & "  FROM " & cfGetJissekiDataSubQuery("B_勤怠予定ﾃﾞｰﾀ", xstrWorkDateFrom, xstrWorkDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
''					xSql = xSql & " INNER JOIN " & xSqlTenpo
''					xSql = xSql & "  ON M_店舗.企業CD = B_勤怠予定ﾃﾞｰﾀ.企業CD"
''					xSql = xSql & " AND M_店舗.店舗CD = B_勤怠予定ﾃﾞｰﾀ.店舗CD"

				End If
'-- ◆ﾚｽﾎﾟﾝｽ改善	
''				xSql = xSql & " WHERE M_店舗.企業CD = " & apstrLoopKigyoCd 
				xSql = xSql & " WHERE WK_勤怠.企業CD = " & apstrLoopKigyoCd 
				xSql = xSql & "   AND 年月日 >= '" & xstrWorkDateFrom & "'"
				xSql = xSql & "   AND 年月日 <= '" & xstrWorkDateTo & "'"
				
				If Not (xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_START_DATE, xTenpoLoop))) Then
					xSql = xSql & " AND 年月日 >= '" & afSetDate(xarrTenpoDataTbl(P_IDX_START_DATE,xTenpoLoop),1) & "' "
				End If
				
				If Not (xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop) = "" Or IsNull(xarrTenpoDataTbl(P_IDX_END_DATE, xTenpoLoop))) Then
					xSql = xSql & " AND 年月日 <= '" & xarrTenpoDataTbl(P_IDX_END_DATE,xTenpoLoop) & "' "
				End If
'-- ◆ﾚｽﾎﾟﾝｽ改善	
''				xSql = xSql & " GROUP BY M_店舗.企業CD,M_店舗.店舗CD"
				xSql = xSql & " GROUP BY WK_勤怠.企業CD,WK_勤怠.店舗CD"
				
				'SQL実行
				Select case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
				Case SQL_NG
					Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
					apintErrCd = SQL_NG
					Exit Function
				Case SQL_DATA_NONE
				Case SQL_SUCCESS
					xarrTenpoDataTbl(P_IDX_K_WORK_Y,xTenpoLoop) = xTempTbl(1,0)	'既存予定労働時間
				End Select
			End If
		Next
	End If
	
	'*-------------------------------------------------*
	'   実働時間Fから取得 - 【人件費】
	'*-------------------------------------------------*	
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
		Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		apintErrCd = SQL_NG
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
	

	'*-------------------------------------------------*
	'   実働時間Fから取得 - 【実労働時間】
	'*-------------------------------------------------*	
	xSql = ""
	xSql = xSql & "SELECT WK_実働.店舗CD"
	xSql = xSql & "     , SUM(実労働時間)"
	
	If apintReqJyoken = 3 Then
		xSql = xSql & "  FROM VA_日別実働時間 WK_実働"
'-- ◆ﾚｽﾎﾟﾝｽ改善	
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       " & xSqlTenpo
		xSql = xSql & "    ON M_店舗.企業CD = WK_実働.企業CD"
		xSql = xSql & "   AND M_店舗.店舗CD = WK_実働.店舗CD"
	Else
'-- ◆ﾚｽﾎﾟﾝｽ改善	
''		xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("B_月別実働時間F", xstrDateFrom, xstrDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
		xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("B_月別実働時間F", xstrDateFrom, xstrDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
		xSql = xSql & "  ) WK_実働"

	End If
	
'-- ◆ﾚｽﾎﾟﾝｽ改善	
''	xSql = xSql & " INNER JOIN"
''	xSql = xSql & "       " & xSqlTenpo
''	xSql = xSql & "    ON M_店舗.企業CD = WK_実働.企業CD"
''	xSql = xSql & "   AND M_店舗.店舗CD = WK_実働.店舗CD"
	
	If apintReqJyoken = 3 Then
		xSql = xSql & " WHERE 年月日 BETWEEN '" & xstrDateFrom & "' AND '" & xstrDateTo & "'"
	Else
		xSql = xSql & " WHERE 年月 BETWEEN '" & xstrDateFrom & "' AND '" & xstrDateTo & "'"
	End If
	
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       WK_実働.企業CD, WK_実働.店舗CD"
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		apintErrCd = SQL_NG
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

	'2:日付単位除外の場合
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
					Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
					apintErrCd = SQL_NG
					Exit Function
				Case SQL_DATA_NONE
				Case SQL_SUCCESS
					xarrTenpoDataTbl(P_IDX_K_WORK_J,xTenpoLoop) = xTempTbl(1,0)	'既存実労働時間
					xarrTenpoDataTbl(P_IDX_K_JINKEN,xTenpoLoop) = xTempTbl(2,0)	'既存人件費
				End Select
			End If
		Next
	End If
	
	
	'*-------------------------------------------------*
	'   実働時間Fから取得(前年分) - 【前年実労働時間】
	'*-------------------------------------------------*	
	xSql = ""
	xSql = xSql & "SELECT WK_実働.店舗CD"
	xSql = xSql & "     , SUM(実労働時間)"
	
	If apintReqJyoken = 3 Then
		xSql = xSql & "  FROM VA_日別実働時間 WK_実働"
'-- ◆ﾚｽﾎﾟﾝｽ改善	
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       " & xSqlTenpo
		xSql = xSql & "    ON M_店舗.企業CD = WK_実働.企業CD"
		xSql = xSql & "   AND M_店舗.店舗CD = WK_実働.店舗CD"
	Else
'-- ◆ﾚｽﾎﾟﾝｽ改善	
''		xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("B_月別実働時間F", xstrZenJskDateFrom, xstrZenJskDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
		xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("B_月別実働時間F", xstrZenJskDateFrom, xstrZenJskDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
		xSql = xSql & "  ) WK_実働"

	End If
	
'-- ◆ﾚｽﾎﾟﾝｽ改善	
''	xSql = xSql & " INNER JOIN"
''	xSql = xSql & "       " & xSqlTenpo
''	xSql = xSql & "    ON M_店舗.企業CD = WK_実働.企業CD"
''	xSql = xSql & "   AND M_店舗.店舗CD = WK_実働.店舗CD"
	
	If apintReqJyoken = 3 Then
		xSql = xSql & " WHERE 年月日 BETWEEN '" & xstrZenJskDateFrom & "' AND '" & xstrZenJskDateTo & "'"
	Else
		xSql = xSql & " WHERE 年月 BETWEEN '" & xstrZenJskDateFrom & "' AND '" & xstrZenJskDateTo & "'"
	End If
	
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       WK_実働.企業CD, WK_実働.店舗CD"
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		apintErrCd = SQL_NG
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

	'2:日付単位除外の場合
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
					Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
					apintErrCd = SQL_NG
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

		'*-------------------------------------------------*
		'   売上予算Fから取得 - 【累計売上予算】
		'*-------------------------------------------------*	
		xSql = ""
		xSql = xSql & "SELECT WK_売上予算.店舗CD"
		xSql = xSql & "     , SUM(金額)"
		
'-- ◆ﾚｽﾎﾟﾝｽ改善	
		xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("A_" & xSqlTable & "売上予算F", apstrLoopRuikeiDateF, apstrLoopRuikeiDateT, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
		xSql = xSql & "  ) WK_売上予算 "
''		xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("A_" & xSqlTable & "売上予算F", apstrLoopRuikeiDateF, apstrLoopRuikeiDateT, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
''		xSql = xSql & "  ) WK_売上予算 "
''		xSql = xSql & " INNER JOIN"
''		xSql = xSql & "       " & xSqlTenpo
''		xSql = xSql & "    ON M_店舗.企業CD = WK_売上予算.企業CD"
''		xSql = xSql & "   AND M_店舗.店舗CD = WK_売上予算.店舗CD"
		xSql = xSql & " WHERE "& xSqlItem & " BETWEEN '" & apstrLoopRuikeiDateF & "' AND '" & apstrLoopRuikeiDateT & "'"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       WK_売上予算.企業CD, WK_売上予算.店舗CD"
		
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			apintErrCd = SQL_NG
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

		'2:日付単位除外の場合
		If apintReqKizon = 2 Then
			For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
				If CStr(xarrTenpoDataTbl(P_IDX_NEW_FLG, xTenpoLoop)) = "1" Then

					xSql = "SELECT 店舗CD,SUM(金額) "
					xSql = xSql & "  FROM " & cfGetJissekiDataSubQuery("A_日別売上予算F", xstrWorkRuiDateFrom, xstrWorkRuiDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)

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
						Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
						apintErrCd = SQL_NG
						Exit Function
					Case SQL_DATA_NONE
					Case SQL_SUCCESS
						xarrTenpoDataTbl(P_IDX_KR_URI_Y,xTenpoLoop) = xTempTbl(1,0)	'既存累計売上予算
					End Select
				End If
			Next
		End If
		
		
		'*-------------------------------------------------*
		'   売上Fから取得 - 【累計売上実績, 累計客数, 累計件数, 累計標準粗利(計算準備)】
		'*-------------------------------------------------*	
		xSql = ""
		xSql = xSql & "SELECT WK_売上.店舗CD"
		xSql = xSql & "     , SUM(" & xSqlUriage & ")"
		xSql = xSql & "     , SUM(客数)"
		
		If apintReqJyoken = 3 Then
			xSql = xSql & "     , COUNT(*)"
		Else
			xSql = xSql & "     , SUM(売上件数)"
		End If
	
		xSql = xSql & "     , SUM(消費税)"
		xSql = xSql & "     , SUM(値割引税)"
	
'-- ◆ﾚｽﾎﾟﾝｽ改善	
		xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("A_" & xSqlTable & "売上F", apstrLoopRuikeiDateF, apstrLoopRuikeiDateT, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
		xSql = xSql & " ) AS WK_売上 "
''		xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("A_" & xSqlTable & "売上F", apstrLoopRuikeiDateF, apstrLoopRuikeiDateT, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
''		xSql = xSql & " ) AS WK_売上 "
''		xSql = xSql & " INNER JOIN"
''		xSql = xSql & "       " & xSqlTenpo
''		xSql = xSql & "    ON M_店舗.企業CD = WK_売上.企業CD"
''		xSql = xSql & "   AND M_店舗.店舗CD = WK_売上.店舗CD"
		xSql = xSql & " WHERE " & xSqlItem & " BETWEEN '" & apstrLoopRuikeiDateF & "' AND '" & apstrLoopRuikeiDateT & "'"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       WK_売上.企業CD, WK_売上.店舗CD"
		
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			apintErrCd = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
			For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
				For xCol = 0 To UBound(xTempTbl, 2)
					If CStr(xarrTenpoDataTbl(P_IDX_TENPO_CD, xTenpoLoop)) = CStr(xTempTbl(0, xCol)) Then
						
						'税込みの場合は消費税を足す
						select case cint(apstrReqUriage)
						case 1	'1:純売上(税込)
							xarrTenpoDataTbl(P_IDX_R_URI_J, xTenpoLoop) = CCur(xTempTbl(1, xCol)) + CCur(xTempTbl(4, xCol))	'累計売上実績+ 消費税
						case 3	'3:総売上(税込)
							xarrTenpoDataTbl(P_IDX_R_URI_J, xTenpoLoop) = CCur(xTempTbl(1, xCol)) + CCur(xTempTbl(4, xCol)) + CCur(xTempTbl(5, xCol))	'累計売上実績+ 消費税 + 値割引税
						case else'2:純売上(税抜) 、4:総売上(税抜)
							xarrTenpoDataTbl(P_IDX_R_URI_J, xTenpoLoop) = xTempTbl(1, xCol)		'累計売上実績
						end select
						
						
						xarrTenpoDataTbl(P_IDX_R_ARARI, xTenpoLoop) = xTempTbl(1, xCol)		'累計標準粗利(計算準備)
						xarrTenpoDataTbl(P_IDX_R_KAYKU, xTenpoLoop) = xTempTbl(2, xCol)		'累計客数
						xarrTenpoDataTbl(P_IDX_R_KENSU, xTenpoLoop) = CCur(xTempTbl(3, xCol))	'累計件数
					End If
				Next
			Next
		End Select


		'2:日付単位除外の場合
		If apintReqKizon = 2 Then
			For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
				If CStr(xarrTenpoDataTbl(P_IDX_NEW_FLG, xTenpoLoop)) = "1" Then
				
					xSql = "SELECT 店舗CD,SUM(" & xSqlUriage & "),SUM(客数),COUNT(*), SUM(消費税), SUM(値割引税) "
					xSql = xSql & "  FROM " & cfGetJissekiDataSubQuery("A_日別売上F", xstrWorkRuiDateFrom, xstrWorkRuiDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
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
						Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
						apintErrCd = SQL_NG
						Exit Function
					Case SQL_DATA_NONE
					Case SQL_SUCCESS
						
						'税込みの場合は消費税を足す
						select case cint(apstrReqUriage)
						case 1	'1:純売上(税込)
							xarrTenpoDataTbl(P_IDX_KR_URI_J, xTenpoLoop) = CCur(xTempTbl(1, 0)) + CCur(xTempTbl(4, 0))	'既存累計売上実績 + 消費税
						case 3	'3:総売上(税込)
							xarrTenpoDataTbl(P_IDX_KR_URI_J, xTenpoLoop) = CCur(xTempTbl(1, 0)) + CCur(xTempTbl(4, 0)) + CCur(xTempTbl(5, 0))	'既存累計売上実績 + 消費税 + 値割引税
						case else'2:純売上(税抜) 、4:総売上(税抜)
							xarrTenpoDataTbl(P_IDX_KR_URI_J, xTenpoLoop) = xTempTbl(1, 0)	'既存累計売上実績
						end select
												
						
						xarrTenpoDataTbl(P_IDX_KR_ARARI, xTenpoLoop) = xTempTbl(1, 0)	'既存累計標準粗利(計算準備)
						xarrTenpoDataTbl(P_IDX_KR_KAYKU, xTenpoLoop) = xTempTbl(2, 0)	'既存累計客数
						xarrTenpoDataTbl(P_IDX_KR_KENSU, xTenpoLoop) = xTempTbl(3, 0)	'既存累計件数
					End Select
				End If
			Next
		End If
		
	
		'*-------------------------------------------------*
		'   売上Fから取得(前年分) - 【累計前年実績, 累計前年客数】
		'*-------------------------------------------------*	
		xSql = ""
		xSql = xSql & "SELECT WK_売上.店舗CD"
		xSql = xSql & "     , SUM(" & xSqlUriage & ")"
		xSql = xSql & "     , SUM(客数)"
		xSql = xSql & "     , SUM(消費税)"
		xSql = xSql & "     , SUM(値割引税)"
		
'-- ◆ﾚｽﾎﾟﾝｽ改善	
		xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("A_" & xSqlTable & "売上F", xstrZenRuiDateFrom, xstrZenRuiDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
		xSql = xSql & "		  ) AS WK_売上"
''		xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("A_" & xSqlTable & "売上F", xstrZenRuiDateFrom, xstrZenRuiDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
''		xSql = xSql & "		  ) AS WK_売上"
''		xSql = xSql & " INNER JOIN"
''		xSql = xSql & "       " & xSqlTenpo
''		xSql = xSql & "    ON M_店舗.企業CD = WK_売上.企業CD"
''		xSql = xSql & "   AND M_店舗.店舗CD = WK_売上.店舗CD"
		xSql = xSql & " WHERE " & xSqlItem & " BETWEEN '" & xstrZenRuiDateFrom & "' AND '" & xstrZenRuiDateTo & "'"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       WK_売上.企業CD, WK_売上.店舗CD"
		
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			apintErrCd = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
			For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
				For xCol = 0 To UBound(xTempTbl, 2)
					If CStr(xarrTenpoDataTbl(P_IDX_TENPO_CD, xTenpoLoop)) = CStr(xTempTbl(0, xCol)) Then
						
						'税込みの場合は消費税を足す
						select case cint(apstrReqUriage)
						case 1	'1:純売上(税込)
							xarrTenpoDataTbl(P_IDX_R_ZEN_URI_J, xTenpoLoop) = CCur(xTempTbl(1, xCol)) + CCur(xTempTbl(3, xCol))	'前年実績 + 消費税
						case 3	'3:総売上(税込)
							xarrTenpoDataTbl(P_IDX_R_ZEN_URI_J, xTenpoLoop) = CCur(xTempTbl(1, xCol)) + CCur(xTempTbl(3, xCol)) + CCur(xTempTbl(4, xCol))	'前年実績 + 消費税 + 値割引税
						case else'2:純売上(税抜) 、4:総売上(税抜)
							xarrTenpoDataTbl(P_IDX_R_ZEN_URI_J,xTenpoLoop) = xTempTbl(1,xCol)	'累計前年実績
						end select
						
						xarrTenpoDataTbl(P_IDX_R_ZEN_KYAKU,xTenpoLoop) = xTempTbl(2,xCol)	'累計前年客数
					End If
				Next
			Next
		End Select
	
		'2:日付単位除外の場合
		If apintReqKizon = 2 Then
			For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
				If CStr(xarrTenpoDataTbl(P_IDX_NEW_FLG, xTenpoLoop)) = "1" Then
				
					xSql = "SELECT 店舗CD,SUM(" & xSqlUriage & "),SUM(客数), SUM(消費税), SUM(値割引税) "
					xSql = xSql & "  FROM " & cfGetJissekiDataSubQuery("A_日別売上F", afSetDate(xstrWorkRuiDateFrom,-1), afSetDate(xstrWorkRuiDateTo,-1), apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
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
						Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
						apintErrCd = SQL_NG
						Exit Function
					Case SQL_DATA_NONE
					Case SQL_SUCCESS
						
						'税込みの場合は消費税を足す
						select case cint(apstrReqUriage)
						case 1	'1:純売上(税込)
							xarrTenpoDataTbl(P_IDX_KR_ZEN_URI_J, xTenpoLoop) = CCur(xTempTbl(1, 0)) + CCur(xTempTbl(3, 0))	'既存累計前年実績 + 消費税
						case 3	'3:総売上(税込)
							xarrTenpoDataTbl(P_IDX_KR_ZEN_URI_J, xTenpoLoop) = CCur(xTempTbl(1, 0)) + CCur(xTempTbl(3, 0)) + CCur(xTempTbl(4, 0))	'既存累計前年実績 + 消費税 + 値割引税
						case else'2:純売上(税抜) 、4:総売上(税抜)
							xarrTenpoDataTbl(P_IDX_KR_ZEN_URI_J, xTenpoLoop) = xTempTbl(1, 0)					'既存累計前年実績
						end select
											
						xarrTenpoDataTbl(P_IDX_KR_ZEN_KYAKU,xTenpoLoop) = xTempTbl(2,0)	'既存累計前年客数
					End Select
				End If
			Next
		End If
		
		
		'*-------------------------------------------------*
		'   仕入伝票HFから取得 - 【仕入】
		'*-------------------------------------------------*	
		xSql = ""
		xSql = xSql & "SELECT WK_仕入.店舗CD"
		xSql = xSql & "     , SUM(CASE WHEN 伝票区分 = 1 THEN -1 ELSE 1 END * 店舗伝票合計金額)"
'-- ◆ﾚｽﾎﾟﾝｽ改善	
		xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("S_仕入伝票HF", xstrWorkRuiDateFrom, xstrWorkRuiDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
		xSql = xSql & "  ) AS WK_仕入 "
''		xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("S_仕入伝票HF", xstrWorkRuiDateFrom, xstrWorkRuiDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
''		xSql = xSql & "  ) AS WK_仕入 "
''		xSql = xSql & " INNER JOIN"
''		xSql = xSql & "       " & xSqlTenpo
''		xSql = xSql & "    ON M_店舗.企業CD = WK_仕入.企業CD"
''		xSql = xSql & "   AND M_店舗.店舗CD = WK_仕入.店舗CD"
		xSql = xSql & " WHERE 精算仕入日 BETWEEN '" & xstrWorkRuiDateFrom & "' AND '" & xstrWorkRuiDateTo & "'"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       WK_仕入.企業CD, WK_仕入.店舗CD"
		
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			apintErrCd = SQL_NG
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

		'2:日付単位除外の場合
		If apintReqKizon = 2 Then
			For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
				If CStr(xarrTenpoDataTbl(P_IDX_NEW_FLG, xTenpoLoop)) = "1" Then
				
					xSql = "SELECT 店舗CD,SUM(CASE WHEN 伝票区分 = 1 THEN -1 ELSE 1 END * 店舗伝票合計金額) "
					xSql = xSql & "  FROM " & cfGetJissekiDataSubQuery("S_仕入伝票HF", xstrWorkRuiDateFrom, xstrWorkRuiDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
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
						Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
						apintErrCd = SQL_NG
						Exit Function
					Case SQL_DATA_NONE
					Case SQL_SUCCESS
						xarrTenpoDataTbl(P_IDX_KR_SIIRE, xTenpoLoop) = xTempTbl(1, 0)	'既存累計仕入
					End Select
				End If
			Next
		End If
		
		
		'*-------------------------------------------------*
		'   日別ﾒﾆｭｰFから取得 - 【累計標準粗利】
		'*-------------------------------------------------*	
		xSqlTemp = ""
		
		If (apintReqJyoken = 3) Then
			xSqlTemp = xSqlTemp & "("
			xSqlTemp = xSqlTemp & "SELECT WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD, WK_ﾒﾆｭｰ.売上日, WK_ﾒﾆｭｰ.売上日 AS 消費税判断日, SUM(原価金額) AS 原価金額"
			
'-- ◆ﾚｽﾎﾟﾝｽ改善	
			xSqlTemp = xSqlTemp & "  FROM (select * from " & cfGetJissekiDataSubQuery("A_日別ﾒﾆｭｰF", apstrLoopRuikeiDateF, apstrLoopRuikeiDateT, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
			xSqlTemp = xSqlTemp & "  ) WK_ﾒﾆｭｰ"
''			xSqlTemp = xSqlTemp & "  FROM (select * from " & cfGetJissekiDataSubQuery("A_日別ﾒﾆｭｰF", apstrLoopRuikeiDateF, apstrLoopRuikeiDateT, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
''			xSqlTemp = xSqlTemp & "  ) WK_ﾒﾆｭｰ"
''			xSqlTemp = xSqlTemp & " INNER JOIN"
''			xSqlTemp = xSqlTemp & "       " & xSqlTenpo
''			xSqlTemp = xSqlTemp & "    ON M_店舗.企業CD = WK_ﾒﾆｭｰ.企業CD"
''			xSqlTemp = xSqlTemp & "   AND M_店舗.店舗CD = WK_ﾒﾆｭｰ.店舗CD"
			xSqlTemp = xSqlTemp & " WHERE 売上日 BETWEEN '" & apstrLoopRuikeiDateF & "' AND '" & apstrLoopRuikeiDateT & "'"
			xSqlTemp = xSqlTemp & " GROUP BY"
			xSqlTemp = xSqlTemp & "       WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD, WK_ﾒﾆｭｰ.売上日"
			xSqlTemp = xSqlTemp & ")"

		Else
			xSqlTemp = xSqlTemp & "("
			xSqlTemp = xSqlTemp & "SELECT WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD, WK_ﾒﾆｭｰ.売上年月, WK_ﾒﾆｭｰ.売上年月 + '/01' AS 消費税判断日, SUM(原価金額) AS 原価金額"
			
'-- ◆ﾚｽﾎﾟﾝｽ改善	
			xSqlTemp = xSqlTemp & "  FROM (select * from " & cfGetJissekiDataSubQuery("A_月別ﾒﾆｭｰF", apstrLoopRuikeiDateF, apstrLoopRuikeiDateT, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
			xSqlTemp = xSqlTemp & "  ) WK_ﾒﾆｭｰ"
''			xSqlTemp = xSqlTemp & "  FROM (select * from " & cfGetJissekiDataSubQuery("A_月別ﾒﾆｭｰF", apstrLoopRuikeiDateF, apstrLoopRuikeiDateT, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
''			xSqlTemp = xSqlTemp & "  ) WK_ﾒﾆｭｰ"
''			xSqlTemp = xSqlTemp & " INNER JOIN"
''			xSqlTemp = xSqlTemp & "       " & xSqlTenpo
''			xSqlTemp = xSqlTemp & "    ON M_店舗.企業CD = WK_ﾒﾆｭｰ.企業CD"
''			xSqlTemp = xSqlTemp & "   AND M_店舗.店舗CD = WK_ﾒﾆｭｰ.店舗CD"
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
			Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			apintErrCd = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
			For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
				For xCol = 0 To UBound(xTempTbl, 2)
					If CStr(xarrTenpoDataTbl(P_IDX_TENPO_CD, xTenpoLoop)) = CStr(xTempTbl(0, xCol)) Then
						xarrTenpoDataTbl(P_IDX_R_ARARI, xTenpoLoop) = CCur(xarrTenpoDataTbl(P_IDX_R_ARARI, xTenpoLoop)) - CCur(xTempTbl(1, xCol))	'累計標準粗利
					End If
				Next
			Next
		End Select
	
		'2:日付単位除外の場合
		If apintReqKizon = 2 Then
			For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
				If CStr(xarrTenpoDataTbl(P_IDX_NEW_FLG, xTenpoLoop)) = "1" Then
					
					xSqlTemp = ""
					xSqlTemp = xSqlTemp & "("
					xSqlTemp = xSqlTemp & "SELECT 企業CD, 店舗CD, 売上日, 消費税判断日, 原価金額"
					xSqlTemp = xSqlTemp & "  FROM (SELECT WK_ﾒﾆｭｰ.企業CD, WK_ﾒﾆｭｰ.店舗CD, WK_ﾒﾆｭｰ.売上日, WK_ﾒﾆｭｰ.売上日 AS 消費税判断日, SUM(原価金額) AS 原価金額"
					
					xSqlTemp = xSqlTemp & "			 FROM (select * from " & cfGetJissekiDataSubQuery("A_日別ﾒﾆｭｰF", xstrWorkRuiDateFrom, xstrWorkRuiDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
					xSqlTemp = xSqlTemp & "          ) WK_ﾒﾆｭｰ"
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
						Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
						apintErrCd = SQL_NG
						Exit Function
					Case SQL_DATA_NONE
					Case SQL_SUCCESS
						xarrTenpoDataTbl(P_IDX_KR_ARARI, xTenpoLoop) = CCur(xarrTenpoDataTbl(P_IDX_KR_ARARI, xTenpoLoop)) - CCur(xTempTbl(1, 0))	'既存累計標準粗利
					End Select
				End If
			Next
		End If
	
		'*-------------------------------------------------*
		'   勤怠予定を取得 - 【累計予定労働時間】
		'*-------------------------------------------------*	
		xSql = ""
		xSql = xSql & "SELECT WK_勤怠.店舗CD"
		
		If apintLoopKintaiKbn = 1 Then
			xSql = xSql & "     , SUM(労働時間)"
'-- ◆ﾚｽﾎﾟﾝｽ改善	
''			xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("E_人員配置F", xstrWorkRuiDateFrom, xstrWorkRuiDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
			xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("E_人員配置F", xstrWorkRuiDateFrom, xstrWorkRuiDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
			xSql = xSql & "  ) WK_勤怠 "
		Else
			xSql = xSql & "     , SUM(社員H+PAH)"
'-- ◆ﾚｽﾎﾟﾝｽ改善	
''			xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("B_勤怠予定ﾃﾞｰﾀ", xstrWorkRuiDateFrom, xstrWorkRuiDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
			xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("B_勤怠予定ﾃﾞｰﾀ", xstrWorkRuiDateFrom, xstrWorkRuiDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
			xSql = xSql & "  ) WK_勤怠 "
		End If
'-- ◆ﾚｽﾎﾟﾝｽ改善	
''		xSql = xSql & " INNER JOIN"
''		xSql = xSql & "       " & xSqlTenpo
''		xSql = xSql & "    ON M_店舗.企業CD = WK_勤怠.企業CD"
''		xSql = xSql & "   AND M_店舗.店舗CD = WK_勤怠.店舗CD"
		xSql = xSql & " WHERE 年月日 BETWEEN '" & xstrWorkRuiDateFrom & "' AND '" & xstrWorkRuiDateTo & "'"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       WK_勤怠.企業CD, WK_勤怠.店舗CD"
		
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			apintErrCd = SQL_NG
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
		
		'2:日付単位除外の場合
		If apintReqKizon = 2 Then
		'前年対比を同一期間で行う場合
			For xTenpoLoop = 0 To UBound(xarrTenpoDataTbl, 2)
				If CStr(xarrTenpoDataTbl(P_IDX_NEW_FLG, xTenpoLoop)) = "1" Then
				
					If apintLoopKintaiKbn = 1 Then
						xSql = "SELECT 店舗CD,SUM(労働時間) "
						xSql = xSql & " FROM " & cfGetJissekiDataSubQuery("E_人員配置F", xstrWorkRuiDateFrom, xstrWorkRuiDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
					Else
						xSql = "SELECT 店舗CD,SUM(社員H+PAH) "
						xSql = xSql & " FROM " & cfGetJissekiDataSubQuery("B_勤怠予定ﾃﾞｰﾀ", xstrWorkRuiDateFrom, xstrWorkRuiDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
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
						Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
						apintErrCd = SQL_NG
						Exit Function
					Case SQL_DATA_NONE
					Case SQL_SUCCESS
						xarrTenpoDataTbl(P_IDX_KR_WORK_Y,xTenpoLoop) = xTempTbl(1,0)	'既存累計予定労働時間
					End Select
				End If
			Next
		End If
		
		'*-------------------------------------------------*
		'   実働時間Fから取得 - 【累計人件費】
		'*-------------------------------------------------*	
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
			Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			apintErrCd = SQL_NG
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
		
		'*-------------------------------------------------*
		'   実働時間Fから取得 - 【累計実労働時間】
		'*-------------------------------------------------*	
		xSql = ""
		xSql = xSql & "SELECT WK_実働.店舗CD"
		xSql = xSql & "     , SUM(実労働時間)"
		
		If apintReqJyoken = 3 Then
			xSql = xSql & "  FROM VA_日別実働時間 WK_実働"
'-- ◆ﾚｽﾎﾟﾝｽ改善	
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       " & xSqlTenpo
			xSql = xSql & "    ON M_店舗.企業CD = WK_実働.企業CD"
			xSql = xSql & "   AND M_店舗.店舗CD = WK_実働.店舗CD"
		Else
'-- ◆ﾚｽﾎﾟﾝｽ改善	
''			xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("B_月別実働時間F", apstrLoopRuikeiDateF, apstrLoopRuikeiDateT, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
			xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("B_月別実働時間F", apstrLoopRuikeiDateF, apstrLoopRuikeiDateT, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
			xSql = xSql & "  ) WK_実働"
		End If
'-- ◆ﾚｽﾎﾟﾝｽ改善	
''		xSql = xSql & " INNER JOIN"
''		xSql = xSql & "       " & xSqlTenpo
''		xSql = xSql & "    ON M_店舗.企業CD = WK_実働.企業CD"
''		xSql = xSql & "   AND M_店舗.店舗CD = WK_実働.店舗CD"
		
		If apintReqJyoken = 3 Then
			xSql = xSql & " WHERE 年月日 BETWEEN '" & apstrLoopRuikeiDateF & "' AND '" & apstrLoopRuikeiDateT & "'"
		Else
			xSql = xSql & " WHERE 年月 BETWEEN '" & apstrLoopRuikeiDateF & "' AND '" & apstrLoopRuikeiDateT & "'"
		End If
		
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       WK_実働.企業CD, WK_実働.店舗CD"
		
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			apintErrCd = SQL_NG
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
		
		'2:日付単位除外の場合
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
						Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
						apintErrCd = SQL_NG
						Exit Function
					Case SQL_DATA_NONE
					Case SQL_SUCCESS
						xarrTenpoDataTbl(P_IDX_KR_WORK_J,xTenpoLoop) = xTempTbl(1,0)	'既存累計実労働時間
						xarrTenpoDataTbl(P_IDX_KR_JINKEN,xTenpoLoop) = xTempTbl(2,0)	'既存累計人件費
					End Select
				End If
			Next
		End If
		
		
		'*-------------------------------------------------*
		'   実働時間Fから取得(前年分) - 【累計前年実労働時間】
		'*-------------------------------------------------*	
		xSql = ""
		xSql = xSql & "SELECT WK_実働.店舗CD"
		xSql = xSql & "     , SUM(実労働時間)"
		
		If apintReqJyoken = 3 Then
			xSql = xSql & "  FROM VA_日別実働時間 WK_実働 "
'-- ◆ﾚｽﾎﾟﾝｽ改善	
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       " & xSqlTenpo
			xSql = xSql & "    ON M_店舗.企業CD = WK_実働.企業CD"
			xSql = xSql & "   AND M_店舗.店舗CD = WK_実働.店舗CD"
		Else
'-- ◆ﾚｽﾎﾟﾝｽ改善	
''			xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("B_月別実働時間F", xstrZenRuiDateFrom, xstrZenRuiDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
			xSql = xSql & "  FROM (select * from " & cfGetJissekiDataSubQuery("B_月別実働時間F", xstrZenRuiDateFrom, xstrZenRuiDateTo, apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrLoopKigyoCd, apstrReqSelTenpoCd, "",false)
			xSql = xSql & "  ) WK_実働 "
		End If
'-- ◆ﾚｽﾎﾟﾝｽ改善	
''		xSql = xSql & " INNER JOIN"
''		xSql = xSql & "       " & xSqlTenpo
''		xSql = xSql & "    ON M_店舗.企業CD = WK_実働.企業CD"
''		xSql = xSql & "   AND M_店舗.店舗CD = WK_実働.店舗CD"
		
		If apintReqJyoken = 3 Then
			xSql = xSql & " WHERE 年月日 BETWEEN '" & xstrZenRuiDateFrom & "' AND '" & xstrZenRuiDateTo & "'"
		Else
			xSql = xSql & " WHERE 年月 BETWEEN '" & xstrZenRuiDateFrom & "' AND '" & xstrZenRuiDateTo & "'"
		End If
		
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       WK_実働.企業CD, WK_実働.店舗CD"
		
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			apintErrCd = SQL_NG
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

		'2:日付単位除外の場合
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
						Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
						apintErrCd = SQL_NG
						Exit Function
					Case SQL_DATA_NONE
					Case SQL_SUCCESS
						xarrTenpoDataTbl(P_IDX_KR_ZEN_WORK_J,xTenpoLoop) = xTempTbl(1,0)	'既存累計前年実労働時間
					End Select
				End If
			Next
		End If
		
	End If
	
	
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
			Call csOutputLogTxt(err.number, "afInsertMeisaiWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			apintErrCd = SQL_NG
			Exit Function
		End If
	Next
	
	If apintReqJyoken = 3 Then
		'対象日が1日の時は曜日の取得
		If CStr(xstrDateFrom) = CStr(xstrDateTo) Then
			apstrYoubi = "(" & WeekdayName(Weekday(xstrDateFrom), True) & ")"
			If apintReqWeekDayJyoken = 1 Then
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
'************************************************************************
'*  関数名      : Function afSetDate()
'*  機能概要    : SVA_売上報告書の更新
'*  引数        : 無し
'*  備考        :
'*  更新履歴	: Rev 11.6.16 新規作成 by 佐藤
'************************************************************************
Dim xDate
Dim xDiff

	xDate=Dateadd("yyyy",pSpanYear,pDate)
	
	if (apintReqJyoken = "3") and (apintReqWeekDayJyoken = 2)then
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
'*  機能概要    : SVA_売上報告書の更新
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴	: Rev 11.6.16 新規作成 by 佐藤
'*              : Rev 13.1.22 直営/FC別の表示機能追加 by 井上
'*              : Rev 24.9.11 V2A9-1027 売上報告書への人件費率追加（s-1314） by 吉田
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xarrComItem(10)
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM
	
	Dim xTemp
	Dim xTempTbl()			'Temp配列

On Error Resume Next
	
	afUpdateWorkData = False
	
	'店舗選択なしの場合、閉店店舗で売上実績が0のデータは削除する
	if (apstrReqSelTenpoCd ="0") then
	
		xSql = "SELECT SVA_売上報告書.企業CD,SVA_売上報告書.店舗CD "
		xSql = xSql & "  FROM SVA_売上報告書 "

		xSql = xSql & " left JOIN ("
		xSql = xSql &   cfGetSelectedTenpoSubQuery(apstrProcIdExtention, aplngLogonKigyoCd, apstrSvrUserId, 0, Request("hidBaseDate"), apstrReqSelKigyoCd, apstrReqSelTenpoCd)
		xSql = xSql & " ) WK_選択店舗 "
		xSql = xSql & " ON "
		xSql = xSql & "  SVA_売上報告書.企業CD = WK_選択店舗.企業CD AND "
		xSql = xSql & "  SVA_売上報告書.店舗CD = WK_選択店舗.店舗CD "

		xSql = xSql & "  where WK_選択店舗.店舗CD is null "
		xSql = xSql & "  and SVA_売上報告書.売上実績 = 0 "
		xSql = xSql & "  and SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "  and 作成日時 = '" & apstrSysDate & "'"
	
		Select Case cfMkArraySearchData(xSql, xTemp, xTempTbl, False)
		case SQL_DATA_NONE
		case SQL_SUCCESS
	
			'該当店舗分ループ処理
			For xCnt = 0 To UBound(xTempTbl, 2)

				'該当店舗のデータ削除
				xSql = "delete from SVA_売上報告書 "
				xSql = xSql & "  where SESSIONID = '" & apstrSessionID & "'"
				xSql = xSql & "  and 作成日時 = '" & apstrSysDate & "'"
				xSql = xSql & "  and 企業CD = " & xTempTbl(0, xCnt)
				xSql = xSql & "  and 店舗CD = " & xTempTbl(1, xCnt)
			
				'SQL実行
				If Not cfExecSql(xSql) Then
					apintErrCd = SQL_NG
					Call csOutputLogTxt(err.number, "afUpdateWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
					Exit Function
				End If
			Next
			
		case SQL_NG
		'Dbエラー時処理
			apintErrCd = SQL_NG
			call csOutputLogTxt(err.number, "afUpdateWorkData(crw.asp):" & err.Description & "【SQL】" & apstrSql, "Error",apstrPgID)
			exit function
		end select	
	
	end if
	
	
	'---------------------------------------------------
	' 帳票表示名称を更新
	'---------------------------------------------------
	If Not cfGetRptDispConf(aplngLogonKigyoCd, Session("wk_BrcCd"), Session("wk_ComType"), "SVA_売上報告書", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		apintErrCd = SQL_NG
		Call csOutputLogTxt(err.number, "afUpdateWorkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",apstrPgID)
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
		xSql = xSql & "     , 企業ヘッダ名称 = '(' + Convert(Varchar,M_企業.企業CD) + ') ' + M_企業.企業略称"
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
		apintErrCd = SQL_NG
		Call csOutputLogTxt(err.number, "afUpdateWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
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
	xSql = xSql & "     , 人件費率       = CASE WHEN 売上実績=0     THEN 0 ELSE 人件費/売上実績*100         END"
	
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
	    xSql = xSql & "     , 累計人件費率       = CASE WHEN 累計売上実績=0     THEN 0 ELSE 累計人件費/累計売上実績*100         END"
	End If
	
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	
	'SQL実行
	If Not cfExecSql(xSql) Then
		Call csOutputLogTxt(err.number, "afUpdateWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		apintErrCd = SQL_NG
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
		Call csOutputLogTxt(err.number, "afUpdateWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		apintErrCd = SQL_NG
		Exit Function
	End If
	
	'---------------------------------------------------
	' 地区・業態・直営FC別の情報(合計)を更新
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
		
		'0:不要以外の場合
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
			
			'0:不要以外の場合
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
		
		'2:日付単位除外の場合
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
			
			'2:日付単位除外の場合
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
			Call csOutputLogTxt(err.number, "afUpdateWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			apintErrCd = SQL_NG
			Exit Function
		End If
	End If
	
	'---------------------------------------------------
	' 地区・業態・直営FC別の情報(比率/平均/単価)を更新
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
	    xSql = xSql & "     , 人件費率合計           = CASE WHEN 売上実績合計    =0     THEN 0 ELSE 人件費合計/売上実績合計*100                   END"
		
		'0:不要以外の場合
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
	        xSql = xSql & "     , 既存人件費率合計       = CASE WHEN 既存売上実績合計    =0 THEN 0 ELSE 既存人件費合計/既存売上実績合計*100           END"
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
	        xSql = xSql & "     , 累計人件費率合計           = CASE WHEN 累計売上実績合計    =0     THEN 0 ELSE 累計人件費合計/累計売上実績合計*100                   END"
			
			'0:不要以外の場合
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
	            xSql = xSql & "     , 既存累計人件費率合計       = CASE WHEN 既存累計売上実績合計    =0 THEN 0 ELSE 既存累計人件費合計/既存累計売上実績合計*100           END"
			End If
		End If
		
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
		
		'SQL実行
		If Not cfExecSql(xSql) Then
			Call csOutputLogTxt(err.number, "afUpdateWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			apintErrCd = SQL_NG
			Exit Function
		End If
		
		'残りのupdate
		xSql = ""
		xSql = xSql & "UPDATE SVA_売上報告書"
		xSql = xSql & "   SET 人時売上予算比合計     = CASE WHEN 予定人時売上合計=0     THEN 0 ELSE 実績人時売上合計/予定人時売上合計*100         END"
		
		'0:不要以外の場合
		If apintReqKizon <> 0 Then
			xSql = xSql & "     , 既存人時売上予算比合計 = CASE WHEN 既存予定人時売上合計=0 THEN 0 ELSE 既存実績人時売上合計/既存予定人時売上合計*100 END"
		End If
		
		If apblnFlgDispRuikei Then
			xSql = xSql & "     , 累計人時売上予算比合計     = CASE WHEN 累計予定人時売上合計=0     THEN 0 ELSE 累計実績人時売上合計/累計予定人時売上合計*100       END"
			
			'0:不要以外の場合
			If apintReqKizon <> 0 Then
				xSql = xSql & "     , 既存累計人時売上予算比合計 = CASE WHEN 既存累計予定人時売上合計=0 THEN 0 ELSE 既存累計実績人時売上合計/既存累計予定人時売上合計*100 END"
			End If
		End If
		
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
		
		'SQL実行
		If Not cfExecSql(xSql) Then
			Call csOutputLogTxt(err.number, "afUpdateWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			apintErrCd = SQL_NG
			Exit Function
		End If
	End If
	
	'---------------------------------------------------
	' 企業別の情報(合計)を更新
	'　　※SVR機能時は企業計を出力しない
	'---------------------------------------------------
	If (apstrProcIdExtention = "0" And (apblnFlgDispFCGokei = True Or apintReqSort <> 4)) Or apstrProcIdExtention = "1" Or apstrProcIdExtention = "2" Then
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
		
		'0:不要以外の場合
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
			
			'0:不要以外の場合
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
		If apintReqSort <> 4 Then
			xSql = xSql & "                     , 企業CD"
		Else
			xSql = xSql & "                     , 0 AS 企業CD"		
		End If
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
		
		'2:日付単位除外の場合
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
			
			'2:日付単位除外の場合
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
		If apintReqSort = 4 Then
			xSql = xSql & "                  AND 業態CD <> 0"
		End If
		xSql = xSql & "               ) AS W_企業0"
		xSql = xSql & "         GROUP BY"
		xSql = xSql & "               SESSIONID"
		xSql = xSql & "             , 作成日時"
		xSql = xSql & "             , 企業CD"
		xSql = xSql & "       ) AS W_企業"
		xSql = xSql & " WHERE SVA_売上報告書.SESSIONID = W_企業.SESSIONID"
		xSql = xSql & "   AND SVA_売上報告書.作成日時  = W_企業.作成日時"
		If apintReqSort <> 4 Then
			xSql = xSql & "   AND SVA_売上報告書.企業CD    = W_企業.企業CD"
		Else
			xSql = xSql & "   AND SVA_売上報告書.業態CD    <> 0"
		End If
		
		'SQL実行
		If Not cfExecSql(xSql) Then
			Call csOutputLogTxt(err.number, "afUpdateWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			apintErrCd = SQL_NG
			Exit Function
		End If
	End If
	
	'---------------------------------------------------
	' 企業別の情報(比率/平均/単価)を更新
	'　　※SVR機能時は企業計を出力しない
	'---------------------------------------------------
	If (apstrProcIdExtention = "0" And (apblnFlgDispFCGokei = True Or apintReqSort <> 4)) Or apstrProcIdExtention = "1" Or apstrProcIdExtention = "2" Then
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
	    xSql = xSql & "     , 人件費率企業合計           = CASE WHEN 売上実績企業合計    =0     THEN 0 ELSE 人件費企業合計/売上実績企業合計*100                   END"
		
		'0:不要以外の場合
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
	        xSql = xSql & "     , 既存人件費率企業合計       = CASE WHEN 既存売上実績企業合計    =0 THEN 0 ELSE 既存人件費企業合計/既存売上実績企業合計*100           END"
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
	        xSql = xSql & "     , 累計人件費率企業合計           = CASE WHEN 累計売上実績企業合計    =0     THEN 0 ELSE 累計人件費企業合計/累計売上実績企業合計*100                 END"
			
			'0:不要以外の場合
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
	            xSql = xSql & "     , 既存累計人件費率企業合計       = CASE WHEN 既存累計売上実績企業合計    =0 THEN 0 ELSE 既存累計人件費企業合計/既存累計売上実績企業合計*100         END"
			End If
		End If
		
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
		
		'SQL実行
		If Not cfExecSql(xSql) Then
			Call csOutputLogTxt(err.number, "afUpdateWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			apintErrCd = SQL_NG
			Exit Function
		End If
		
		'残りのupdate
		xSql = ""
		xSql = xSql & "UPDATE SVA_売上報告書"
		xSql = xSql & "   SET 人時売上予算比企業合計     = CASE WHEN 予定人時売上企業合計=0     THEN 0 ELSE 実績人時売上企業合計/予定人時売上企業合計*100         END"
		
		'0:不要以外の場合
		If apintReqKizon <> 0 Then
			xSql = xSql & "     , 既存人時売上予算比企業合計 = CASE WHEN 既存予定人時売上企業合計=0 THEN 0 ELSE 既存実績人時売上企業合計/既存予定人時売上企業合計*100 END"
		End If
		
		If apblnFlgDispRuikei Then
			xSql = xSql & "     , 累計人時売上予算比企業合計     = CASE WHEN 累計予定人時売上企業合計=0     THEN 0 ELSE 累計実績人時売上企業合計/累計予定人時売上企業合計*100       END"
			
			'0:不要以外の場合
			If apintReqKizon <> 0 Then
				xSql = xSql & "     , 既存累計人時売上予算比企業合計 = CASE WHEN 既存累計予定人時売上企業合計=0 THEN 0 ELSE 既存累計実績人時売上企業合計/既存累計予定人時売上企業合計*100 END"
			End If
		End If
		
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
		
		'SQL実行
		If Not cfExecSql(xSql) Then
			Call csOutputLogTxt(err.number, "afUpdateWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			apintErrCd = SQL_NG
			Exit Function
		End If
	End If
	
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
		
		'0:不要以外の場合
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
			
			'0:不要以外の場合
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
		
		'2:日付単位除外の場合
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
			
			'2:日付単位除外の場合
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
			Call csOutputLogTxt(err.number, "afUpdateWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			apintErrCd = SQL_NG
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
	    xSql = xSql & "     , 人件費率全合計           = CASE WHEN 売上実績全合計    =0     THEN 0 ELSE 人件費全合計/売上実績全合計*100                   END"
		
		'0:不要以外の場合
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
	        xSql = xSql & "     , 既存人件費率全合計       = CASE WHEN 既存売上実績全合計    =0     THEN 0 ELSE 既存人件費全合計/既存売上実績全合計*100       END"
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
	        xSql = xSql & "     , 累計人件費率全合計           = CASE WHEN 累計売上実績全合計    =0     THEN 0 ELSE 累計人件費全合計/累計売上実績全合計*100                   END"
			
			'0:不要以外の場合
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
	            xSql = xSql & "     , 既存累計人件費率全合計       = CASE WHEN 既存累計売上実績全合計    =0 THEN 0 ELSE 既存累計人件費全合計/既存累計売上実績全合計*100           END"
			End If
		End If
		
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
		
		'SQL実行
		If Not cfExecSql(xSql) Then
			Call csOutputLogTxt(err.number, "afUpdateWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			apintErrCd = SQL_NG
			Exit Function
		End If
		
		'残りのupdate
		xSql = ""
		xSql = xSql & "UPDATE SVA_売上報告書"
		xSql = xSql & "   SET 人時売上予算比全合計     = CASE WHEN 予定人時売上全合計=0     THEN 0 ELSE 実績人時売上全合計/予定人時売上全合計*100         END"
		
		'0:不要以外の場合
		If apintReqKizon <> 0 Then
			xSql = xSql & "     , 既存人時売上予算比全合計 = CASE WHEN 既存予定人時売上全合計=0 THEN 0 ELSE 既存実績人時売上全合計/既存予定人時売上全合計*100 END"
		End If
		
		If apblnFlgDispRuikei Then
			xSql = xSql & "     , 累計人時売上予算比全合計     = CASE WHEN 累計予定人時売上全合計=0     THEN 0 ELSE 累計実績人時売上全合計/累計予定人時売上全合計*100       END"
			
			'0:不要以外の場合
			If apintReqKizon <> 0 Then
				xSql = xSql & "     , 既存累計人時売上予算比全合計 = CASE WHEN 既存累計予定人時売上全合計=0 THEN 0 ELSE 既存累計実績人時売上全合計/既存累計予定人時売上全合計*100 END"
			End If
		End If
		
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
		
		'SQL実行
		If Not cfExecSql(xSql) Then
			Call csOutputLogTxt(err.number, "afUpdateWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			apintErrCd = SQL_NG
			Exit Function
		End If
		
	End If
	
	'正常終了
	afUpdateWorkData = True
	
End Function
%>

<%
Function afCreateSQL()
'************************************************************************
'*  関数名　　: Sub afCreateSQL() 
'*  機能概要　: 明細取得SQLの作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 11.6.16 新規作成 by 佐藤
'*            : Rev 13.1.22 直営/FC別の表示機能追加 by 井上
'************************************************************************
Dim xCnt


	'----------------------------------------------
	'　結果表示処理(1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ)分岐
	'----------------------------------------------

	apstrSql = "SELECT * "
		
	If apintReqSort <> 3 Then
	'【業態・地区・直営FC別】
		apstrSql = apstrSql & ", 業態CD AS 表示業態CD, 業態名称 AS 表示業態名称"
	Else
	'【店舗別】
		apstrSql = apstrSql & ", NULL AS 表示業態CD, NULL AS 表示業態名称"
	End If
	
	apstrSql = apstrSql & "  FROM SVA_売上報告書 WITH (NOLOCK)"
	apstrSql = apstrSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	apstrSql = apstrSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	apstrSql = apstrSql & " ORDER BY CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE 企業CD END "
	
	If apintReqSort <> 3 Then
	'【業態・地区・直営FC別】
		apstrSql = apstrSql & ",業態CD"
	End If
	
	Select Case apintReqSequence
	Case 2	'金額順
		apstrSql = apstrSql & ",売上実績 DESC"
	Case 3	'客数順
		apstrSql = apstrSql & ",客数 DESC"
	Case 4	'客単価順
		apstrSql = apstrSql & ",客単価 DESC"
	End Select
	
	apstrSql = apstrSql & ",店舗CD"	
			
	
	'明細の場合ﾃﾞｰﾀを取得
	if apintDispMode = 1 then
		
	else
		'帳票データの存在チェック
		xResult = csIsReportDataExist(apstrSql, false)
		Select Case xResult
			Case SQL_NG
				'SQLエラー
				Call asErrorHTML(SQL_NG)
				Call csOutputLogTxt(err.number, "afCreateSQL(crw.asp):" & err.Description & "【SQL】" & apstrSql, "Error",apstrPgID)
				Exit function
			Case SQL_DATA_NONE
				'データ無し
				apintError = SQL_DATA_NONE
				Call asErrorHTML(SQL_DATA_NONE)
				Exit function
		End Select		
	end if
	
	afCreateSQL = true
End function
%>

<%
Function afOpenReportHTML()
'************************************************************************
'*  関数名　　: Function afOpenReportHTML() 
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.16 新規作成 by 佐藤
'*            : Rev 24.9.11 V2A9-1027 売上報告書への人件費率追加（s-1314） by 吉田
'************************************************************************
	Dim xobjSvf		'帳票エンジン
	Dim xSql
	
On Error Resume Next
	
	afOpenReportHTML = False
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
    Select Case apintFormat
    Case 0
	'№1
		If apblnFlgDispRuikei = False Then
		'累計なし
			xobjSvf.pLayoutFileName = "tar050_1.xml"
		Else
		'累計あり
			xobjSvf.pLayoutFileName = "tar050_2.xml"
		End If
	Case 1
	'№2
		If apblnFlgDispRuikei = False Then
		'累計なし
			xobjSvf.pLayoutFileName = "tar050_3.xml"
		Else
		'累計あり
			xobjSvf.pLayoutFileName = "tar050_4.xml"
		End If
    Case 2
	'№3
		If apblnFlgDispRuikei = False Then
		'累計なし
			xobjSvf.pLayoutFileName = "tar050_5.xml"
		Else
		'累計あり
			xobjSvf.pLayoutFileName = "tar050_6.xml"
		End If
	End Select
	
	'データ抽出SQL
	xobjSvf.pSql = apstrSql
	
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'直接設定
	xobjSvf.AddItemAssign "検索条件" , apintReqSort
	xobjSvf.AddItemAssign "既存店合計区分" , apintReqKizon
	xobjSvf.AddItemAssign "期間表示" , apstrLoopHeader & apstrYoubi
	xobjSvf.AddItemAssign "前年表示ﾌﾗｸﾞ" , apintZennenKbn
	
	xobjSvf.AddItemAssign "表示金額ﾌﾗｸﾞ" , apstrReqUriage
	
	if apintReqSort <> 4 Or apblnFlgDispFCGokei = True Then
		xobjSvf.AddItemAssign "ＦＣ店計表示ﾌﾗｸﾞ" , 1
	else
		xobjSvf.AddItemAssign "ＦＣ店計表示ﾌﾗｸﾞ" , 0
	end if
	
	if (apblnFlgDispGokei) then
		xobjSvf.AddItemAssign "合計表示ﾌﾗｸﾞ" , 1
	else
		xobjSvf.AddItemAssign "合計表示ﾌﾗｸﾞ" , 0
	end if

	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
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
			jOption = jOption + ',top = 50'
			jOption = jOption + ',menubar = no'
			jOption = jOption + ',toolbar = no'
			jOption = jOption + ',location = no'
			jOption = jOption + ',status = no'
			jOption = jOption + ',resizable = yes'
			jOption = jOption + ',scrollbars = no'
			SubPdfWin = window.open('../tar050/pop_pdf.asp?hidPdfName=<%=fName%>','',jOption)
			
			// 詳細分析ボタンを表示(wk未作成時のみ)
			if ('<%=apintWkCreate%>' == '0'){
				asjSetImgBunsekiDisplay(1);	// 詳細分析ボタン
			}
			
		//-->
		</script>

<%		
	Else
		'出力ｴﾗｰ
		Call SendRunReportError()
	End If
	
	

	afOpenReportHTML = True
	
	
End Function
%>

<%
Sub asMakeKensakuInfoHTML()
'************************************************************************
'*  関数名　　: Sub asMakeKensakuInfoHTML() 
'*  機能概要　: 明細HTML作成(検索条件表示部)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.16 新規作成 by 佐藤
'************************************************************************	
Dim xHyoji_joken
Dim xHyoji_jun

	
	
	'個別JavaScript読み込み
	Call asCreateJavascriptForMeisai
	
	'表示順
	select case apintReqSequence
	case 1
		xHyoji_jun = "店舗順"
	case 2
		xHyoji_jun = "金額順"
	case 3
		xHyoji_jun = "客数順"
	case 4
		xHyoji_jun = "客単価順"
	case else
		xHyoji_jun = ""
	end select
	
	
	'表示金額
	select case cint(apstrReqUriage)
	case 1
		xHyoji_joken = "純売上(税込)"
	case 2
		xHyoji_joken = "純売上(税抜)"
	case 3
		xHyoji_joken = "総売上(税込)"
	case 4
		xHyoji_joken = "総売上(税抜)"
	case else
		xHyoji_joken = ""
	end select	
	
%>
<!-- ページ遷移用hidden -->
  <input type="hidden" name="hidSelPos" value="<%=xSelectIdx%>">
<!-- 検索条件表示部 -->
  <br>
  <div style="width:885px;">
	<div class="divMeisaiFrame">
	<table>
	<colgroup>
	    <col width="60px">
	    <col />
	</colgroup>
		<tr>
			<td>対象期間</td>
			<td>：&nbsp;&nbsp;<%=apstrLoopHeader & apstrYoubi%></td>
		</tr>
		<tr>
			<td>表示条件</td>
			<td>：&nbsp;&nbsp;<%=xHyoji_joken%></td>
		</tr>		
		<tr>
			<td>表示順</td>
			<td>：&nbsp;&nbsp;<%=xHyoji_jun%></td>
		</tr>	
	</table>
	</div>
	
	<!-- PDF出力ﾎﾞﾀﾝ表示 -->
	<br>
	<table style="display:block;">
		<tr>
	      <td style="display:block;">
	        <img src="<%=G_CON_IMG_BTN_DATA_PDF%>" class="img_button" id="btnOutPDFTenpo" alt="PDF出力"
	           onclick="asjOutPDFOnClick();" />
	      </td>	      
		</tr>
	</table>
	</div>

	<!-- 引継用隠し項目 -->
	<input type="hidden" name="hidWkCreateDate" value="<%=apstrSysDate%>">
	<input type="hidden" name="hidselTenpo" value="<%=apstrReqSelTenpoCd%>">
	<input type="hidden" name="hidDispHeader" value="<%=apstrLoopHeader%>">
	<input type="hidden" name="hidDispYoubi" value="<%=apstrYoubi%>">
	<input type="hidden" name="hidZennenKbn" value="<%=apintZennenKbn%>">
	<input type="hidden" name="hidFlgDispGokei" value="<%=apblnFlgDispGokei%>">
	<input type="hidden" name="hidFlgDispRuikei" value="<%=apblnFlgDispRuikei%>">
<%
end sub
%>

<%
Sub asMakeMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMakeMeisaiHTML() 
'*  機能概要　: 明細HTML作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.16 新規作成 by 佐藤
'*            : Rev 13.1.22 直営/FC別の表示機能追加 by 井上
'*          　: Rev 24.9.11 V2A9-1027 売上報告書への人件費率追加（s-1314） by 吉田
'************************************************************************

Dim xBGColor     '明細背景色

dim xIdx

Dim xRowIdx
	'初期化
	xRowIdx = 0

Dim xShintenFlg

Dim xMeisai(16)			'明細行
Dim xMeisaiR(16)		'明細累計行


Dim xGyotaiSum(16)		'業態（地区）計
Dim xGyotaiSum_K(16)	'業態（地区）計（既存）
Dim xGyotaiSumR(16)		'業態（地区）累計
Dim xGyotaiSumR_K(16)	'業態（地区）累計（既存）

Dim xShintenCnt			'新店数
Dim xShintenCnt_K		'新店数（企業）
Dim xShintenCnt_S		'新店数（総合計）

Dim xKigyoSum(16)		'企業計
Dim xKigyoSum_K(16)		'企業計（既存）
Dim xKigyoSumR(16)		'企業累計
Dim xKigyoSumR_K(16)	'企業累計（既存）

Dim xSogokei(16)		'総合計
Dim xSogokei_K(16)		'総合計（既存）
Dim xSogokeiR(16)		'総合累計
Dim xSogokeiR_K(16)		'総合累計（既存）


Dim xGyotaiChangeFlg
Dim xGyotaiCd
Dim xGyotaiNm

Dim xKigyoChangeFlg
Dim xKigyoCd
Dim xKigyoNm
Dim xKigyoNm_H

Dim xMaxCol
Dim xRowspan
Dim xDate
Dim xDate_F
Dim xDate_T

Dim xSort
Dim xDispRuikei
Dim xTablewidth
Dim xTdwidth1
Dim xTdwidth2
Dim xClass
Dim xGokeiSetFlg

	'表示金額
	select case cint(apintReqSort)
	case 1
		xSort = "【 地区別 】"
	case 2
		xSort = "【 業態別 】"
	case 3
		xSort = "【 店舗別 】"
	case 4
		xSort = "【 直営／ＦＣ別 】"		
	case else
		xSort = ""
	end select	
	
	'SQL実行
	objConn.CommandTimeout = SQL_TIMEOUT
	objRS.Open apstrSql,objConn,3

	'ｴﾗｰ時は即関数を抜ける
	if err<>0 then
		call asErrorHTML(SQL_NG)
		exit sub
	end if
	
	
	if objRS.EOF = true then
		'検索データ無し
		call asErrorHTML(SQL_DATA_NONE)
		exit sub
		
	else
	'該当データあり
	
		if (apblnFlgDispRuikei)then
		'累計あり
			xRowspan = 2
			xDispRuikei = "※上段(白)：日計&nbsp;&nbsp;&nbsp;&nbsp;下段(黄)：累計"
			xClass = "cell_left"
		else
		'累計なし
			xRowspan = 1
			xDispRuikei = ""
			xClass = "cell_center"
		end if
	
		if (apintFormat = 0) then
		'№1
			xTablewidth = "1380px"
			xTdwidth1 = "250px"
			xTdwidth2 = "1070px"
		else
		'№2,№3
			xTablewidth = "1450px"
			xTdwidth1 = "247px"
			xTdwidth2 = "1143px"

		end if
		
		'初期化
		xGyotaiChangeFlg = 0
		xKigyoChangeFlg = 0
		xGokeiSetFlg = 0
		xShintenCnt = 0
		xShintenCnt_K = 0
		xShintenCnt_S = 0
%>
	<form name="frmMeisai">
<!-- 検索条件部作成 -->
	<% Call asMakeKensakuInfoHTML %>
	
	
<!-- 明細部 -->
	<br>

	<table width="<%= xTablewidth %>">
		<tr>
			<td width="<%= xTdwidth1 %>" class="cell_left">&nbsp;&nbsp;<%= xSort %></td>
			<td width="<%= xTdwidth2 %>" class="cell_left">
				<table width="100%">
					<tr>
						<td width="100%" class="cell_left">&nbsp;&nbsp;<%=xDispRuikei %></td>
					</tr>						
				</table>			
			</td>
		</tr>
	</table>
	
	

	<div id="divMeisaiTable">
		<table width="<%= xTablewidth %>" class="tbl_radius tbl_shadow tbl_center">
		<colgroup>
			<col width="330px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<% 	if (apintFormat = 1) Or (apintFormat = 2) then '【№2】【№3】%>
			<col width="70px" />
			<% 	end if %>

		</colgroup>

			<!-- タイトル部 -->
			<tr>
				<td class="cell_header cell_center" nowrap>店舗</td>
				<td class="cell_header cell_center" nowrap>売上予算</td>
				<td class="cell_header cell_center" nowrap>売上実績</td>
				<td class="cell_header cell_center" nowrap>予算比</td>

			<% 	Select Case apintFormat
                Case 0
			    '【№1】
				xMaxCol = 14
			%>
			<!-- №1 -->
				<td class="cell_header cell_center" nowrap>平均売上</td>
				<td class="cell_header cell_center" nowrap>前年実績</td>
				<td class="cell_header cell_center" nowrap>前年比</td>
				<td class="cell_header cell_center" nowrap>客数</td>
				<td class="cell_header cell_center" nowrap>客単価</td>
				<td class="cell_header cell_center" nowrap>予定<br>労働H</td>
				<td class="cell_header cell_center" nowrap>実働<br>労働H</td>
				<td class="cell_header cell_center" nowrap>予算比</td>
				<td class="cell_header cell_center" nowrap>予定<br>人時売上</td>
				<td class="cell_header cell_center" nowrap>実績<br>人時売上</td>
				<td class="cell_header cell_center" nowrap>予算比</td>
				<td class="cell_header cell_center" nowrap>回転率</td>
				
			<% 	Case 1
			    '【№2】
				xMaxCol = 15
			%>
			<!-- №2 -->
				<td class="cell_header cell_center" nowrap>前年実績</td>
				<td class="cell_header cell_center" nowrap>前年比</td>
				<td class="cell_header cell_center" nowrap>客数</td>
				<td class="cell_header cell_center" nowrap>前年客数</td>
				<td class="cell_header cell_center" nowrap>客数<br>前年比</td>
				<td class="cell_header cell_center" nowrap>人件費</td>
				<td class="cell_header cell_center" nowrap>実働<br>労働H</td>
				<td class="cell_header cell_center" nowrap>前年<br>実働H</td>
				<td class="cell_header cell_center" nowrap>労働時間<br>差異</td>
				<td class="cell_header cell_center" nowrap>仕入金額</td>
				<td class="cell_header cell_center" nowrap>仕入率</td>
				<td class="cell_header cell_center" nowrap>粗利</td>
				<td class="cell_header cell_center" nowrap>粗利率</td>
		
			<% 	Case 2
			    '【№3】
				xMaxCol = 16
			%>
			<!-- №3 -->
				<td class="cell_header cell_center" nowrap>前年実績</td>
				<td class="cell_header cell_center" nowrap>前年比</td>
				<td class="cell_header cell_center" nowrap>客数</td>
				<td class="cell_header cell_center" nowrap>前年客数</td>
				<td class="cell_header cell_center" nowrap>客数<br>前年比</td>
				<td class="cell_header cell_center" nowrap>人件費</td>
				<td class="cell_header cell_center" nowrap>人件費率</td>
				<td class="cell_header cell_center" nowrap>実働<br>労働H</td>
				<td class="cell_header cell_center" nowrap>前年<br>実働H</td>
				<td class="cell_header cell_center" nowrap>労働時間<br>差異</td>
				<td class="cell_header cell_center" nowrap>仕入金額</td>
				<td class="cell_header cell_center" nowrap>仕入率</td>
				<td class="cell_header cell_center" nowrap>粗利</td>
				<td class="cell_header cell_center" nowrap>粗利率</td>
		
			<% 	End Select %>
				
			</tr>
		
<%  

		do until objRS.eof
		
			'新店ﾌﾗｸﾞセット
			if (objRS.Fields("新店ﾌﾗｸﾞ").Value = "1") then
				xShintenFlg = "*"
			else
				xShintenFlg = "&nbsp;&nbsp;"
			end if
			
			
			'*********************************************
			'      総合計のデータを保存 
			'*********************************************
			if (apblnFlgDispGokei) and (xGokeiSetFlg = 0) then
				
				xShintenCnt_S = objRS.Fields("新店数全合計").Value
				
				'-------------------------------------------------
				'     総合計(○○全合計)
				'-------------------------------------------------
				call asSetSumItem(xSogokei, "", "", COLNM_ZENGOKEI)
			
				'-------------------------------------------------
				'     累計総合計(累計○○全合計)
				'-------------------------------------------------
				call asSetSumItem(xSogokeiR, "", COLNM_RUIKEI, COLNM_ZENGOKEI)
				
				'-------------------------------------------------
				'     既存総合計(既存○○全合計)
				'-------------------------------------------------
				call asSetSumItem(xSogokei_K, COLNM_KIZON, "", COLNM_ZENGOKEI)
				
				'-------------------------------------------------
				'     既存累計総合計(既存累計○○全合計)
				'-------------------------------------------------
				call asSetSumItem(xSogokeiR_K, COLNM_KIZON, COLNM_RUIKEI, COLNM_ZENGOKEI)
			
				xGokeiSetFlg = 1
				
			end if
			

			'*********************************************
			'      業態計のデータを保存 
			'*********************************************
			if (xGyotaiChangeFlg = 0) then
				
				xGyotaiChangeFlg = 1
				xShintenCnt = 0
				
				'SVRﾛｸﾞｲﾝ時、店舗別の場合は企業が変わってもｷｰﾌﾞﾚｲｸしない
				If apstrProcIdExtention = "3" and apintReqSort = 3 Then
					xRowIdx = xRowIdx	
				Else
					xRowIdx = 0	
				End If
				
				xGyotaiCd = objRS.Fields("業態CD").Value
				xGyotaiNm = objRS.Fields("業態名称").Value	
			
				'-------------------------------------------------
				'     業態計(○○合計)
				'-------------------------------------------------
				 call asSetSumItem(xGyotaiSum, "", "", COLNM_GOKEI)
				

				'-------------------------------------------------
				'     業態累計(累計○○合計)
				'-------------------------------------------------
				if (apblnFlgDispRuikei) then 
				'累計あり
					call asSetSumItem(xGyotaiSumR, "", COLNM_RUIKEI, COLNM_GOKEI)
				end if
				
				
				'前年実績表示ﾌﾗｸﾞ(0:非表示 1:表示)
				if (apintZennenKbn = 1) then

					'-------------------------------------------------
					'     既存業態計(既存○○合計)
					'-------------------------------------------------
					'新店数合計
					xShintenCnt = objRS.Fields("新店数合計").Value
					call asSetSumItem(xGyotaiSum_K, COLNM_KIZON, "", COLNM_GOKEI)
					
					'-------------------------------------------------
					'     既存累計業態計(既存累計○○合計)
					'-------------------------------------------------
					if (apblnFlgDispRuikei) then 
					'累計あり
						call asSetSumItem(xGyotaiSumR_K, COLNM_KIZON, COLNM_RUIKEI, COLNM_GOKEI)
					end if					
					
				end if
				
				
				'*********************************************
				'      企業計のデータを保存 
				'*********************************************
				if (xKigyoChangeFlg = 0) then

					xKigyoChangeFlg = 1
					xShintenCnt_K = 0
					
					'SVRﾛｸﾞｲﾝ時、店舗別の場合は企業が変わってもｷｰﾌﾞﾚｲｸしない
					If apstrProcIdExtention = "3" and apintReqSort = 3 Then
						xRowIdx = xRowIdx	
					Else
						xRowIdx = 0	
					End If
					
					xKigyoCd = objRS.Fields("企業CD").Value
					xKigyoNm = objRS.Fields("企業名称").Value
					xKigyoNm_H = objRS.Fields("企業ヘッダ名称").Value

				
					'-------------------------------------------------
					'     企業計(○○企業合計)
					'-------------------------------------------------				
					call asSetSumItem(xKigyoSum, "", "", COLNM_K_GOKEI)

					'-------------------------------------------------
					'     累計企業計(累計○○企業合計)
					'-------------------------------------------------
					if (apblnFlgDispRuikei) then 
						call asSetSumItem(xKigyoSumR, "", COLNM_RUIKEI, COLNM_K_GOKEI)
					end if			
				
					'前年実績表示ﾌﾗｸﾞ(0:非表示 1:表示)
					if (apintZennenKbn = 1) then

						xShintenCnt_K = objRS.Fields("新店数企業合計").Value

						'-------------------------------------------------
						'     既存企業計(既存○○企業合計)
						'-------------------------------------------------
						call asSetSumItem(xKigyoSum_K, COLNM_KIZON, "", COLNM_K_GOKEI)
						
						'-------------------------------------------------
						'     既存累計企業計(既存累計○○企業合計)
						'-------------------------------------------------
						if (apblnFlgDispRuikei) then 
							call asSetSumItem(xKigyoSumR_K, COLNM_KIZON, COLNM_RUIKEI, COLNM_K_GOKEI)
						end if							
						
					end if
					
					'-------------------------------------------------
					'     企業名ヘッダ(企業ﾌﾞﾚｲｸ時のみ表示)
					'-------------------------------------------------							
					%>			
					<% 'ｼﾞｰｻﾞｰのみ企業名の行を表示 %>
					<% 	if (apstrProcIdExtention = "1" or apstrProcIdExtention = "2") then %>
						<tr>
							<td class="sub_cell_header cell_left" colspan="<%=xMaxCol + 2%>"><%=xKigyoNm_H%></td>
						</tr>
					<% 	end if
								
				end if
				
			%>		
			
			<% 
			'-------------------------------------------------
			'     業態名(地区名、直営FC企業名)ヘッダ
			'-------------------------------------------------							
			%>			
			<% '業態別（地区別、直営FC別）の場合のみ、業態（地区、直営FC）ヘッダ行を表示する %>
			<% 	if (apintReqSort <> 3) then 
				xRowIdx = xRowIdx + 1
					if (apintReqSort = 4 and (clng(xGyotaiCd) = 0 or clng(xGyotaiCd) = 999999999)) then
			%>
				<tr>
					<td class="cell_field_odd cell_left" colspan="<%=xMaxCol + 2%>"><%=xGyotaiNm%></td>
				</tr>
			<%
					else
			%>
				<tr>
					<td class="cell_field_odd cell_left" colspan="<%=xMaxCol + 2%>">(<%=xGyotaiCd%>)&nbsp;<%=xGyotaiNm%></td>
				</tr>
			    <% 	end if %>			
			<% 	end if %>
				
		<% 	end if 
			
			%>
			
			<% 
			
			'背景色を設定
			xBGColor = "cell_field_even" '黄色
			
			if xRowIdx mod 2 = 0 then
				'偶数行は背景色を変更
				xBGColor = "cell_field_odd" '白色
			end if			
			
			xRowIdx = xRowIdx + 1	
			
			
			'-------------------------------------------------
			'     店舗明細
			'-------------------------------------------------
			call asSetSumItem(xMeisai, "", "", "")
			
			
			if (apblnFlgDispRuikei) then 
			'累計あり
				call asSetSumItem(xMeisaiR, "", COLNM_RUIKEI, "")
			end if
			
									
			%>	 
			<tr>
				<%	if (apblnFlgDispRuikei) then 
				'累計あり
					xDate_F = "&nbsp;"
					xDate_T = "&nbsp;"
					xDate = ""
					
					if (objRS.Fields("開始日").Value <> "") then
						xDate_F = left(objRS.Fields("開始日").Value,4) & "年" & mid(objRS.Fields("開始日").Value,6,2) & "月" & right(objRS.Fields("開始日").Value,2) & "日"
						xDate = "～"
					end if
					
					if (objRS.Fields("終了日").Value <> "") then
						if (xDate = "") then
							xDate = "～"
						end if
						xDate_T = left(objRS.Fields("終了日").Value,4) & "年" & mid(objRS.Fields("終了日").Value,6,2) & "月" & right(objRS.Fields("終了日").Value,2) & "日"
					end if				
				
					xBGColor = "cell_field_odd" '白色
				
				%>
				<td class="cell_field_odd cell_left" rowspan = "2">
					<table width="100%" height="40px">
						<!-- 店舗 -->
						<tr>
							<td width="100%" colspan="3" class="cell_left"><%=xShintenFlg %>&nbsp;<%=objRS.Fields("店舗CD").Value %>&nbsp;<%=objRS.Fields("店舗名称").Value %></td>
						</tr>						
						<!-- 開始～終了日付 -->
						<tr>
							<td width="160px" class="cell_left"><%=xDate_F %></td>
							<td width="10px" class="cell_left"><%=xDate %></td>
							<td width="160px" class="cell_left"><%=xDate_T %></td>
						</tr>
					</table>
				</td>
				
				<% else %>
				<% '累計なし%>
					<!-- 店舗 -->
					<td class="<%=xBGColor%> cell_left"><%=xShintenFlg %>&nbsp;<%=objRS.Fields("店舗CD").Value %>&nbsp;<%=objRS.Fields("店舗名称").Value %></td>
				
				<%	end if %>
				
				<!-- 明細項目セット -->
				<% for xIdx = 0 to xMaxCol %>
					<td class="<%=xBGColor%> cell_right"><%=xMeisai(xIdx)%></td>
				<% next %>
					
			</tr>

			
			<%	if (apblnFlgDispRuikei) then %>
				<% '累計あり
					
					xDate_F = ""
					xDate_T = ""
					xDate = ""
					
					if (objRS.Fields("開始日").Value <> "") then
						xDate_F = left(objRS.Fields("開始日").Value,4) & "年" & mid(objRS.Fields("開始日").Value,6,2) & "月" & right(objRS.Fields("開始日").Value,2) & "日"
						xDate = "～"
					end if
					
					if (objRS.Fields("終了日").Value <> "") then
						if (xDate = "") then
							xDate = "～"
						end if
						xDate_T = left(objRS.Fields("終了日").Value,4) & "年" & mid(objRS.Fields("終了日").Value,6,2) & "月" & right(objRS.Fields("終了日").Value,2) & "日"
					end if					
			
				%>
				<% 
				'-------------------------------------------------
				'     店舗明細(累計行)			
				'-------------------------------------------------							
				%>				
				<tr>
				
				<!-- 累計明細項目セット -->
				<% for xIdx = 0 to xMaxCol %>
					<td class="cell_field_even cell_right"><%=xMeisaiR(xIdx)%></td>
				<% next %>
				
				</tr>
			
			<% end if %>
			
	 
			<%	objRS.MoveNext %>
		
			<%	if (objRS.eof = false) then
			

				'*********************************************
				'     業態計のデータを表示
				'*********************************************
				'業態別（地区別、直営FC別）の場合のみ、業態計（地区計、直営FC計）・企業計の行を表示する
				if (apintReqSort <> 3) then

					 '業態が変わったら業態計を表示する
					if (cstr(Right("0000000" + cstr(xKigyoCd), 8) & Right("0000" + cstr(xGyotaiCd), 4)) <> cstr(Right("0000000" + cstr(objRS.Fields("企業CD").Value), 8) & Right("0000" + cstr(objRS.Fields("業態CD").Value), 4))) then
						
						call asSet_Gokeigyo(xGyotaiNm,xMaxCol,xGyotaiSum,xGyotaiSumR,xGyotaiSum_K,xGyotaiSumR_K,xShintenCnt,"計")
						xGyotaiChangeFlg = 0
												
					end if
					
				else
					'店舗の場合、企業が変わったらﾌﾗｸﾞを戻す
					if (clng(xKigyoCd) <> clng(objRS.Fields("企業CD").Value)) then
						xGyotaiChangeFlg = 0
					end if
				end if 
			
				'*********************************************
				'     企業計のデータを表示
				'*********************************************
								 
				'企業が変わったら企業計を表示(ｼﾞｰｻﾞｰのみ)
				if (apstrProcIdExtention = "1" or apstrProcIdExtention = "2") then
					if (clng(xKigyoCd) <> clng(objRS.Fields("企業CD").Value)) then
						call asSet_Gokeigyo(xKigyoNm,xMaxCol,xKigyoSum,xKigyoSumR,xKigyoSum_K,xKigyoSumR_K,xShintenCnt_K,"計")
						xKigyoChangeFlg = 0
					end if 
				end if
				
				'本部ﾛｸﾞｲﾝ時に直営FC別を指定時はFC店からデータを取り直す
				if apintReqSort = 4 then
					if CLng(xGyotaiCd) <> 0 then
						xKigyoChangeFlg = 0
					end if
				end if
				
				'SVRの場合、企業計は表示しないが、企業が変わったらキーブレイクする
				If apstrProcIdExtention = "3" Then
					If (CLng(xKigyoCd) <> CLng(objRS.Fields("企業CD").Value)) Then
						xKigyoChangeFlg = 0
					End If
				End If
				
			else 
			'最終データ
			
				'*********************************************
				'     業態計のデータを表示
				'*********************************************
				'業態別（地区別、直営FC別）の場合のみ、業態計（地区、直営FC）の行を表示する
				 if (apintReqSort <> 3) then 
				
					call asSet_Gokeigyo(xGyotaiNm,xMaxCol,xGyotaiSum,xGyotaiSumR,xGyotaiSum_K,xGyotaiSumR_K,xShintenCnt,"計")

				end if
				
				'*********************************************
				'     企業計のデータを表示(SVRﾛｸﾞｲﾝ時除く)
				'*********************************************
				if apstrProcIdExtention <> "3" then
					if apintReqSort <> 4 then
						call asSet_Gokeigyo(xKigyoNm,xMaxCol,xKigyoSum,xKigyoSumR,xKigyoSum_K,xKigyoSumR_K,xShintenCnt_K,"計")
					else
						'FC店計はFC企業が複数の場合のみ出力
						if apblnFlgDispFCGokei = True then
							call asSet_Gokeigyo("FC店",xMaxCol,xKigyoSum,xKigyoSumR,xKigyoSum_K,xKigyoSumR_K,xShintenCnt_K,"計")
						end if
					end if
				end if
					
				'*********************************************
				'     総合計のデータを表示
				'*********************************************							
				if (apblnFlgDispGokei) then 
					if (apblnFlgDispRuikei) then
						'○○全合計
						'累計○○全合計
						call asMakeHTML_SumR("", "総&nbsp;合&nbsp;計",xMaxCol,xSogokei, xSogokeiR, "sub_cell_header cell_center","cell_center","") 
					else
						'○○全合計
						call asMakeHTML_Sum("", "総&nbsp;合&nbsp;計", xMaxCol, xSogokei, "sub_cell_header cell_center","cell_center","")					
					end if
			
			
					'-------------------------------------------------
					'     既存総合計
					'-------------------------------------------------							
					if (apintZennenKbn = 1) and (apintReqKizon <> 0) and (xShintenCnt_S <> "0") then 
				
						if (apblnFlgDispRuikei) then
							'既存○○全合計
							'既存累計○○全合計
							call asMakeHTML_SumR("", "総&nbsp;合&nbsp;計&nbsp;(既存店)",xMaxCol,xSogokei_K, xSogokeiR_K, "sub_cell_header cell_center","cell_center","注）") 
						else
							'既存○○全合計
							call asMakeHTML_Sum("", "総&nbsp;合&nbsp;計&nbsp;(既存店)", xMaxCol, xSogokei_K, "sub_cell_header cell_center","cell_center","注）")					
						end if

					end if				
				end if

				if (apintReqKizon = 1) then
				%>
					<tr>
						<td colspan ="<%=xMaxCol%>">注) * 印の店舗については、集計されていません</td>
					</tr>
				<%
				elseif (apintReqKizon = 2) then
				%>
					<tr>
						<td colspan ="<%=xMaxCol%>">注) * 印の店舗については、前期/当期が共に営業期間の実績のみを集計しています</td>
					</tr>
				
				<%				
				end if 
				
				If CInt(apintFormat) = 1 Or CInt(apintFormat) = 2 Then 'No.2/No.3ﾌｫｰﾏｯﾄ時 %>
					<tr>
						<td colspan ="<%=xMaxCol%>">注）仕入金額には経費科目を含みます</td>
					</tr>
<%				End If	
		
			end if %>
	<% loop %>

	<%	
	end if
	
	
	objRS.Close
	
 %>

		</table>
	</div>
</form>
  

<!-- 詳細分析ﾎﾞﾀﾝを表示する -->
<script language="javascript">
<!--
	// 詳細分析ボタンを表示
	asjSetImgBunsekiDisplay(1);	// 詳細分析ボタン

-->
</script>

<%
end sub
%>

<%
Sub asSetSumItem(pItem(), pKizonNm, pRuikeiNm, pGokeiNm)
'************************************************************************
'*  関数名　　: Sub asSetSumItem() 
'*  機能概要　: 明細表示項目セット
'*  引数　　　: pItem:セット項目(配列)、pKizonNm:既存列名、pRuikeiNm:累計列名、pGokeiNm:合計列名
'*  備考　　　:
'*  更新履歴　: Rev 11.6.16 新規作成 by 佐藤
'*          　: Rev 24.9.11 V2A9-1027 売上報告書への人件費率追加（s-1314） by 吉田
'************************************************************************
%>
<%
		'売上予算
		pItem(0) = cfChgKingaku(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_URI_Y & pGokeiNm).Value)
		'売上実績
		pItem(1) = cfChgKingaku(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_URI_J & pGokeiNm).Value)
		'売上予算比
		pItem(2) = cfRoundFormatNumber(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_URI_YOSANHI & pGokeiNm).Value,1)

		Select Case apintFormat
        Case 0
		'【№1】

			pItem(3)  = cfChgKingaku(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_HEIKIN & pGokeiNm).Value)					'平均売上
			pItem(4)  = cfChgKingaku(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_ZEN_J & pGokeiNm).Value)						'前年実績
			pItem(5)  = cfRoundFormatNumber(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_URI_ZEN_H & pGokeiNm).Value,1)		'売上前年比
			pItem(6)  = cfChgKingaku(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_KYAKUSU & pGokeiNm).Value)					'客数
			pItem(7)  = cfChgKingaku(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_KYAKUTANKA & pGokeiNm).Value)				'客単価
			pItem(8)  = cfRoundFormatNumber(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_Y_RODOJIKAN & pGokeiNm).Value,2)		'予定労働時間
			pItem(8)  = FormatNumber(pItem(8),2,-1,0,-1)																	'予定労働時間フォーマット
			pItem(9)  = cfRoundFormatNumber(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_J_RODOJIKAN & pGokeiNm).Value,2)		'実労働時間
			pItem(9)  = FormatNumber(pItem(9),2,-1,0,-1)																	'実労働時間フォーマット
			pItem(10) = cfRoundFormatNumber(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_R_YOSANHI & pGokeiNm).Value,1)		'労働予算比
			pItem(11) = cfChgKingaku(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_Y_JINJIURI & pGokeiNm).Value)				'予定人時売上
			pItem(12) = cfChgKingaku(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_J_JINJIURI & pGokeiNm).Value)			    '実績人時売上
			pItem(13) = cfRoundFormatNumber(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_JINJIURI_YOSANHI & pGokeiNm).Value,1)	'人時売上予算比
			pItem(14) = cfRoundFormatNumber(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_KAITENRITU & pGokeiNm).Value,3)		'回転率	
				
		Case 1
		'【№2】
					
			pItem(3)  = cfChgKingaku(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_ZEN_J & pGokeiNm).Value)						'前年実績
			pItem(4)  = cfRoundFormatNumber(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_URI_ZEN_H & pGokeiNm).Value,1)		'売上前年比
			pItem(5)  = cfChgKingaku(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_KYAKUSU & pGokeiNm).Value)					'客数
			pItem(6)  = cfChgKingaku(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_ZEN_KYAKUSU & pGokeiNm).Value)				'前年客数
			pItem(7)  = cfRoundFormatNumber(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_KYAKUSU_ZEN_H & pGokeiNm).Value,1)	'客数前年比
			pItem(8)  = cfChgKingaku(Fix(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_JINKENHI & pGokeiNm).Value))				'人件費
			pItem(9)  = cfRoundFormatNumber(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_J_RODOJIKAN & pGokeiNm).Value,2)		'実労働時間
			pItem(9)  = FormatNumber(pItem(9),2,-1,0,-1)																	'実労働時間フォーマット
			pItem(10) = cfRoundFormatNumber(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_ZEN_J_RODOJIKAN & pGokeiNm).Value,2)	'前年実労働時間
			pItem(10) = FormatNumber(pItem(10),2,-1,0,-1)																	'前年実労働時間フォーマット
			pItem(11) = cfRoundFormatNumber(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_RODOJIKANSAI & pGokeiNm).Value,2)		'労働時間差異
			pItem(11) = FormatNumber(pItem(11),2,-1,0,-1)																	'労働時間差異フォーマット
			pItem(12) = cfChgKingaku(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_SHIIRE & pGokeiNm).Value)					'仕入
			pItem(13) = cfRoundFormatNumber(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_SHIIRERITU & pGokeiNm).Value,1)		'仕入率
			pItem(14) = cfChgKingaku(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_HYOJUNARARI & pGokeiNm).Value)				'標準粗利
			pItem(15) = cfRoundFormatNumber(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_HYOJUNARARIRITU & pGokeiNm).Value,1)	'標準粗利率	
    		
		Case 2
		'【№3】
					
			pItem(3)  = cfChgKingaku(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_ZEN_J & pGokeiNm).Value)						'前年実績
			pItem(4)  = cfRoundFormatNumber(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_URI_ZEN_H & pGokeiNm).Value,1)		'売上前年比
			pItem(5)  = cfChgKingaku(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_KYAKUSU & pGokeiNm).Value)					'客数
			pItem(6)  = cfChgKingaku(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_ZEN_KYAKUSU & pGokeiNm).Value)				'前年客数
			pItem(7)  = cfRoundFormatNumber(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_KYAKUSU_ZEN_H & pGokeiNm).Value,1)	'客数前年比
			pItem(8)  = cfChgKingaku(Fix(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_JINKENHI & pGokeiNm).Value))				'人件費
			pItem(9)  = cfRoundFormatNumber(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_JINKENHIRITU & pGokeiNm).Value,1)		'人件費率
			pItem(10)  = cfRoundFormatNumber(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_J_RODOJIKAN & pGokeiNm).Value,2)		'実労働時間
			pItem(10)  = FormatNumber(pItem(10),2,-1,0,-1)																	'実労働時間フォーマット
			pItem(11) = cfRoundFormatNumber(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_ZEN_J_RODOJIKAN & pGokeiNm).Value,2)	'前年実労働時間
			pItem(11) = FormatNumber(pItem(11),2,-1,0,-1)																	'前年実労働時間フォーマット
			pItem(12) = cfRoundFormatNumber(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_RODOJIKANSAI & pGokeiNm).Value,2)		'労働時間差異
			pItem(12) = FormatNumber(pItem(12),2,-1,0,-1)																	'労働時間差異フォーマット
			pItem(13) = cfChgKingaku(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_SHIIRE & pGokeiNm).Value)					'仕入
			pItem(14) = cfRoundFormatNumber(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_SHIIRERITU & pGokeiNm).Value,1)		'仕入率
			pItem(15) = cfChgKingaku(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_HYOJUNARARI & pGokeiNm).Value)				'標準粗利
			pItem(16) = cfRoundFormatNumber(objRS.Fields(pKizonNm & pRuikeiNm & COLNM_HYOJUNARARIRITU & pGokeiNm).Value,1)	'標準粗利率			

		End Select
			
end sub
%>

<%
Sub asSet_Gokeigyo(pDispNm, pMaxCol, pItem(),pItemR(),pItem_K(),pItemR_K(),pShintenCnt, pGokeiNm)
'************************************************************************
'*  関数名　　: Sub asSet_Gokeigyo() 
'*  機能概要　: 合計行セット
'*  引数　　　: pDispNm:表示項目、pMaxCol:Max列数、pItem():項目値(配列)、
'*  　　　　　: pItemR():累計項目値(配列)、pShintenCnt():新店数、pGokeiNm:合計タイトル
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.16 新規作成 by 佐藤
'************************************************************************

		'-------------------------------------------------
		'     合計を表示
		'-------------------------------------------------	
		if (apblnFlgDispRuikei) then
		'累計あり
			'○○合計
			'累計○○合計
			call asMakeHTML_SumR(pDispNm, pGokeiNm ,pMaxCol,pItem, pItemR, "sub_cell_field cell_left cell_left","cell_left","") 
		else
		'累計なし
			'○○合計
			call asMakeHTML_Sum(pDispNm, pGokeiNm ,pMaxCol,pItem,"sub_cell_field cell_left cell_left","cell_left","") 
		end if

		'-------------------------------------------------
		'     既存計を表示
		'-------------------------------------------------							
		 '前年実績表示ﾌﾗｸﾞ(0:非表示 1:表示)、かつ既存店表示、かつ新店数合計が0以外の場合のみ
		if (apintZennenKbn = 1) and (apintReqKizon <> 0) and (pShintenCnt <> "0") then 

			if (apblnFlgDispRuikei) then
				'既存○○合計
				'既存累計○○合計
				call asMakeHTML_SumR(pDispNm, pGokeiNm & "(既存店)", pMaxCol,pItem_K, pItemR_K, "sub_cell_field cell_left cell_left","cell_left","注）") 
			else
				'既存○○合計
				call asMakeHTML_Sum(pDispNm, pGokeiNm & "(既存店)", pMaxCol, pItem_K, "sub_cell_field cell_left cell_left","cell_left","注）") 
			end if
		end if 	

end sub
%>

<%
Sub asMakeHTML_Sum(pDispNm, pGokeiNm, pMaxCol, pItem(), pClassNm, pAlign, pKizon)
'************************************************************************
'*  関数名　　: Sub asMakeHTML_Sum() 
'*  機能概要　: 合計行のHTML作成
'*  引数　　　: pDispNm:表示項目、pGokeiNm:合計タイトル、pMaxCol:Max列数、pItem():項目値(配列)、
'*  　　　　　: pClassNm:クラス値、pAlign:文字位置、pKizon:既存店注意書き
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.16 新規作成 by 佐藤
'************************************************************************
Dim xIdx
%>	
	<tr>
		<td class="<%=pClassNm%>">
			<table>
				<tr>
					<td width="310" class="<%=pAlign%>"><%=pDispNm%>&nbsp;<%=pGokeiNm%></td>
					<td width="20" class="cell_right"><%=pKizon%></td>
				</tr>
			</table>
		</td>
		<% for xIdx = 0 to pMaxCol %>
			<td class="<%=pClassNm%> cell_right"><%=pItem(xIdx)%></td>
		<% next %>
	</tr>	

<%
end sub
%>

<%
Sub asMakeHTML_SumR(pDispNm, pGokeiNm, pMaxCol, pItem(),pItemR(), pClassNm, pAlign, pKizon)
'************************************************************************
'*  関数名　　: Sub asMakeHTML_SumR() 
'*  機能概要　: 合計行のHTML作成（累計用）
'*  引数　　　: pDispNm:表示項目、pGokeiNm:合計タイトル、pMaxCol:Max列数、pItem():項目値(配列)、
'*  　　　　　: pItemR():累計項目値(配列)、pClassNm:クラス値、pAlign:文字位置、pKizon:既存店注意書き
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.16 新規作成 by 佐藤
'************************************************************************
Dim xIdx

%>	
	<tr>
		<td class="<%=pClassNm%>" rowspan="2">
			<table>
				<tr>
					<td width="310" class="<%=pAlign%>"><%=pDispNm%>&nbsp;<%=pGokeiNm%></td>
					<td width="20" class="cell_right"><%=pKizon%></td>
				</tr>
			</table>
		</td>
		<% for xIdx = 0 to pMaxCol %>
			<td class="cell_field_odd cell_right"><%=pItem(xIdx)%></td>
		<% next %>
	</tr>	

	<tr>
		<% for xIdx = 0 to pMaxCol %>
			<td class="cell_field_even cell_right"><%=pItemR(xIdx)%></td>
		<% next %>
	</tr>
<%
end sub
%>
<%
'************************************************************************
'*	関数名	  : afDecode
'*	機能概要  : デコード処理
'*	引数	  : デコード対象
'*	戻り値    : デコード後文字列
'*	備考	  :
'*	更新履歴  : Rev 11.6.16 新規作成 by 佐藤
'************************************************************************
Function afDecode(Byval vArgument)
    Const URI_DECODE = 5
    Dim objBASP
    
    Set objBASP = Server.CreateObject("BASP21")
    afDecode = objBASP.Base64(Request(vArgument),URI_DECODE)
End Function
%>
<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: ｴﾗｰCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.16 新規作成 by 佐藤
'************************************************************************
Dim xMsg  'エラーメッセージ

	select case pErr
	case SQL_DATA_NONE
	'「検索データはありませんでした」
		xMsg = MSG_INF007
	case SQL_DATA_DEL
		'「ユーザによりデータが削除されています<br>検索をやり直してください」
		xMsg = MSG_ERR002
	case 3
		'「対象期間の設定が異なりますので合計は表示できません<br>同一条件になるように条件を絞って検索してください」
		xMsg = MSG_ERR018
	case else
	'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
		xMsg = MSG_ERR001
	end select

	if cint(pErr)<>99 then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSysDate)
		end if
	end if

	'HTML作成
%>
<body>
    <form name="frmMeisai">
<%
	'明細表示時、ワークからの取得データなしの場合は検索部を表示する
	if apHeaderDispFlg = true and pErr = SQL_DATA_NONE then
		Call asMakeKensakuInfoHTML()
	end if %>
	
	<br>
	<table align="center" height="50px" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><%=xMsg%><strong></font></td></tr>
	</table>
  </form>
  
 <%  'DBｴﾗｰ時以外は詳細分析ボタンを表示する
	if cint(pErr)<>SQL_NG then %> 
		<script language="javascript">
		<!--
			asjSetImgBunsekiDisplay(1);	// 詳細分析ボタン
		-->
		</script>
<%	end if 

end sub
%>

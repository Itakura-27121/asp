<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名  : kensaku.asp
'*  機能概要    : 検索画面のデータ取得・画面表示
'*  備考        :
'*  更新履歴    : Rev 11.12.13 新規作成 by 神田
'*              : Rev 12.6.13  FL管理表からの遷移を追加 by 神田
'*              : Rev 12.9.14  新勤怠4次フェーズ対応 by 神田
'*              : Rev 14.07.25 勤怠シフト改修一次 by 樋野
'*              : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*              : Rev 15.1.16 勤怠シフト改修５次 by 内田
'*              : Rev 21.10.14 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************

Dim apstrUserId		'ユーザID
Dim aplngKigyoCd	'企業CD
Dim aplngTenpoCd	'店舗CD
Dim apstrKitenbi	'基点日
Dim apintMode		'0:通常 1:ｼﾞｰ機能
Dim apintTenpoKbn	'店舗区分(0:店舗 1:本部)
Dim apstrShiftStartTime()	'ｼﾌﾄ開始時間ﾃﾞｰﾀ
Dim aplngShiftStartTimeCnt	'ｼﾌﾄ開始時間ﾃﾞｰﾀ総数
Dim apstrKanriKubunData()	'管理区分検索結果データ
Dim aplngKanriKubunCnt		'管理区分検索データ総数
'初期表示用変数
Dim apstrDefaultJouken		'検索条件
Dim apstrDefaultHyojiJouken	'表示条件
Dim aplngDefaultFromYear	'年月日(FROM)年
Dim aplngDefaultFromMonth	'年月日(FROM)月
Dim aplngDefaultFromDay		'年月日(FROM)日
Dim aplngDefaultToYear		'年月日(TO)年
Dim aplngDefaultToMonth		'年月日(TO)月
Dim aplngDefaultToDay		'年月日(TO)日
Dim apintTargetDays         '年月日(日数)
Dim aplngDefaultCopyYearS	'複写先年(FROM)
Dim aplngDefaultCopyMonthS	'複写先月(FROM)
Dim aplngDefaultCopyDayS	'複写先日(FROM)
Dim aplngDefaultKigyoCd		'企業CD
Dim aplngDefaultTenpoCd		'店舗CD
Dim aplngDefaultTenpoIdx	'店舗INDEX
Dim aplngDefaultBushoCd		'部署CD[企業CD + 部署CD]
Dim apintDefaultShainKbn	'従業員区分
Dim aplngDefaultShainCD		'従業員CD
Dim apstrDefaultBirthDay	'年齢
Dim apstrDefaultKanri_1		'管理区分1
Dim apstrDefaultKanri_2		'管理区分2
Dim apstrDefaultKanri_3		'管理区分3
Dim apstrDefaultSort		'ｿｰﾄ順
Dim apstrDefaultNyuryoku	'入力方法
Dim apstrDefaultShinseiYotei'申請/予定表示
Dim apstrDefaultJinkenhi	'人件費予算/予測表示
Dim apstrDefaultHituyoNinzu	'必要合計人数表示
Dim apstrDefaultKeikokusha	'警告者表示
Dim apstrDefaultTanni_Tenpo	'所属単位(店舗)
Dim apstrDefaultTanni_Busho	'所属単位(部署)
Dim apstrDefaultTimeFrom	'時間指定From
Dim apstrDefaultTimeTo		'時間指定To
Dim apstrDefaultWorkTimeFrom'労働時間From
Dim apstrDefaultWorkTimeTo	'労働時間To
Dim apstrDefaultRestTime	'休憩時間
Dim apstrDefaultCopyToDisplay '複写先表示内容
Dim apblnOnlyKigyoBusho       '全ての店舗で部署管理単位が企業単位で管理の場合にTrue

'画面遷移用
Dim apstrMovePhase          'ﾌｪｰｽﾞ(1:再計算 2:更新 3:年月日⇔従業員検索)
Dim apstrMoveSwitchShainCd  '『年月日⇔従業員』用社員CD
Dim apstrMoveSwitchDate     '『年月日⇔従業員』用対象日付
Dim apstrMoveHyojiJouken    '『年月日⇔従業員』用表示条件

Dim xlength
Dim xKigyoLen
'セレクトDisabled制御
Dim apstrSelectDisabled
%>

<%
Function afGetKensakuData()
'************************************************************************
'*  関数名      : Function afGetKensakuData()
'*  機能概要    : 検索部のデータ取得メイン処理
'*  引数        : 無し
'*  戻り値      : True:処理成功 / False:処理失敗
'*  備考        : 
'*  更新履歴    : Rev 11.12.13 新規作成 by 神田
'*              : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*              : Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 15.10.6  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 西野
'*              : Rev 21.10.14 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'************************************************************************


	afGetKensakuData = False

	'SESSION情報を取得
	apstrUserId  = Session("LogonId")
	aplngKigyoCd = Session("wk_ComCD")
	aplngTenpoCd = Session("wk_BrcCD")
	apintMode    = Clng(Right(SESSION("PROCID"),1))
	'店舗区分を設定
	If Cstr(SESSION("wk_ComType")) = CON_HONBU Then
		apintTenpoKbn = 1
	Else
		apintTenpoKbn = 0
	End If

	'基点日取得
	If cfGetKijunbi(aplngKigyoCd,apstrKitenbi,False) = SQL_NG Then
		'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afGetKensakuData(kensaku.asp):" & err.Description & "【基点日取得(cfGetKijunbi)】", "Error",SESSION("PROCID"))
		aplngErrorCd = 99
		Exit Function
	End If

	'店舗ﾃﾞｰﾀの登録
	If Not cfCheckSelectBoxMaster_Param(apintMode, aplngKigyoCd, apstrUserId, apblnConst_DebugMode) Then
		apintErrCd = 1
		Exit Function	
	End If

	'店舗ﾃﾞｰﾀ存在ﾁｪｯｸ
	If Not cfIsExistTenpoList_Param(apintMode, aplngKigyoCd, apstrUserId, 9, apstrKitenbi, apblnConst_DebugMode) Then
		'店舗ﾃﾞｰﾀ無し
		aplngErrorCd = 1
		Exit Function
	End If 

	'部署ﾃﾞｰﾀ存在ﾁｪｯｸ
	If Not cfIsExistBushoList_Param(apintMode, aplngKigyoCd, apstrUserId, 9, apstrKitenbi, False) Then
		'部署ﾃﾞｰﾀ無し
		aplngErrorCd = 2
		Exit Function
	End If

    '全ての店舗で部署管理単位が企業単位で管理か否かを求める
	If Not cfIsOnlyKigyoBusho(apintMode, aplngKigyoCd, apstrUserId, apintTenpoKbn, apstrKitenbi, apblnConst_DebugMode, apblnOnlyKigyoBusho) Then
		'その他ｴﾗｰ
        aplngErrorCd = 99
		Exit Function
	End If

	'管理区分ﾃﾞｰﾀ存在ﾁｪｯｸは無し
	
    'アプリ申請機能の利用企業かどうかの判定
    If Not afGetUseAppApply(aplngKigyoCd, apblnUseAppApply) Then
        aplngErrorCd = 99
        Exit Function
    End If

	'ｼﾌﾄ基本ﾏｽﾀ情報を取得
	If Not afGet_ShiftKihonM() Then
		Exit Function
	End If

	'初期表示設定情報をセット
	If Not afSet_DefaultData() Then
		Exit Function
	End If

	afGetKensakuData = True

End Function


Function afGetUseAppApply(ByVal vlngLogonKigyoCd, ByRef rblnUseAppApply)
'************************************************************************
'*  関数名      : Function afGetUseAppApply()
'*  機能概要    : アプリ申請機能の利用企業かどうかの判定
'*  引数        : 無し
'*  戻り値      : True:成功 / False:失敗
'*  備考        : 
'*  更新履歴    : Rev 21.10.14 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetUseAppApply = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql =  ""
    xSql = xSql & "SELECT * FROM [M_勤怠基本] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [勤怠シフトアプリ使用フラグ] = 1"
    xSql = xSql & " AND ([シフト申請使用フラグ] = 1 OR [休暇申請使用フラグ] = 1)"
    Call xParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0) '企業CD
    
    'SQL実行
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afGetUseAppApply(kensakuLoad_test.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rblnUseAppApply = True
    Case SQL_DATA_NONE
        rblnUseAppApply = False
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetUseAppApply = True
    
End Function
%>

<%
Function afGet_ShiftKihonM()
'************************************************************************
'*  関数名　　: Function afGet_ShiftKihonM() 
'*  機能概要　: 時間設定チェック用にシフト基本マスタ取得
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'************************************************************************
Dim xSql

	afGet_ShiftKihonM = False

	xSql = ""
	xSql = xSql & " SELECT MT_店舗選択表示.表示順 AS ｷｰCD "
	xSql = xSql & "      , CASE WHEN M_店舗.真FC区分 = 1 "
	xSql = xSql & "                  AND "
	xSql = xSql & "                  ISNULL(M_企業修正_FC.FC店舗設定,0) = 1 "
	xSql = xSql & "             THEN M_ｼﾌﾄ基本_FC.開始時間 "
	xSql = xSql & "             ELSE M_ｼﾌﾄ基本.開始時間 "
	xSql = xSql & "        END AS 開始時間 "
	xSql = xSql & "   FROM M_店舗 "
	If CStr(apintMode) = "0" Then
	'本部・店舗ﾛｸﾞｲﾝ時
	xSql = xSql & "  INNER JOIN MT_店舗選択表示 "
	Else
	'ｼﾞｰﾛｸﾞｲﾝ時
	xSql = xSql & "  INNER JOIN MT_店舗選択表示_See MT_店舗選択表示 "
	End If
	xSql = xSql & "     ON M_店舗.企業CD = MT_店舗選択表示.表示企業CD "
	xSql = xSql & "    AND M_店舗.店舗CD = MT_店舗選択表示.表示店舗CD "
	xSql = xSql & "   LEFT JOIN M_ｼﾌﾄ基本 "
	xSql = xSql & "     ON M_店舗.企業CD = M_ｼﾌﾄ基本.企業CD "
	xSql = xSql & "   LEFT JOIN M_ｼﾌﾄ基本 M_ｼﾌﾄ基本_FC "
	xSql = xSql & "     ON M_店舗.FCｵｰﾅｰ企業CD = M_ｼﾌﾄ基本_FC.企業CD "
	xSql = xSql & "   LEFT JOIN M_企業修正 M_企業修正_FC "
	xSql = xSql & "     ON M_店舗.FCｵｰﾅｰ企業CD = M_企業修正_FC.企業CD "
	xSql = xSql & "  WHERE MT_店舗選択表示.ﾛｸﾞｵﾝ企業CD = " & aplngKigyoCd
	xSql = xSql & "    AND MT_店舗選択表示.表示切替日 >= '" & apstrKitenbi & "'"
	xSql = xSql & "    AND CASE WHEN M_店舗.真FC区分 = 1 "
	xSql = xSql & "                  AND "
	xSql = xSql & "                  ISNULL(M_企業修正_FC.FC店舗設定,0) = 1 "
	xSql = xSql & "             THEN M_ｼﾌﾄ基本_FC.開始時間 "
	xSql = xSql & "             ELSE M_ｼﾌﾄ基本.開始時間 "
	xSql = xSql & "        END IS NOT NULL "
	Select Case cfMkArraySearchData(xSql, aplngShiftStartTimeCnt, apstrShiftStartTime, False)
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "afGet_ShiftKihonM(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			aplngErrorCd = 99
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			aplngErrorCd = 3
			Exit Function
	End Select

	afGet_ShiftKihonM = True

End Function
%>

<%
Function afSet_DefaultData()
'************************************************************************
'*  関数名　　: Function afSet_DefaultData() 
'*  機能概要　: 初期表示用の各項目値を取得
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.6.13 新規作成 by 神田
'*  　　　　　: Rev 14.07.25 勤怠シフト改修一次 by 樋野
'*  　　　　  : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*  　　　　　: Rev 15.1.16 勤怠シフト改修５次 by 内田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
Dim xKannriKubun
Dim xKensakuJouken
Dim xDateTo
Dim xWkFromDate
Dim xWkToDate

	afSet_DefaultData = False


	apstrDefaultJouken       = csLoadCookieInt("radKensakuJyouken", "1")	'検索条件
	apstrDefaultHyojiJouken  = csLoadCookieInt("radHyojiJyouken", "1")   '表示条件
	aplngDefaultFromYear     = DatePart("yyyy",now)	'年月日(FROM)年
	aplngDefaultFromMonth    = DatePart("m",now)	'年月日(FROM)月
	aplngDefaultFromDay      = DatePart("d",now)	'年月日(FROM)日
	aplngDefaultToYear       = DatePart("yyyy",now)	'年月日(TO)年
	aplngDefaultToMonth      = DatePart("m",now)	'年月日(TO)月
	aplngDefaultToDay        = DatePart("d",now)	'年月日(TO)日
	apintTargetDays          = 0
	aplngDefaultCopyYearS    = DatePart("yyyy", DateAdd("d", "7", now))	    '複写先年(FROM)
	aplngDefaultCopyMonthS   = DatePart("m", DateAdd("d", "7", now))	    '複写先月(FROM)
	aplngDefaultCopyDayS     = DatePart("d", DateAdd("d", "7", now))	    '複写先日(FROM)
	aplngDefaultKigyoCd      = aplngKigyoCd	'企業CD
	aplngDefaultTenpoCd      = aplngTenpoCd	'店舗CD
	aplngDefaultTenpoIdx     = "0"
	aplngDefaultBushoCd      = "0"	'部署CD[企業CD + 部署CD]
	apintDefaultShainKbn     = "2"  '従業員区分
	aplngDefaultShainCD      = ""	'従業員CD
	apstrDefaultBirthDay     = "3"	'年齢
	apstrDefaultKanri_1      = "0"	'管理区分1
	apstrDefaultKanri_2      = "0"	'管理区分2
	apstrDefaultKanri_3      = "0"	'管理区分3
	apstrDefaultSort         = csLoadCookieInt("rdoSort", 0)	'ｿｰﾄ順
	apstrDefaultNyuryoku     = csLoadCookieInt("rdoNyuryoku", 0)	'入力方法
	apstrDefaultShinseiYotei = csLoadCookie("chkShinseiYotei", "")	'申請/予定表示
	apstrDefaultJinkenhi     = csLoadCookie("chkJinkenhi", "")	    '人件費予算/予測表示
	apstrDefaultHituyoNinzu  = csLoadCookie("chkHituyoNinzu", "")	'必要合計人数表示
	apstrDefaultKeikokusha   = ""	'警告者表示
	apstrDefaultTanni_Tenpo  = csLoadCookie("chkShozokuTanni_Tenpo", "")	'所属単位(店舗)
	apstrDefaultTanni_Busho  = csLoadCookie("chkShozokuTanni_Busho", "")	'所属単位(部署)
	apstrDefaultTimeFrom     = ""	'時間指定From
	apstrDefaultTimeTo       = ""	'時間指定To
	apstrDefaultWorkTimeFrom = ""	'労働時間From
	apstrDefaultWorkTimeTo   = ""	'労働時間To
	apstrDefaultRestTime     = ""	'休憩時間
     apstrDefaultCopyToDisplay = csLoadCookieInt("rdoCopyToDisplay", 0) '複写先表示内容
   apstrMovePhase           = "0"  'ﾌｪｰｽﾞ(1:再計算 2:更新 3:年月日⇔従業員検索)
    
	If apblnBackFlag_tar94 Then
	'FL管理表から遷移時
	    apstrDefaultJouken       = "1"	'検索条件
	    apstrDefaultHyojiJouken  = "1"  '表示条件
		aplngDefaultKigyoCd = CLng(Request("selKigyo"))
		aplngDefaultTenpoCd = CLng(Request("selTenpo"))
		aplngDefaultFromYear  = DatePart("yyyy",CStr(Request("selUriage")))
		aplngDefaultFromMonth = DatePart("m",CStr(Request("selUriage")))
		aplngDefaultFromDay   = DatePart("d",CStr(Request("selUriage")))
		apintPageMove = 0
	Else
        apintPageMove = apRequestDataMap.GetInt("hidPageMove", 0)
        Select Case apintPageMove
        Case 1
            '画面遷移してきた
            '★Requestからデータを取得する
            apstrDefaultJouken      = apRequestDataMap.GetInt("intExecKubun", apstrDefaultJouken)
            apstrDefaultHyojiJouken = apRequestDataMap.GetInt("radKensakuJyouken", apstrDefaultHyojiJouken)
            xWkFromDate             = apRequestDataMap.GetStrNullToDefault("hidselDate", now)
            aplngDefaultFromYear    = DatePart("yyyy", xWkFromDate)
            aplngDefaultFromMonth   = DatePart("m", xWkFromDate)
            aplngDefaultFromDay     = DatePart("d", xWkFromDate)
            apintTargetDays         = apRequestDataMap.GetStrNullToDefault("intTargetDays", apintTargetDays)
            If apstrDefaultHyojiJouken = 1 Then
                '日付指定検索の場合FromとTo同日に設定
                aplngDefaultToYear    = DatePart("yyyy", xWkFromDate)
                aplngDefaultToMonth   = DatePart("m", xWkFromDate)
                aplngDefaultToDay     = DatePart("d", xWkFromDate)
            Else
                '従業員指定検索の場合Fromに日数を加算してToを算出
                xWkToDate = DateAdd("d", apintTargetDays - 1, xWkFromDate)
                aplngDefaultToYear    = DatePart("yyyy", xWkToDate)
                aplngDefaultToMonth   = DatePart("m", xWkToDate)
                aplngDefaultToDay     = DatePart("d", xWkToDate)
            End If
            aplngDefaultKigyoCd     = apRequestDataMap.GetLng("selKigyo", aplngDefaultKigyoCd)
            aplngDefaultTenpoIdx    = apRequestDataMap.GetInt("selTenpo", aplngDefaultTenpoIdx)
            aplngDefaultBushoCd     = apRequestDataMap.GetInt("selBusyo", aplngDefaultBushoCd)
            apintDefaultShainKbn    = apRequestDataMap.GetInt("intJugyoinKubun", apintDefaultShainKbn)
            aplngDefaultShainCD     = apRequestDataMap.GetStrNullToDefault("txtSyainCd", aplngDefaultShainCD)
            apstrDefaultBirthDay    = apRequestDataMap.GetInt("intAgeKubun", apstrDefaultBirthDay)
            apstrDefaultKanri_1     = apRequestDataMap.GetInt("intKanrikubun1", apstrDefaultKanri_1)
            apstrDefaultKanri_2     = apRequestDataMap.GetInt("intKanrikubun2", apstrDefaultKanri_2)
            apstrDefaultKanri_3     = apRequestDataMap.GetInt("intKanrikubun3", apstrDefaultKanri_3)
            apstrDefaultSort        = apRequestDataMap.GetInt("hidSort", apstrDefaultSort)
        Case 2
            '戻るボタンによる遷移
            '★PageMoveUtilからデータを取得する
            Call apPageMoveUtil.SetStringPageInfo(Request("hidBackInfo"))
            apstrDefaultJouken          = apPageMoveUtil.GetInt("intExecKubun", apstrDefaultJouken)
            apstrDefaultHyojiJouken     = apPageMoveUtil.GetInt("radKensakuJyouken", apstrDefaultHyojiJouken)
            xWkFromDate                 = apPageMoveUtil.GetStrNullToDefault("hidselDate", now)
            aplngDefaultFromYear        = DatePart("yyyy", xWkFromDate)
            aplngDefaultFromMonth       = DatePart("m", xWkFromDate)
            aplngDefaultFromDay         = DatePart("d", xWkFromDate)
            xWkToDate                   = apPageMoveUtil.GetStrNullToDefault("hidselDateTo", now)
            aplngDefaultToYear          = DatePart("yyyy", xWkToDate)
            aplngDefaultToMonth         = DatePart("m", xWkToDate)
            aplngDefaultToDay           = DatePart("d", xWkToDate)
            aplngDefaultKigyoCd         = apPageMoveUtil.GetLng("selKigyo", aplngDefaultKigyoCd)
            aplngDefaultTenpoIdx        = apPageMoveUtil.GetInt("selTenpo", aplngDefaultTenpoIdx)
            aplngDefaultBushoCd         = apPageMoveUtil.GetInt("selBusyo", aplngDefaultBushoCd)
            apintDefaultShainKbn        = apPageMoveUtil.GetInt("intJugyoinKubun", apintDefaultShainKbn)
            aplngDefaultShainCD         = apPageMoveUtil.GetStrNullToDefault("txtSyainCd", aplngDefaultShainCD)
            apstrDefaultBirthDay        = apPageMoveUtil.GetInt("intAgeKubun", apstrDefaultBirthDay)
            apstrDefaultKanri_1         = apPageMoveUtil.GetInt("intKanrikubun1", apstrDefaultKanri_1)
            apstrDefaultKanri_2         = apPageMoveUtil.GetInt("intKanrikubun2", apstrDefaultKanri_2)
            apstrDefaultKanri_3         = apPageMoveUtil.GetInt("intKanrikubun3", apstrDefaultKanri_3)
            apstrDefaultTimeFrom        = apPageMoveUtil.GetStrNullToDefault("strTimeFrom", apstrDefaultTimeFrom)
            apstrDefaultTimeTo          = apPageMoveUtil.GetStrNullToDefault("strTimeTo", apstrDefaultTimeTo)
            apstrDefaultWorkTimeFrom    = apPageMoveUtil.GetStrNullToDefault("strWorkTimeFrom", apstrDefaultWorkTimeFrom)
            apstrDefaultWorkTimeTo      = apPageMoveUtil.GetStrNullToDefault("strWorkTimeTo", apstrDefaultWorkTimeTo)
            apstrDefaultRestTime        = apPageMoveUtil.GetStrNullToDefault("strRestTime", apstrDefaultRestTime)
	        apstrDefaultShinseiYotei    = apPageMoveUtil.GetInt("intShinseiYotei", apstrDefaultShinseiYotei)
	        apstrDefaultJinkenhi        = apPageMoveUtil.GetInt("intJinkenhi", apstrDefaultJinkenhi)
	        apstrDefaultHituyoNinzu     = apPageMoveUtil.GetInt("intHituyoNinzu", apstrDefaultHituyoNinzu)
	        apstrDefaultKeikokusha      = apPageMoveUtil.GetInt("intKeikokusha", apstrDefaultKeikokusha)
	        apstrDefaultTanni_Tenpo     = apPageMoveUtil.GetInt("intShokuzaiTanni_Tenpo", apstrDefaultTanni_Tenpo)
	        apstrDefaultTanni_Busho     = apPageMoveUtil.GetInt("intShokuzaiTanni_Busho", apstrDefaultTanni_Busho)
	        apstrDefaultNyuryoku        = apPageMoveUtil.GetInt("intNyuryoku", apstrDefaultNyuryoku)
            apstrDefaultCopyToDisplay   = apPageMoveUtil.GetInt("intCopyToDisplay", apstrDefaultCopyToDisplay)
	        apstrDefaultSort            = apPageMoveUtil.GetInt("hidSort", apstrDefaultSort)
	        apstrMovePhase              = apPageMoveUtil.GetInt("intPhase", apstrMovePhase)
            apstrMoveSwitchShainCd      = apPageMoveUtil.GetStrNullToDefault("lngSwitchShainCd", "")
	        apstrMoveSwitchDate         = apPageMoveUtil.GetStrNullToDefault("hidSwitchDate", "")
	        apstrMoveHyojiJouken        = apPageMoveUtil.GetStrNullToDefault("intHyojiJouken", 1)
        End Select
	End If

    '管理区分CDを企業CD+管理区分CDに編集
	If CStr(apstrDefaultKanri_1) <> "0" Then
		apstrDefaultKanri_1 = Right("0000000" & aplngDefaultKigyoCd, 8) & Right("0" & apstrDefaultKanri_1, 2)
	End If
	If CStr(apstrDefaultKanri_2) <> "0" Then
		apstrDefaultKanri_2 = Right("0000000" & aplngDefaultKigyoCd, 8) & Right("0" & apstrDefaultKanri_2, 2)
	End If
	If CStr(apstrDefaultKanri_3) <> "0" Then
		apstrDefaultKanri_3 = Right("0000000" & aplngDefaultKigyoCd, 8) & Right("0" & apstrDefaultKanri_3, 2)
	End If

    If apintPageMove = 0 Then
	    '初期表示時orFL管理表から遷移時、店舗CDから店舗INDEXを取得
	    aplngDefaultTenpoIdx = afGetSelTenpoIndex_TEF060(apintMode, aplngKigyoCd, aplngDefaultTenpoCd, apstrUserId, aplngDefaultKigyoCd)
    End If
    
	'日付の設定
	aplngDefaultFromMonth = Right("0" & aplngDefaultFromMonth, 2)
	aplngDefaultFromDay   = Right("0" & aplngDefaultFromDay, 2)
	aplngDefaultToMonth   = Right("0" & aplngDefaultToMonth, 2)
	aplngDefaultToDay     = Right("0" & aplngDefaultToDay, 2)
	aplngDefaultCopyMonthS = Right("0" & aplngDefaultCopyMonthS, 2)
	aplngDefaultCopyDayS   = Right("0" & aplngDefaultCopyDayS, 2)

	'企業CDの再セット
	If Clng(apintMode) = 1 And Not apblnBackFlag_tar94 And apintPageMove = 0 Then
	    'ジーログインかつ初期表示の場合
		aplngDefaultKigyoCd = ""
	End If

	'店舗INDEXの再セット
	If Cstr(SESSION("wk_ComType")) = CON_HONBU And Not apblnBackFlag_tar94 And apintPageMove = 0 Then
	    '本部ログインかつ初期表示の場合
		aplngDefaultTenpoIdx = ""
	End If

	'企業店舗SelectのDisabled制御
	apstrSelectDisabled = ""
	If apblnBackFlag_tar94 Then
		apstrSelectDisabled = "disabled"
	End If


	afSet_DefaultData = True

End Function
%>

<%
Function afGetSelTenpoIndex_TEF060(xintMode, xstrLogonKigyoCd, xstrLogonTenpoCd, xstrLogonUserId, xstrSelKigyoCd)
'************************************************************************
'*  関数名		: Function afGetSelTenpoIndex_TEF060()
'*  機能概要	: 
'*  引数		: xintMode	       : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*				: xstrLogonKigyoCd : ログオン企業CD
'*				: xstrLogonTenpoCd : ログオン店舗CD
'*				: xstrLogonUserId  : ログオンユーザID
'*				: xstrSelKigyoCd   : 選択企業CD
'*  戻り値		: ログオン店舗のインデックス
'*  備考		: selectbox\tenpo\TenpoSelect.aspをコピー
'*  更新履歴	: Rev 14.9.22 新規作成 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempTbl()
	Dim xTempCnt
	
	afGetSelTenpoIndex_TEF060 = ""

	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT 表示順"
	xSql = xSql & "  FROM " & cfGetTargetMasterTableName_Param(xintMode) & " WK_TBL"
	xSql = xSql & " WHERE WK_TBL.ﾛｸﾞｵﾝ企業CD = ? "
	Call xParameterList.AddNumeric(xstrLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	If xintMode = 3 Then
		xSql = xSql & "   AND WK_TBL.ﾛｸﾞｵﾝﾕｰｻﾞID = ? "
	    Call xParameterList.AddVarchar(xstrLogonUserId, 8)	    'ﾛｸﾞｲﾝﾕｰｻﾞID…Varchar(8)
	End If
	xSql = xSql & "   AND WK_TBL.表示企業CD = ? "
	xSql = xSql & "   AND WK_TBL.表示店舗CD = ? "
	Call xParameterList.AddNumeric(xstrSelKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(xstrLogonTenpoCd, 4, 0)		'店舗CD:Numeric(4, 0)
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetSelTenpoIndex_TEF060(kensaku.asp)", Session("PROCID"), apblnConst_DebugMode)
		Case SQL_NG
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
			afGetSelTenpoIndex_TEF060 = Trim(CStr(xTempTbl(0, 0)))
	End Select

	Set xParameterList = Nothing
	
End Function
%>

<%
Sub asMakeHtml_Kenaku()
'************************************************************************
'*  関数名      : Sub asMakeHtml_Kenaku() 
'*  機能概要    : 検索部HTML作成
'*  引数        : 無し
'*  戻り値      : True:処理成功 / False:処理失敗
'*  備考        : 
'*  更新履歴    : Rev 11.12.13 新規作成 by 神田
'*              : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*              : Rev 15.1.16 勤怠シフト改修５次 by 内田
'*              : Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 15.10.14 №15_035 店舗ごとに部署作成・時間表記対応 部署連動対応 by 佐藤
'*              : Rev 21.10.14 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'************************************************************************
Dim xIdx
%>

<form action="javascript:void(0);" method="post" name="frmSearch" id="idFrmSearch">

<div class="divKensakuFrame">

	<table style="margin-left:auto;margin-right:auto;" width="800px" class="tbl_radius tbl_shadow tbl_border">
	<!--検索条件-->
	<tr>
		<td nowrap class="cell_field cell_center">
			<input type="radio" name="radKensakuJyouken" value="1" id="radKensakuJyouken1" <%= afCheck(apstrDefaultJouken,1) %> onclick="frmSearch.radKensakuJyouken.value=this.value;afInnerHtml_Date();">
				<label for="radKensakuJyouken1">シフトを作成する</label>
			<input type="radio" name="radKensakuJyouken" value="2" id="radKensakuJyouken2" <%= afCheck(apstrDefaultJouken,2) %> onclick="frmSearch.radKensakuJyouken.value=this.value;afInnerHtml_Date();">
				<label for="radKensakuJyouken2">シフトを作成する（複写）</label>
			<input type="radio" name="radKensakuJyouken" value="3" id="radKensakuJyouken3" <%= afCheck(apstrDefaultJouken,3) %> onclick="frmSearch.radKensakuJyouken.value=this.value;afInnerHtml_Date();">
				<label for="radKensakuJyouken3">警告者を表示する</label>
			<input type="radio" name="radKensakuJyouken" value="4" id="radKensakuJyouken4" <%= afCheck(apstrDefaultJouken,4) %> onclick="frmSearch.radKensakuJyouken.value=this.value;afInnerHtml_Date();">
				<label for="radKensakuJyouken4">メールを送信する<%= cfIIf(apblnUseAppApply, "／アプリへ通知する", "") %></label>
		</td>
	</tr>
    </table>
    
	<table style="margin-left:auto;margin-right:auto;" width="800px" class="tbl_radius tbl_shadow tbl_border" style=" margin-top:10px;">
	<tr>
		<td nowrap class="cell_header cell_center" colspan="4">絞込条件</td>
    </tr>
	<!--表示条件-->
	<tr>
		<td nowrap width="100px" class="cell_header">表示条件</td>
		<td nowrap class="cell_field" colspan="3">
			<input type="radio" name="radHyojiJyouken" value="1" id="radHyojiJyouken1" <%= afCheck(apstrDefaultHyojiJouken,1) %> onclick="frmSearch.radHyojiJyouken.value=this.value;afInnerHtml_Date();">
				<label for="radHyojiJyouken1">日付指定</label>
			<input type="radio" name="radHyojiJyouken" value="2" id="radHyojiJyouken2" <%= afCheck(apstrDefaultHyojiJouken,2) %> onclick="frmSearch.radHyojiJyouken.value=this.value;afInnerHtml_Date();">
				<label for="radHyojiJyouken2">従業員指定</label>
		</td>
	</tr>
	<!--年月日/対象期間/複写元年月日/複写元対象期間-->
	<tr>
		<td nowrap width="100px" class="cell_header"><label id="idLblDate">年月日</label></td>
		<td nowrap class="cell_field" colspan="3">
			<span id="spnDate"></span>
			<label id="lblDateTo"></label>
		</td>
	</tr>
	<!--複写先年月日-->
	<tr id="trCopyToDate" style="display:none;">
		<td nowrap width="100px" class="cell_header"><label id="idLblDateCopyTo">複写先年月日</label></td>
		<td nowrap class="cell_field" colspan="3">
			<span id="spnCopyToDate"></span>
			<label id="lblCopyToDateEnd"></label>
		</td>
	</tr>
<%If Clng(apintMode) = 1 Then%>
	<!--企業名(R)-->
	<tr>
		<td nowrap width="100px" class="cell_header">企業名(R)</td>
		<td nowrap class="cell_field" colspan="3">
			<select id="idKigyoSelector" name="selKigyo" class="sel_100per" <%=apstrSelectDisabled%> ></select>
		</td>
        <input type="hidden" id="idKigyoSelector_InitValue" value="<% = aplngDefaultKigyoCd %>">
        <input type="hidden" id="idKigyoSelector_FlagNoSelect" value="<%= 0 %>">
	</tr>
<%Else%>
	<input type="hidden" id="idKigyoSelector" name="selKigyo" value="<%= aplngDefaultKigyoCd %>">
<%End If%>
<%If Cstr(SESSION("wk_ComType")) = CON_HONBU Then%>
	<!--店舗名-->
	<tr>
<%	If apblnBackFlag_tar94 Then
		'FL管理表から遷移時%>
		<td nowrap width="100px" class="cell_header">店舗名</td>
<%	Else%>
		<td nowrap width="100px" class="cell_header_search TenpoSearchAreaOpener">
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
            <input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
            <input type="hidden" class="LayerTop" value="" />
            <input type="hidden" class="LayerLeft" value="" />
		</td>
<%	End If%>
		<td nowrap class="cell_field" colspan="3">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per" <%=apstrSelectDisabled%> ></select>
		</td>
			<input type="hidden" id="idTenpoSelector_FlagNoSelect" value="0">
			<input type="hidden" id="idTenpoSelector_InitValue"    value="<%= aplngDefaultTenpoIdx %>">
            <input type="hidden" id="idTenpoSelector_ValueType"    value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
            <input type="hidden" id="idTenpoSelector_IdKigyoSelect"    value="idKigyoSelector">
<%Else
	'店舗ﾛｸﾞｲﾝ時%>
			<input type="hidden" id="idTenpoSelector" name="selTenpo" value="<%= aplngDefaultTenpoIdx %>">
<%End If%>
	</tr>
	<!--部署名-->
	<tr>
		<td nowrap width="100px" class="cell_header">部署名</td>
		<td nowrap class="cell_field" colspan="3">
			<select id="idBushoSelector" name="selBusyo" class="sel_100per"></select>
		</td>
		<input type="hidden" id="idBushoSelector_InitValue"     value="<% = aplngDefaultBushoCd %>">
		<input type="hidden" id="idBushoSelector_FlagNoSelect"  value="1">
		<input type="hidden" id="idBushoSelector_ValueType"     value="<% = G_CON_BUSHO_SELECT_VALUE_TYPE_CODE %>">
		<input type="hidden" id="idBushoSelector_IdKigyoSelect" value="idKigyoSelector">
        <% If apblnOnlyKigyoBusho Then %>
		    <input type="hidden" aspitignore="true" id="idBushoSelector_IdTenpoSelect"  value="">
        <% Else %>
		    <input type="hidden" aspitignore="true" id="idBushoSelector_IdTenpoSelect"  value="idTenpoSelector">
        <% End If %>
        <input type="hidden" id="idBushoSelector_FlagManageBusho" name="idBushoSelector_FlagManageBusho">
        <input type="hidden" aspitignore="true" id="idBushoSelector_ShiborikomiKbn" value="1">


</tr>
	<!--従業員区分/ 従業員-->
	<tr>
		<td nowrap width="100px" class="cell_header">従業員区分</td>
		<td nowrap width="300px" class="cell_field">
			<input type="radio" name="rdoSyainKbn" id="rdoSyainKbn_0" value="0" <%= afCheck(apintDefaultShainKbn,0) %>>
				<label for="rdoSyainKbn_0">社員</label>
			<input type="radio" name="rdoSyainKbn" id="rdoSyainKbn_1" value="1" <%= afCheck(apintDefaultShainKbn,1) %>>
				<label for="rdoSyainKbn_1">ＰＡ</label>
			<input type="radio" name="rdoSyainKbn" id="rdoSyainKbn_2" value="2" <%= afCheck(apintDefaultShainKbn,2) %>>
				<label for="rdoSyainKbn_2">全員</label>
		</td>
		<td nowrap width="100px" class="cell_header_search JugyoinSearchAreaOpener_Param">
			従業員
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
			<input type="hidden" class="Id_Label" value="idSyainNm" aspitignore="true" />
			<input type="hidden" class="Id_Value" value="idTxtShainCd" aspitignore="true" />
			<input type="hidden" class="Id_Kigyo" value="idKigyoSelector" aspitignore="true" />
			<input type="hidden" class="Id_Tenpo" value="idTenpoSelector" aspitignore="true" />
			<input type="hidden" class="Id_Busho" value="idBushoSelector" aspitignore="true" />

			<input type="hidden" class="Id_KijunDate" value="idKijunDate" aspitignore="true" />

			<input type="hidden" class="LayerTop" value="" aspitignore="true" />
			<input type="hidden" class="LayerLeft" value="" aspitignore="true" />
		</td>
		<td nowrap class="cell_field">
			<input type=text name="txtSyainCd" id="idTxtShainCd" class="txtShainCodeClass txt_right" value="<%= aplngDefaultShainCD %>"
			 maxlength=8 onblur="asToHankaku(txtSyainCd);" onfocus="this.focus();">
			&nbsp;<span id="idSyainNm"></span>
		</td>
	</tr>
	<!--年齢-->
	<tr>
		<td nowrap width="100px" class="cell_header">年齢</td>
		<td nowrap class="cell_field" colspan="3">
			<input type="radio" name="rdoBirthDay" id="rdoBirthDay_1" value="1" <%= afCheck(apstrDefaultBirthDay,1) %>>
				<label for="rdoBirthDay_1">18歳未満</label>
			<input type="radio" name="rdoBirthDay" id="rdoBirthDay_2" value="2" <%= afCheck(apstrDefaultBirthDay,2) %>>
				<label for="rdoBirthDay_2">18歳以上</label>
			<input type="radio" name="rdoBirthDay" id="rdoBirthDay_3" value="3" <%= afCheck(apstrDefaultBirthDay,3) %>>
				<label for="rdoBirthDay_3">全員(不明含む)</label>
		</td>
	</tr>
	<!--管理区分 1-->
	<tr>
		<td nowrap width="100px" class="cell_header" rowspan="3">管理区分</td>
		<td nowrap class="cell_field" colspan="3">
			<select id="idKanriKubunSelector" name="selKanriKubun_1" class="sel_100per"></select>
			<input type="hidden" id="idKanriKubunSelector_InitValue"     value="<% = apstrDefaultKanri_1 %>">
			<input type="hidden" id="idKanriKubunSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idKanriKubunSelector_ValueType"     value="<% = G_CON_KANRI_KUBUN_SELECT_VALUE_TYPE_KIGYO_KANRI_KUBUN %>">
			<input type="hidden" id="idKanriKubunSelector_IdKigyoSelect" value="idKigyoSelector">
		</td>
	</tr>
	<!--管理区分 2-->
	<tr>
		<td nowrap class="cell_field" colspan="3">
			<select id="idKanriKubunSelector2" name="selKanriKubun_2" class="sel_100per"></select>
			<input type="hidden" id="idKanriKubunSelector2_InitValue"     value="<% = apstrDefaultKanri_2 %>">
			<input type="hidden" id="idKanriKubunSelector2_FlagNoSelect"  value="1">
			<input type="hidden" id="idKanriKubunSelector2_ValueType"     value="<% = G_CON_KANRI_KUBUN_SELECT_VALUE_TYPE_KIGYO_KANRI_KUBUN %>">
			<input type="hidden" id="idKanriKubunSelector2_IdKigyoSelect" value="idKigyoSelector">
		</td>
	</tr>
	<!--管理区分 3-->
	<tr>
		<td nowrap class="cell_field" colspan="3">
			<select id="idKanriKubunSelector3" name="selKanriKubun_3" class="sel_100per"></select>
			<input type="hidden" id="idKanriKubunSelector3_InitValue"     value="<% = apstrDefaultKanri_3 %>">
			<input type="hidden" id="idKanriKubunSelector3_FlagNoSelect"  value="1">
			<input type="hidden" id="idKanriKubunSelector3_ValueType"     value="<% = G_CON_KANRI_KUBUN_SELECT_VALUE_TYPE_KIGYO_KANRI_KUBUN %>">
			<input type="hidden" id="idKanriKubunSelector3_IdKigyoSelect" value="idKigyoSelector">
		</td>
	</tr>
	<!--警告条件-->
	<tr>
		<td nowrap class="cell_header">警告条件</td>
		<td nowrap class="cell_field" colspan="3" id="tdKeikoku">
			<b>時間指定</b>
			<input type="text" name="txtTimeFrom" style="width:45px; ime-mode:disabled; text-align:left;" maxlength="5" value="<%= apstrDefaultTimeFrom %>"
			 onblur="afTimeRound(this,<%=P_CON_SHUKKIN%>,<%=P_CON_KIRIAGE%>)">
			～
			<input type="text" name="txtTimeTo" style="width:45px; ime-mode:disabled; text-align:left;" maxlength="5" value="<%= apstrDefaultTimeTo %>"
			 onblur="afTimeRound(this,<%=P_CON_SHUKKIN%>,<%=P_CON_KIRISUTE%>)">
			<br>
			&nbsp;または&nbsp;
			<br>
			<b>労働時間</b>
			<input type="text" name="txtWorkTimeFrom" style="width:45px; ime-mode:disabled; text-align:left;" maxlength="5" value="<%= apstrDefaultWorkTimeFrom %>">時間超
			<input type="text" name="txtWorkTimeTo" style="width:45px; ime-mode:disabled; text-align:left;" maxlength="5" value="<%= apstrDefaultWorkTimeTo %>">時間以下、
			<b>休憩時間</b>
			<input type="text" name="txtRestTime" style="width:45px; ime-mode:disabled; text-align:left;" maxlength="4" value="<%= apstrDefaultRestTime %>">分未満
		</td>
	</tr>
	<!--表示内容-->
	<tr>
		<td nowrap class="cell_header">表示内容</td>
		<td nowrap class="cell_field" colspan="3">
		    <input type="checkbox" name="chkShinseiYotei" id="idchkShinseiYotei" value="1" <%= afCheck(apstrDefaultShinseiYotei,1) %>>
                <label for="idchkShinseiYotei">申請/予定を表示する</label>
			<br />
		    <input type="checkbox" name="chkJinkenhi" id="idchkJinkenhi" value="1" <%= afCheck(apstrDefaultJinkenhi,1) %>>
                <label for="idchkJinkenhi">人件費予算/予測を表示する</label>
			<br />
		    <input type="checkbox" name="chkHituyoNinzu" id="idchkHituyoNinzu" value="1" <%= afCheck(apstrDefaultHituyoNinzu,1) %>>
                <label for="idchkHituyoNinzu">必要合計人数を表示する</label>
			<br />
		    <input type="checkbox" name="chkKeikokusha" id="idchkKeikokusha" value="1" <%= afCheck(apstrDefaultKeikokusha,1) %>>
                <label for="idchkKeikokusha" id="idLblKeikokusha">警告者のみ表示する</label>
			<br />
			所属単位を表示する&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			<input type="checkbox" name="chkShozokuTanni_Tenpo" id="idShozokuTanni_Tenpo" value="1" <%= afCheck(apstrDefaultTanni_Tenpo,1) %>>
				<label for="idShozokuTanni_Tenpo">店舗</label>&nbsp;&nbsp;&nbsp;&nbsp;
			<input type="checkbox" name="chkShozokuTanni_Busho" id="idShozokuTanni_Busho" value="1" <%= afCheck(apstrDefaultTanni_Busho,1) %>>
				<label for="idShozokuTanni_Busho">部署</label>
        </td>
    </tr>
	<!--入力方法-->
	<tr>
		<td nowrap width="100px" class="cell_header">入力方法</td>
		<td nowrap class="cell_field" colspan="3">
			<input type="radio" name="rdoNyuryoku" id="rdoNyuryoku_0" value="0" <%= afCheck(apstrDefaultNyuryoku,0) %>>
				<label for="rdoNyuryoku_0">シフトパターン選択</label>
			<input type="radio" name="rdoNyuryoku" id="rdoNyuryoku_1" value="1" <%= afCheck(apstrDefaultNyuryoku,1) %>>
				<label for="rdoNyuryoku_1">時間入力</label>
			<input type="radio" name="rdoNyuryoku" id="rdoNyuryoku_2" value="2" <%= afCheck(apstrDefaultNyuryoku,2) %>>
				<label for="rdoNyuryoku_2">パターン選択＋時間入力</label>
		</td>
	</tr>
	<!--複写先表示内容-->
	<tr>
		<td nowrap width="100px" class="cell_header">
		    <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'DispTypeCopyTo')">
		    複写先表示内容
		</td>
		<td nowrap class="cell_field" colspan="3">
			<input type="radio" name="rdoCopyToDisplay" id="rdoCopyToDisplay_0" value="0" <%= afCheck(apstrDefaultCopyToDisplay,0) %>>
				<label for="rdoCopyToDisplay_0">複写元表示情報で表示する</label>
            <br />
			<input type="radio" name="rdoCopyToDisplay" id="rdoCopyToDisplay_1" value="1" <%= afCheck(apstrDefaultCopyToDisplay,1) %>>
				<label for="rdoCopyToDisplay_1">複写先情報を優先して表示する</label>
            <br />
			<input type="radio" name="rdoCopyToDisplay" id="rdoCopyToDisplay_2" value="2" <%= afCheck(apstrDefaultCopyToDisplay,2) %>>
				<label for="rdoCopyToDisplay_2">複写先申請情報（休暇のみ）を優先して表示する</label>
            <br />
			<input type="radio" name="rdoCopyToDisplay" id="rdoCopyToDisplay_3" value="3" <%= afCheck(apstrDefaultCopyToDisplay,3) %>>
				<label for="rdoCopyToDisplay_3">複写先申請情報を優先して表示する</label>
        </td>
    </tr>
	<!--表示順-->
	<tr>
		<td nowrap width="100px" class="cell_header">表示順</td>
		<td nowrap class="cell_field" colspan="3">
			<input type="radio" name="rdoSort" id="rdoSort_0" value="0" <%= afCheck(apstrDefaultSort,0) %> onclick="frmSearch.hidSort.value=this.value;">
				<label for="rdoSort_0">シフトパターン順</label>
			<input type="radio" name="rdoSort" id="rdoSort_1" value="1" <%= afCheck(apstrDefaultSort,1) %> onclick="frmSearch.hidSort.value=this.value;">
				<label for="rdoSort_1">入力順</label>
			<input type="radio" name="rdoSort" id="rdoSort_2" value="2" <%= afCheck(apstrDefaultSort,2) %> onclick="frmSearch.hidSort.value=this.value;">
				<label for="rdoSort_2">部署順</label>
			<input type="hidden" name="hidSort" value = "0">
		</td>
		<input type="hidden" id="hidPageMove"  value="<%= apintPageMove %>">
		<input type="hidden" name="hidKbn"      value="<%= apintTenpoKbn %>">
		<input type="hidden" name="hidSysDate"  value="<%= Format(now,"yyyy/mm/dd") %>">		
		<input type="hidden" name="hidDateFrom" value="<%= Format(now,"yyyy/mm/dd") %>">		
		<input type="hidden" name="hidDateTo"   value="<%= Format(now,"yyyy/mm/dd") %>">
		<input type="hidden" name="hidDateCopyS" value="<%= Format(now,"yyyy/mm/dd") %>">		
		<input type="hidden" name="hidDateCopyE" value="<%= Format(now,"yyyy/mm/dd") %>">		
		<input type="hidden" name="hidKitenbi"  value="<%= apstrKitenbi%>">
        <input type="hidden" name="hidUseAppApply" value="<%= cfIIf(apblnUseAppApply, 1, 0) %>">
		<!--シフト可能時間-->
		<%'ｼﾌﾄ可能時間は、"休憩加味する"に固定%>
		<input type="hidden" name="hidShiftRestCheck" value="1">

		<!-- ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 -->
		<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintMode %>">
		<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
		<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrUserId%>">
		<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="9"><!--全店舗取得-->
		<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenbi%>">
		<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmSearch">
		<%'カレンダーレイヤー用hidden項目%>
		<input type="hidden" id="idCalender_HideIdName" value="idDivMain">
		<!-- 明細HTMLをｸﾘｱにするﾌﾗｸﾞ -->
		<input type="hidden" id="idMeisaiHtmlClearFlg" name="MeisaiHtmlClearFlg">
		<!-- 社員追加入替ﾌﾗｸﾞ[0:追加 1:入替] -->
		<input type="hidden" id="idShainAddChangeFlg" value="">
		<!-- 従業員追加ﾚｲﾔを表示非表示にするﾌﾗｸﾞ -->
		<input type="hidden" id="idShainAddSearchDisplayFlg">
		<input type="hidden" id="idKijunDate" name="KijunDate" value="" />
		<!-- 入力ﾁｪｯｸ用項目 -->
<%	For xIdx = 0 To Ubound(apstrShiftStartTime,2)%>
		<input type="hidden" name="hidShiftStartTimeArray_Key" value="<%= apstrShiftStartTime(0,xIdx) %>">
		<input type="hidden" name="hidShiftStartTimeArray_Val" value="<%= apstrShiftStartTime(1,xIdx) %>">
<%	Next%>
		<input type="hidden" name="hidShiftStartTimeArray_Cnt" value="<%= aplngShiftStartTimeCnt %>">
		<!-- 初期表示用日付 -->
		<input type="hidden" name="hidDefaultFromYear"  value="<%= aplngDefaultFromYear %>">
		<input type="hidden" name="hidDefaultFromMonth" value="<%= aplngDefaultFromMonth %>">
		<input type="hidden" name="hidDefaultFromDay"   value="<%= aplngDefaultFromDay %>">
		<input type="hidden" name="hidDefaultToYear"    value="<%= aplngDefaultToYear %>">
		<input type="hidden" name="hidDefaultToMonth"   value="<%= aplngDefaultToMonth %>">
		<input type="hidden" name="hidDefaultToDay"     value="<%= aplngDefaultToDay %>">
		<input type="hidden" name="hidDefaultCopyYearS"  value="<%= aplngDefaultCopyYearS %>">
		<input type="hidden" name="hidDefaultCopyMonthS" value="<%= aplngDefaultCopyMonthS %>">
		<input type="hidden" name="hidDefaultCopyDayS"   value="<%= aplngDefaultCopyDayS %>">

		<!-- 画面遷移時『年月日⇔従業員』実行判定用 -->
		<input type="hidden" id="hidInitFlg"            value="0">
		<input type="hidden" id="hidMovePhase"          value="<%= apstrMovePhase %>">
		<input type="hidden" id="hidMoveSwitchShainCd"  value="<%= apstrMoveSwitchShainCd %>">
		<input type="hidden" id="hidMoveSwitchDate"     value="<%= apstrMoveSwitchDate %>">
		<input type="hidden" id="hidMoveHyojiJouken"    value="<%= apstrMoveHyojiJouken %>">
		
	</tr>
	</table>

	<table width="100%">
	<tr><td>
	<img src="<%= G_CON_IMG_BTN_SUB_RESET %>" alt="入力リセット" class="img_button img_right" style="margin-top:5px;" name="imgKensakuReset" id="imgKensakuReset">
	</td></tr>
	</table>

</div>

</form>
<%
End Sub
%>

<%
Function afCheck(vValue1, vValue2)
'************************************************************************
'*  関数名　　: Function afCheck() 
'*  機能概要　: 二つの値が一致する場合に"checked"を返す
'*  引数　　　: vValue1 : 値1
'*  　　　　　: vValue2 : 値2
'*  戻り値　　: "" or "checked"
'*  備考　　　: 
'*  更新履歴　: Rev 12.9.14 新規作成 by 神田
'************************************************************************
Dim xReturn

	xReturn = ""
	If CStr(Trim(vValue1)) = CStr(Trim(vValue2)) Then
		xReturn = "checked"
	End If

	afCheck = xReturn

End Function
%>
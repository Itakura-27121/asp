<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 在庫基本マスタ更新画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'*  　　　　    : Rev 16.03.01 No.15_068 配送部門の振替伝票制御 by 江崎
'*  　　　　    : Rev 16.05.09 No.16_009 棚卸入力検索条件(半製品）追加 by 江崎
'*  　　　　    : Rev 16.05.30 No.16_007 ホンダ開発(病院給食) 備考追加 by 佐藤
'*              : Rev 19.9.4 No.19_018  月末棚卸を行う際の未来日チェックに関する改修の件(s-958) by 田中(瑞)
'*              : Rev 22.2.22 No.240  棚卸入力における半製品の評価単価自動更新（s-1100） by 川上
'************************************************************************
Dim xShimeYM                        '締年月(M_在庫ｺﾝﾄﾛｰﾙ)

Sub asInitialize_Zaiko()
'************************************************************************
'*  関数名      : Function asInitialize_Zaiko()
'*  機能概要    : 在庫基本マスタ更新画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'*  　　　　    : Rev 16.03.01 No.15_068 配送部門の振替伝票制御 by 江崎
'*  　　　　    : Rev 16.05.09 No.16_009 棚卸入力検索条件(半製品）追加 by 江崎
'*  　　　　    : Rev 16.05.30 No.16_007 ホンダ開発(病院給食) 備考追加 by 佐藤
'*              : Rev 19.9.4 No.19_018  月末棚卸を行う際の未来日チェックに関する改修の件(s-958) by 田中(瑞)
'************************************************************************
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    apintTanaorosiSyokuzaiMethod            = G_CON_TANAOROSI_THEORY_VALUE
    apintKeihiKamokuMethod                  = G_CON_KEIJO_VALUE
    apintTankaCalcUnitMethod                = G_CON_TANKA_BUMON_VALUE
    apintTankaCalcKubunMethod               = G_CON_TANKA_LAST_SHIIRE_VALUE
    apintTankaCalcKubunHanSeihinMethod      = G_CON_TANKA_HANSEIHIN_SYOKUZAI_VALUE
    apintTankaCalcDetailMethod              = G_CON_TANKA_NOSET_VALUE
    apintTanaorosiImplementUnitMethod       = G_CON_TANAOROSI_IMPUNIT_BUMON_VALUE
    apintTanaorosiImplementKubunMethod      = G_CON_TANAOROSI_IMPKUBUN_SHOKUZAI_VALUE
    apintTanaorosiCalUseKubunMethod         = P_CON_TANAOROSI_CALENDAR_NOTUSE_VALUE
    apintTanaorosiEndMonthKubunMethod       = P_CON_TANAOROSI_ENDMONTH_NOTPERFORM_VALUE
    apintTanaorosiWeekKubunMethod           = P_CON_TANAOROSI_WEEK_NOTSHITEI_VALUE
    apintTanaorosiDispKubunMethod           = G_CON_TANAOROSI_NOTDISP_VALUE
    apintTanaorosiDispRecentKubunMethod     = G_CON_TANAOROSI_DISP_ZENJITU_VALUE
    apintChkTanaorosiUseUnit_11             = 11
    apintTanaorosiRequiredSyokuzaiMethod    = G_CON_TANAOROSI_REQUIRED_NOTSHITEI_VALUE
    apintTanaorosiNumValidChkMethod         = G_CON_TANAOROSI_VALIDCHK_NOTUSE_VALUE    
    apintHaisoAutoFurikaeMethod             = G_CON_HAISOFURIKAE_NOTUSE_VALUE   
    apintTankaCalcDetailMethodMonth         = 1
    apblnIsError                            = False
    apintShimeYmJudge                       = 0
    apintTanaJudge                          = 0
    apintHaisoFurikaeTenpoControlMethod     = G_CON_HAISOFURIKAE_TENPOCONTROL_NOTUSE_VALUE   
    apintHaisoFurikaeShokuzaiControlMethod  = G_CON_HAISOFURIKAE_SYOKUZAICONTROL_NOTUSE_VALUE   
    apintTenpoHanseihinControl              = G_CON_TENPO_HANSEIHIN_CONTROL_NOTUSE_VALUE   
    apintBikoDispMethod                     = G_CON_BIKO_NOTDISP_VALUE   
    apintTanaorosiEndMonthFutureDayPermission = P_CON_TANAOROSI_ENDMONTH_FUTUREDAY_NOTPERMISSION_VALUE 

    
    '--------------------------------------------------
    '在庫締済み年月セット処理(システム日付)
    '--------------------------------------------------
    Call asSetShimeSysYmDisp()

    '--------------------------------------------------
    '在庫基本マスタ表示データ取得処理(M_在庫ｺﾝﾄﾛｰﾙ)
    '--------------------------------------------------
    If Not afGetZaikoContorol() Then
        Exit Sub
    End If

    '--------------------------------------------------
    '決算日＆月度ﾌﾗｸﾞを取得
    '--------------------------------------------------
    If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
        Exit Sub
    End If
    
    '--------------------------------------------------
    'M_企業情報取得処理
    '--------------------------------------------------
    Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
    If apstrGatsudo = "" Then
        apintErrorCode = 101
        Exit Sub
    End If

    '--------------------------------------------------
    '基準日取得処理
    '--------------------------------------------------
    Call csGetGetudoDate(xShimeYM, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
    If apstrKitenDay = "" Then
        apintErrorCode = 102
        Exit Sub
    End If

    '--------------------------------------------------
    'M_発注ｺﾝﾄﾛｰﾙ情報を取得(ｿﾌﾒﾘ使用)
    '--------------------------------------------------
    If Not afGetHacchuContorol() Then
        Exit Sub
    End If

     'DATANONEなら以後検索しない
    If apintShimeYmJudge = 0 Then
        Exit Sub
    End If
              
    '--------------------------------------------------
    '在庫データ存在有無確認処理(G_在庫F)
    '--------------------------------------------------
    If apblnIsAspit = true Then
        If Not afGetZaikoF() Then
            Exit Sub
        End If
    End If

    'DATANONEならG_棚卸Fは検索しない
    If apintShimeYmJudge = 0 Then
        Exit Sub
    End If

    '--------------------------------------------------
    '棚卸データ存在有無確認処理(G_棚卸F)
    '--------------------------------------------------
    If Not afGetTanaorosiF() Then
        Exit Sub
    End If

    
End Sub


Function afGetZaikoContorol()
'************************************************************************
'*  関数名      : Function afGetZaikoContorol
'*  機能概要    : M_在庫ｺﾝﾄﾛｰﾙ情報を取得
'*  戻り値      : True:正常時、False:異常時
'*  備考        : DATA_NONE時、以下で表示制御
'*              : apintShimeYmJudge(在庫締め年月 0:selectbox表示 1:ラベル表示)
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'*  　　　　    : Rev 16.03.01 No.15_068 配送部門の振替伝票制御 by 江崎
'*  　　　　    : Rev 16.05.09 No.16_009 棚卸入力検索条件(半製品）追加 by 江崎
'*  　　　　    : Rev 16.05.30 No.16_007 ホンダ開発(病院給食)　備考追加 by 佐藤
'*              : Rev 19.9.4 No.19_018  月末棚卸を行う際の未来日チェックに関する改修の件(s-958) by 田中(瑞)
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim aparrMZaikoTbl()
    
    afGetZaikoContorol = False
    
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & "     [M_在庫ｺﾝﾄﾛｰﾙ].[締年月]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[出庫単価洗替対象外区分]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[棚卸理論値使用区分]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[経費科目在庫計上区分]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[単価計算区分2]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[単価計算区分]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[単価計算区分詳細]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[棚卸実施区分]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[分類別棚卸区分]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[棚卸ｶﾚﾝﾀﾞｰ使用区分]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[月末棚卸区分]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[週棚卸区分]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[曜日棚卸区分1]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[曜日棚卸区分2]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[曜日棚卸区分3]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[曜日棚卸区分4]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[曜日棚卸区分5]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[曜日棚卸区分6]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[曜日棚卸区分7]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[棚卸日表示区分]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[棚卸日直近表示区分]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[単価単位使用区分]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[分類別棚卸区分]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[発注単位使用区分]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[棚卸単位使用区分]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[調理単位使用区分]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[理論在庫表示区分]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[前回棚卸数表示区分]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[入庫数表示区分]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[出庫数表示区分]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[棚卸入力警告機能使用ﾌﾗｸﾞ]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[棚卸入力数ﾁｪｯｸ機能使用ﾌﾗｸﾞ]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[自動振替確定区分]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[ﾃﾞｰﾀ移行済ﾌﾗｸﾞ]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[配送部門振替店舗制御機能使用ﾌﾗｸﾞ]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[配送部門振替食材制御機能使用ﾌﾗｸﾞ]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[半製品区分制御機能使用ﾌﾗｸﾞ]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[備考表示ﾌﾗｸﾞ]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[当月末棚卸未来日許可ﾌﾗｸﾞ]"
    xSql = xSql & "    ,[M_在庫ｺﾝﾄﾛｰﾙ].[単価計算区分_半製品]"
    xSql = xSql & " FROM [M_在庫ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, aparrMZaikoTbl, "afGetZaikoContorol(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintErrorCode = 99
        Set xParameterList = Nothing
        Call csOutputSqlLogError_Param("afGetZaikoContorol(kensaku_vbs.asp):SQL_NG", xSql, xParameterList)
        Exit Function
    Case SQL_DATA_NONE
        apintShimeYmJudge = 0
        apintTranseferJudge = 0
        afGetZaikoContorol = True
    Case Else
        'SQL_SUCCESS
        afGetZaikoContorol = True
        apintShimeYmJudge = 1
        apintTranseferJudge = 1
        '取得値セット
        Call asSetZaikoDisp(aparrMZaikoTbl)
        Call asSetShimeYmDisp(aparrMZaikoTbl)
        xShimeYM = aparrMZaikoTbl(0, 0)
    End Select
    
    Set xParameterList = Nothing
    
End Function


Function afGetZaikoF()
'************************************************************************
'*  関数名      : Function afGetZaikoF
'*  機能概要    : G_在庫F情報存在確認
'*  戻り値      : True:正常時、False:異常時
'*  備考        : DATA_NONE時、以下で表示制御
'*              : apintShimeYmJudge(在庫締め年月 0:selectbox表示 1:ラベル表示)
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetZaikoF = false

    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & "     [G_在庫F].[企業CD]"
    xSql = xSql & " FROM [G_在庫F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [G_在庫F].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
    
    Select Case cfIsExistData_Param(xSql, xParameterList, "afGetZaikoF(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintErrorCode = 99
        Set xParameterList = Nothing
        Call csOutputSqlLogError_Param("afGetZaikoF(kensaku_vbs.asp):SQL_NG", xSql, xParameterList)
        Exit Function
    Case SQL_DATA_NONE
        apintShimeYmJudge = 0
        afGetZaikoF = true
    Case Else
        'SQL_SUCCESS
        apintShimeYmJudge = 1
        afGetZaikoF = true
    End Select
    
    Set xParameterList = Nothing
    
End Function


Function afGetKessanDayGatsudoFlg(ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    
    afGetKessanDayGatsudoFlg = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_企業].[決算日]"
    xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintErrorCode = 99
        Set xParameterList = Nothing
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(kensaku_vbs.asp):SQL_NG", xSql, xParameterList)
        Exit Function
    Case SQL_DATA_NONE
        apintErrorCode = 101
    Case Else
        'SQL_SUCCESS
        rintKessanDay     = CLng(xTempTbl(0,0))
        rintGatsudoFlg    = CLng(xTempTbl(1,0))
        afGetKessanDayGatsudoFlg = True
    End Select
    Set xParameterList = Nothing
    
End Function


Function afGetTanaorosiF()
'************************************************************************
'*  関数名      : Function afGetTanaorosiF
'*  機能概要    : G_棚卸F情報存在確認
'*  戻り値      : True:正常時、False:異常時
'*  備考        : DATA_NONE時、以下で表示制御
'*              : apintTanaJudge(棚卸実施区分 0:活性 1:非活性)
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetTanaorosiF = false
    
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & "      [G_棚卸F].[企業CD]"
    xSql = xSql & " FROM [G_棚卸F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [G_棚卸F].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
    xSql = xSql & " AND   [G_棚卸F].[年月日] > ?"
    Call xParameterList.AddVarchar(apstrEndDay, 10)
    
    Select Case cfIsExistData_Param(xSql, xParameterList, "afGetTanaorosiF(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintErrorCode = 99
        Set xParameterList = Nothing
        Call csOutputSqlLogError_Param("afGetTanaorosiF(kensaku_vbs.asp):SQL_NG", xSql, xParameterList)
        Exit Function
    Case SQL_DATA_NONE
        apintTanaJudge = 0
        afGetTanaorosiF = true
    Case Else
        'SQL_SUCCESS
        apintTanaJudge = 1
        afGetTanaorosiF = true
    End Select
    
    Set xParameterList = Nothing
    
End Function

Function afGetHacchuContorol()
'************************************************************************
'*  関数名      : Function afGetHacchuContorol
'*  機能概要    : M_発注ｺﾝﾄﾛｰﾙ情報を取得
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.05.30 No.16_007 ホンダ開発(病院給食) by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    
    afGetHacchuContorol = false
    
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & "      [ｿﾌﾒﾘ使用ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_発注ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetHacchuContorol(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintErrorCode = 99
        Set xParameterList = Nothing
        Call csOutputSqlLogError_Param("afGetHacchuContorol(kensaku_vbs.asp):SQL_NG", xSql, xParameterList)
        Exit Function
    Case SQL_DATA_NONE
        apintBikoJudge = 0
        afGetHacchuContorol = true
    Case Else
        'SQL_SUCCESS
        apintBikoJudge = CLng(xTempTbl(0,0)) '『ｿﾌﾒﾘ使用ﾌﾗｸﾞ』 0:使用しない 1:使用する
        afGetHacchuContorol = true
    End Select
    
    Set xParameterList = Nothing
    
End Function

Sub asSetZaikoDisp(ByRef aparrMZaikoTbl)
'************************************************************************
'*  関数名      : Sub asSetZaikoDisp
'*  機能概要    : 在庫基本マスタ取得値セット処理
'*  備考        :
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'*  　　　　    : Rev 16.03.01 No.15_068 配送部門の振替伝票制御 by 江崎
'*  　　　　    : Rev 16.05.09 No.16_009 棚卸入力検索条件(半製品）追加 by 江崎
'*  　　　　    : Rev 16.05.30 No.16_007 ホンダ開発(病院給食)　備考追加 by 佐藤
'*              : Rev 19.9.4 No.19_018  月末棚卸を行う際の未来日チェックに関する改修の件(s-958) by 田中(瑞)
'************************************************************************

    '在庫締済み年月
    apstrShimeYear = Left(aparrMZaikoTbl(0, 0), 4)
    apstrShimeMonth = Right(aparrMZaikoTbl(0, 0), 2)

    '単価洗い替え対象
    apintchkTargetTankaAraigae = aparrMZaikoTbl(1, 0)

    '棚卸未入力食材の管理方法 
    apintTanaorosiSyokuzaiMethod = aparrMZaikoTbl(2, 0)

    '経費科目在庫計上区分 
    apintKeihiKamokuMethod = aparrMZaikoTbl(3, 0)

    '単価計算単位
    apintTankaCalcUnitMethod = aparrMZaikoTbl(4, 0)

    '単価計算区分
    apintTankaCalcKubunMethod = aparrMZaikoTbl(5, 0)

    '単価計算区分_半製品
    apintTankaCalcKubunHanSeihinMethod = aparrMZaikoTbl(39, 0)

    '単価計算詳細(引継期間)
    If (CLng(aparrMZaikoTbl(6, 0)) = 0) Then
        apintTankaCalcDetailMethod = G_CON_TANKA_NOSET_VALUE
    End If
    If (CLng(aparrMZaikoTbl(6, 0)) > 0) AND (CLng(aparrMZaikoTbl(6, 0)) < 13) Then
        apintTankaCalcDetailMethod = G_CON_TANKA_PASTMONTH_VALUE
        '単価計算詳細(引継期間)月
        apintTankaCalcDetailMethodMonth = CLng(aparrMZaikoTbl(6, 0))
        '単価計算詳細(引継期間)月+1
        apstrMonthReCalc = apintTankaCalcDetailMethodMonth + 1
    End If

    '棚卸実施単位
    apintTanaorosiImplementUnitMethod = aparrMZaikoTbl(7, 0)

    '棚卸実施区分
    apintTanaorosiImplementKubunMethod = aparrMZaikoTbl(8, 0)

    '棚卸カレンダー使用区分
    apintTanaorosiCalUseKubunMethod = aparrMZaikoTbl(9, 0)

    '月末棚卸区分
    apintTanaorosiEndMonthKubunMethod = aparrMZaikoTbl(10, 0)
    If (CLng(aparrMZaikoTbl(10, 0)) = 2) Then
        apintTanaorosiEndMonthKubunMethod = 1
        apintchkTanaorosiOnlyEndMonth = 1
    End If 

    '週棚卸区分
    apintTanaorosiWeekKubunMethod = aparrMZaikoTbl(11, 0)

    '棚卸曜日指定1
    apintChkTanaorosiYoubi_1 = aparrMZaikoTbl(12, 0)

    '棚卸曜日指定2
    apintChkTanaorosiYoubi_2 = aparrMZaikoTbl(13, 0)

    '棚卸曜日指定3
    apintChkTanaorosiYoubi_3 = aparrMZaikoTbl(14, 0)

    '棚卸曜日指定4
    apintChkTanaorosiYoubi_4 = aparrMZaikoTbl(15, 0)

    '棚卸曜日指定5
    apintChkTanaorosiYoubi_5 = aparrMZaikoTbl(16, 0)

    '棚卸曜日指定6
    apintChkTanaorosiYoubi_6 = aparrMZaikoTbl(17, 0)

    '棚卸曜日指定7
    apintChkTanaorosiYoubi_7 = aparrMZaikoTbl(18, 0)

    '棚卸日表示区分
    apintTanaorosiDispKubunMethod = aparrMZaikoTbl(19, 0)

    '単価単位使用区分
    If aparrMZaikoTbl(21, 0) = "1" Then
        apintChkTanaorosiUseUnit_1 = 1
    Else
        '棚卸単位優先
        apintChkTanaorosiUseUnit_11 = 1
    End If

    '棚卸日直近表示区分
    apintTanaorosiDispRecentKubunMethod = aparrMZaikoTbl(20, 0)

    '単価単位使用区分
    If (aparrMZaikoTbl(21, 0) = "1") Then
        apintChkTanaorosiUseUnit_1 = 1
        apintChkTanaorosiUseUnit_11 = 0
    Else
        apintChkTanaorosiUseUnit_1 = 0
        apintChkTanaorosiUseUnit_11 = 11
    End If
    
    '発注単位使用区分
    apintChkTanaorosiUseUnit_2 = aparrMZaikoTbl(23, 0)

    '棚卸単位使用区分
    apintChkTanaorosiUseUnit_3 = aparrMZaikoTbl(24, 0)

    '発注単位使用区分
    apintChkTanaorosiUseUnit_4 = aparrMZaikoTbl(25, 0)

    '実績単位表示区分(理論在庫)
    apintChkJissekiDispKubun_1 = aparrMZaikoTbl(26, 0)

    '実績単位表示区分(前回棚卸数)
    apintChkJissekiDispKubun_2 = aparrMZaikoTbl(27, 0)

    '実績単位表示区分(入庫数)
    apintChkJissekiDispKubun_3 = aparrMZaikoTbl(28, 0)

    '実績単位表示区分(出庫数)
    apintChkJissekiDispKubun_4 = aparrMZaikoTbl(29, 0)

    '棚卸入力必須食材条件
    apintTanaorosiRequiredSyokuzaiMethod = aparrMZaikoTbl(30, 0)

    '棚卸入力必須食材条件
    apintTanaorosiNumValidChkMethod = aparrMZaikoTbl(31, 0)

    '配送部門発注の自動振替機能
    apintHaisoAutoFurikaeMethod = aparrMZaikoTbl(32, 0)
    
    'データ移行済みフラグ
    apintDataTransferFlg = aparrMZaikoTbl(33, 0)
    
    '配送部門の振替店舗制御機能
    apintHaisoFurikaeTenpoControlMethod = aparrMZaikoTbl(34, 0)

    '配送部門の振替食材制御機能
    apintHaisoFurikaeShokuzaiControlMethod = aparrMZaikoTbl(35, 0)

    '店舗での半製品棚卸入力制御 
    apintTenpoHanseihinControl = aparrMZaikoTbl(36, 0)

    '備考 
    apintBikoDispMethod = aparrMZaikoTbl(37, 0)

    '当月末棚卸未来日許可ﾌﾗｸﾞ
    apintTanaorosiEndMonthFutureDayPermission = aparrMZaikoTbl(38, 0)

    '--------------------------------------------------
    '画面表示可変分
    '--------------------------------------------------
    '単価計算詳細(引継期間)+1
    apstrMonthReCalc = apintTankaCalcDetailMethodMonth + 1
    
End Sub


Sub asSetShimeYmDisp(ByRef aparrMZaikoTbl)
'************************************************************************
'*  関数名      : Sub asSetShimeYmDisp
'*  機能概要    : 在庫締済み年月セット処理
'*  備考        :
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'************************************************************************

    '在庫締め済み年月
    if apstrZaikoTonen > Left(aparrMZaikoTbl(0, 0), 4) Then
        if CLng(apstrZaikoTonen -1) = CLng(Left(aparrMZaikoTbl(0, 0), 4)) Then
            apintShimeYIdx = 1
        Else
            apintShimeYIdx = 0
        End If
    Else
        apintShimeYIdx = 2
        apstrZaikoZennen = left(aparrMZaikoTbl(0, 0), 4) -1
        apstrZaikoTonen = left(aparrMZaikoTbl(0, 0), 4)
    End If

    '在庫締め済み年月指定
    apintShimeMIdx = CLng(Right(aparrMZaikoTbl(0, 0), 2))

End Sub


Sub asSetShimeSysYmDisp()
'************************************************************************
'*  関数名      : Sub asSetShimeSysYmDisp
'*  機能概要    : 在庫締済み年月セット処理(システム日付)
'*  備考        :
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'************************************************************************
	Dim xstrSysDate

	'システム日付取得(yyyy/mm/dd)
    xstrSysDate = cfSetDatetime()
    
    apstrZaikoZennen = left(xstrSysDate, 4) -1
    apstrZaikoTonen = left(xstrSysDate, 4)
    
    '在庫締め済み年月指定
    apintShimeYIdx = 0
    apintShimeMIdx = 0
    
End Sub
%>

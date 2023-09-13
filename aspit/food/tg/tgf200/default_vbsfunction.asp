<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.2.8   W/E判断部バグ修正 by tamura
'*              : Rev 16.4.19  棚卸カレンダの仕様変更対応 by 土井
'*              : Rev.16.6.3   No.16_007 ホンダ開発  by 末永
'*              : Rev 16.10.3  DBタイムアウト対応 by 末永
'*              : Rev.17.10.12 No.16_070 【その他】サーバ負荷とエラー対策(s-9) by 吉村
'*              :              W/E判断部バグ修正(棚卸初回考慮対応) by tamura
'*              : Rev 19.8.5   検索実行時の件数取得不具合修正(help-4016) by 末永
'*              : Rev 19.9.10 No.19_018  月末棚卸を行う際の未来日チェックに関する改修の件(s-958) by 田中(瑞)
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 22.2.18  No.240 棚卸入力における半製品の評価単価自動更新（s-1100） by 鈴木
'*              : Rev 22.6.7   V2A9-390 棚卸入力画面 金額が開くたびに変わる(help-7937) by 鈴木
'*              : Rev 23.4.06  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*              : Rev 23.8.07  V2A9-482 棚卸関連機能の改修（s-1172）※２次着手分 by 山下
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'************************************************************************
    Dim xMessage
    
    Select Case vErrorCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case 101
        xMessage = Replace(MSG_INF005, "{0}", "企業")
    Case 102
        xMessage = Replace(MSG_INF005, "{0}", "店舗")
    Case 103
        xMessage = Replace(MSG_INF005, "{0}", "在庫基本")
    Case 104
        xMessage = Replace(MSG_INF005, "{0}", "発注分類")
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        xMessage = MSG_ERR001
    Case Else
        xMessage = MSG_ERR057
    End Select
    
    afGetMessage = xMessage
    
End Function

Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'************************************************************************
Dim xWidth
     xWidth = "100%"

%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:<% cwStr(xWidth) %>; text-align:center;"></div>
</div>
<%
End Sub


Function afGetZaikoCtl(ByVal vlngKigyo, ByRef robjZaikoCtl)
'************************************************************************
'*  関数名      : Function afGetZaikoCtl
'*  機能概要    : [M_在庫ｺﾝﾄﾛｰﾙ]の情報を取得
'*  引数        : ByVal vlngKigyo    : 企業CD(IN)
'*              : ByRef robjZaikoCtl : 在庫コントロール情報(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : False時のapintResultCode
'*              : G_CON_RESULT_CODE_NO_DATA          :データ無し
'*              : G_CON_RESULT_CODE_NG_RETRY_POSSIBLE:異常時（リトライ可能）
'*              : G_CON_RESULT_CODE_NG               :異常時
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xTempCnt
    Dim xTempTbl()
    
    afGetZaikoCtl = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [企業CD]"                       '0
    xSql = xSql & ",[締年月]"                       '1
    xSql = xSql & ",[単価計算区分]"                 '2
    xSql = xSql & ",[理論在庫表示区分]"             '3
    xSql = xSql & ",[曜日棚卸区分1]"                '4
    xSql = xSql & ",[曜日棚卸区分2]"                '5
    xSql = xSql & ",[曜日棚卸区分3]"                '6
    xSql = xSql & ",[曜日棚卸区分4]"                '7
    xSql = xSql & ",[曜日棚卸区分5]"                '8
    xSql = xSql & ",[曜日棚卸区分6]"                '9
    xSql = xSql & ",[曜日棚卸区分7]"                '10
    xSql = xSql & ",[月末棚卸区分]"                 '11
    xSql = xSql & ",[棚卸日表示区分]"               '12
    xSql = xSql & ",[単価単位使用区分]"             '13
    xSql = xSql & ",[発注単位使用区分]"             '14
    xSql = xSql & ",[棚卸単位使用区分]"             '15
    xSql = xSql & ",[調理単位使用区分]"             '16
    xSql = xSql & ",[分類別棚卸区分]"               '17
    xSql = xSql & ",[経費科目在庫計上区分]"         '18
    xSql = xSql & ",[単価計算区分2]"                '19
    xSql = xSql & ",[棚卸理論値使用区分]"           '20
    xSql = xSql & ",[棚卸ｶﾚﾝﾀﾞｰ使用区分]"           '21
    xSql = xSql & ",[棚卸実施区分]"                 '22
    xSql = xSql & ",[単価計算区分詳細]"             '23
    xSql = xSql & ",[週棚卸区分]"                   '24
    xSql = xSql & ",[棚卸日直近表示区分]"           '25
    xSql = xSql & ",[前回棚卸数表示区分]"           '26
    xSql = xSql & ",[入庫数表示区分]"               '27
    xSql = xSql & ",[出庫数表示区分]"               '28
    xSql = xSql & ",[棚卸入力警告機能使用ﾌﾗｸﾞ]"     '29
    xSql = xSql & ",[棚卸入力数ﾁｪｯｸ機能使用ﾌﾗｸﾞ]"   '30
    xSql = xSql & ",[半製品区分制御機能使用ﾌﾗｸﾞ]"   '31
    xSql = xSql & ",[備考表示ﾌﾗｸﾞ]"                 '32
    xSql = xSql & ",[発注分類表示内容_使用ﾌﾗｸﾞ]"    '33
    xSql = xSql & ",[当月末棚卸未来日許可ﾌﾗｸﾞ]"     '34
    xSql = xSql & ",[単価計算区分_半製品]"          '35
    xSql = xSql & ",CONVERT(nvarchar,SYSDATETIME(),111) AS 'SysDate'"     '36
    xSql = xSql & ",[棚卸金額計算方法区分]"         '37
    xSql = xSql & " FROM [M_在庫ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    If vlngKigyo > 0 Then
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(vlngKigyo, 8, 0)         '企業CD:Numeric(8, 0)
    Else
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM "
        xSql = xSql & "("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, vlngKigyo, "0", xParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " WHERE WK_店舗.企業CD = [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD]"
        xSql = xSql & ")"
    End If

    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetZaikoCtl(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetZaikoCtl = True
        Set robjZaikoCtl = New ZaikoCtl
        robjZaikoCtl.lngKigyo                                = CLng(xTempTbl(0,0))
        robjZaikoCtl.strShimeYM                              = CStr(xTempTbl(1,0))
        robjZaikoCtl.intTankaCalcKubun                       = CLng(xTempTbl(2,0))
        robjZaikoCtl.blnShowRironZaiko                       = (CLng(xTempTbl(3,0)) = 1)
        robjZaikoCtl.intWeekdayTanaKubun1                    = CLng(xTempTbl(4,0))
        robjZaikoCtl.intWeekdayTanaKubun2                    = CLng(xTempTbl(5,0))
        robjZaikoCtl.intWeekdayTanaKubun3                    = CLng(xTempTbl(6,0))
        robjZaikoCtl.intWeekdayTanaKubun4                    = CLng(xTempTbl(7,0))
        robjZaikoCtl.intWeekdayTanaKubun5                    = CLng(xTempTbl(8,0))
        robjZaikoCtl.intWeekdayTanaKubun6                    = CLng(xTempTbl(9,0))
        robjZaikoCtl.intWeekdayTanaKubun7                    = CLng(xTempTbl(10,0))
        robjZaikoCtl.intMonthEndTanaKubun                    = CLng(xTempTbl(11,0))
        robjZaikoCtl.intTanaDayDisplayKubun                  = CLng(xTempTbl(12,0))
        robjZaikoCtl.intTankaTaniUseKubun                    = CLng(xTempTbl(13,0))
        robjZaikoCtl.blnUseHacchuTani                        = (CLng(xTempTbl(14,0)) = 1)
        robjZaikoCtl.blnUseTanaoroshiTani                    = (CLng(xTempTbl(15,0)) = 1)
        robjZaikoCtl.blnUseChoriTani                         = (CLng(xTempTbl(16,0)) = 1)
        robjZaikoCtl.intBunruiBetsuTanaKubun                 = CLng(xTempTbl(17,0))
        robjZaikoCtl.intKeihiKamokuZaikoKeijouKubun          = CLng(xTempTbl(18,0))
        robjZaikoCtl.intTankaCalcKubunBT                     = CLng(xTempTbl(19,0))
        robjZaikoCtl.intTanaRironUseKubun                    = CLng(xTempTbl(20,0))
        robjZaikoCtl.intTanaCalenderUseKubun                 = CLng(xTempTbl(21,0))
        robjZaikoCtl.intTanaoroshiExecKubun                  = CLng(xTempTbl(22,0))
        robjZaikoCtl.intTankaCalcMonth                       = CLng(xTempTbl(23,0))
        robjZaikoCtl.intWeekTanaExecKubun                    = CLng(xTempTbl(24,0))
        robjZaikoCtl.intDefaultTanaDayKubun                  = CLng(xTempTbl(25,0))
        robjZaikoCtl.blnShowZenTanaAmount                    = (CLng(xTempTbl(26,0)) = 1)
        robjZaikoCtl.blnShowNyukoAmount                      = (CLng(xTempTbl(27,0)) = 1)
        robjZaikoCtl.blnShowShukkoAmount                     = (CLng(xTempTbl(28,0)) = 1)
        robjZaikoCtl.blnUseValidateWarning                   = (CLng(xTempTbl(29,0)) = 1)
        robjZaikoCtl.blnUseValidateError                     = (CLng(xTempTbl(30,0)) = 1)
        robjZaikoCtl.blnHanseihinControlFlg                  = (CLng(xTempTbl(31,0)) = 1)
        robjZaikoCtl.blnBikoDispFlg                          = (CLng(xTempTbl(32,0)) = 1)
        robjZaikoCtl.blnHacchuBunruiDispControlUse           = (CLng(xTempTbl(33,0)) = 1)
        robjZaikoCtl.blnTanaorosiEndMonthFutureDayPermission = CLng(xTempTbl(34,0))
        robjZaikoCtl.intTankaCalcKubun_Han                   = CLng(xTempTbl(35,0))
        robjZaikoCtl.strSystemDate                           = CStr(xTempTbl(36,0))
        robjZaikoCtl.intTanaMoneyCalcKubun                   = CLng(xTempTbl(37,0))

    Case SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
        Call csOutputSqlLogError_Param("afGetZaikoCtl(default_vbsfunction.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afConfirmBumonIsSelected(ByVal vlngKigyoCd, ByVal vintTenpoCd)
'************************************************************************
'*  関数名      : Function afConfirmBumonIsSelected
'*  機能概要    : 選択企業店舗に部門が存在するかを取得
'*  引数        : ByVal vlngKigyoCd        : 企業CD
'*              : ByVal vintTenpoCd        : 店舗CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ・Rev 23.8.18でkensakuLoad_meisai.aspから移動
'*              : ・False時のapintResultCode
'*              :   G_CON_RESULT_CODE_NG_RETRY_POSSIBLE:異常時（リトライ可能）
'*              :   G_CON_RESULT_CODE_NG               :異常時
'*  更新履歴    : Rev 16.3.9   部門セレクトから値が渡ってこなかった場合の対策 新規作成  by 森川
'*              : Rev 16.10.3 DBタイムアウト対応 by 末永
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xstrBumonKitenDate
    Dim xTemp
    
    afConfirmBumonIsSelected = False

    '部門基点日の算出
    Call csGetGetudoDate(apobjZaikoCtl.strShimeYM, apintKessanDay, apintGatsudoFlg, xstrBumonKitenDate, xTemp)
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * FROM [M_部門]"
    xSql = xSql & " WHERE [M_部門].[企業CD] = ?"
    xSql = xSql & " AND [M_部門].[店舗CD] = ?"
    xSql = xSql & " AND [M_部門].[終了日付] >= ?"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(vintTenpoCd, 4, 0)   '店舗CD:Numeric(4, 0)
    Call xParameterList.AddVarchar(xstrBumonKitenDate, 10)  '終了日付…Varchar(10)

    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afConfirmBumonIsSelected(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        '部門が存在するのに部門CDが0で渡ってきた場合は部門リストのエラーと判断する
        Call csOutputSqlLogError_Param("afConfirmBumonIsSelected(default_vbsfunction.asp):部門が選択されていません。", xSql, xParameterList)
        apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
    Case SQL_DATA_NONE
        '部門が存在しない場合は、部門特定されていると判断する
        afConfirmBumonIsSelected = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select


End Function


Function afGetZaikoShimeShoriChuGatsudo(ByVal vlngKigyoCd, ByRef rZaikoShimeShoriChuGatsudo)
'************************************************************************
'*  関数名      : Function afGetZaikoShimeShoriChuGatsudo
'*  機能概要    : 在庫締処理中の月度を取得
'*  引数        : ByVal vlngKigyoCd                : 企業CD
'*              : ByRef rZaikoShimeShoriChuGatsudo : 在庫締処理中月度(yyyy/mm)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ・Rev 23.8.18でkensakuLoad_meisai.aspから移動
'*              : ・False時のapintResultCode
'*              :   G_CON_RESULT_CODE_NG_RETRY_POSSIBLE:異常時（リトライ可能）
'*              :   G_CON_RESULT_CODE_NG               :異常時
'*              : 
'*  更新履歴    : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新規作成 by 吉村
'*              : Rev 16.10.3 DBタイムアウト対応 by 末永
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afGetZaikoShimeShoriChuGatsudo = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " MAX([G_在庫締管理F].[締年月]) AS 月度"
    xSql = xSql & " FROM [G_在庫締管理F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [G_在庫締管理F].[企業CD] = ?"
    xSql = xSql & " AND [G_在庫締管理F].[処理ｽﾃｰﾀｽ] = 1"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rZaikoShimeShoriChuGatsudo, "afGetZaikoShimeShoriChuGatsudo(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetZaikoShimeShoriChuGatsudo = True
    Case SQL_DATA_NONE
        afGetZaikoShimeShoriChuGatsudo = True
        rZaikoShimeShoriChuGatsudo = ""
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afValidateExistHacchuBunruiTanaoroshi(ByRef rblnValid)
'************************************************************************
'*  関数名      : Function afValidateExistHacchuBunruiTanaoroshi
'*  機能概要    : 発注分類単位での入力実績有無チェック
'*  引数        : ByRef rblnValid : 発注分類単位での入力実績なしの場合True
'*  戻り値      : True:正常時、False:異常時
'*  備考        : Rev 23.8.18でkensakuLoad_meisai.aspから移動
'*              : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.2.8   タイムアウトエラー対応でWITH(NOLOCK)追加対応 by tamura
'*              : Rev 16.10.3 DBタイムアウト対応 by 末永
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afValidateExistHacchuBunruiTanaoroshi = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * FROM [G_棚卸F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [G_棚卸F].[企業CD] = ?"
    xSql = xSql & " AND [G_棚卸F].[年月日] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10)
    xSql = xSql & " AND EXISTS "
    xSql = xSql & "(SELECT * FROM [G_中間分類棚卸F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [G_中間分類棚卸F].[企業CD] = [G_棚卸F].[企業CD]"
    xSql = xSql & " AND [G_中間分類棚卸F].[店舗CD] = [G_棚卸F].[店舗CD]"
    xSql = xSql & " AND [G_中間分類棚卸F].[部門CD] = [G_棚卸F].[部門CD]"
    xSql = xSql & " AND [G_中間分類棚卸F].[年月日] = [G_棚卸F].[年月日]"
    xSql = xSql & " AND [G_中間分類棚卸F].[企業食材CD] = [G_棚卸F].[企業食材CD]"
    xSql = xSql & ")"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afValidateExistHacchuBunruiTanaoroshi(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rblnValid = False
        afValidateExistHacchuBunruiTanaoroshi = True
    Case SQL_DATA_NONE
        rblnValid = True
        afValidateExistHacchuBunruiTanaoroshi = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afValidateExistShokuzaiTanaoroshi(ByRef rblnValid)
'************************************************************************
'*  関数名      : Function afValidateExistShokuzaiTanaoroshi
'*  機能概要    : 食材単位での入力実績有無チェック
'*  引数        : ByRef rblnValid : 食材単位での入力実績なしの場合True
'*  戻り値      : True:正常時、False:異常時
'*  備考        : Rev 23.8.18でkensakuLoad_meisai.aspから移動
'*              : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.2.8   タイムアウトエラー対応でWITH(NOLOCK)追加対応 by tamura
'*              : Rev 16.10.3 DBタイムアウト対応 by 末永
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afValidateExistShokuzaiTanaoroshi = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * FROM [G_棚卸F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [G_棚卸F].[企業CD] = ?"
    xSql = xSql & " AND [G_棚卸F].[年月日] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10)
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [G_中間分類棚卸F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [G_中間分類棚卸F].[企業CD] = [G_棚卸F].[企業CD]"
    xSql = xSql & " AND [G_中間分類棚卸F].[店舗CD] = [G_棚卸F].[店舗CD]"
    xSql = xSql & " AND [G_中間分類棚卸F].[部門CD] = [G_棚卸F].[部門CD]"
    xSql = xSql & " AND [G_中間分類棚卸F].[年月日] = [G_棚卸F].[年月日]"
    xSql = xSql & " AND [G_中間分類棚卸F].[企業食材CD] = [G_棚卸F].[企業食材CD]"
    xSql = xSql & ")"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afValidateExistShokuzaiTanaoroshi(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rblnValid = False
        afValidateExistShokuzaiTanaoroshi = True
    Case SQL_DATA_NONE
        rblnValid = True
        afValidateExistShokuzaiTanaoroshi = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afGetHacchuControl(ByVal vlngKigyoCd, ByRef robjHacchuControl)
'************************************************************************
'*  関数名      : Function afGetHacchuCtl
'*  機能概要    : [M_発注ｺﾝﾄﾛｰﾙ]の情報を取得
'*  引数        : ByVal vlngKigyoCd   : 企業CD(IN)
'*              : ByRef robjHacchuCtl : 発注コントロール情報(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : False時のapintResultCode
'*              : G_CON_RESULT_CODE_NO_DATA          :データ無し
'*              : G_CON_RESULT_CODE_NG_RETRY_POSSIBLE:異常時（リトライ可能）
'*              : G_CON_RESULT_CODE_NG               :異常時
'*  更新履歴    : Rev 18.9.19 No.18_048  【ウオクニ様対応含】棚卸入力画面の発注分類表示制御(s-880) 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xTempCnt
    Dim xTempTbl()
    
    afGetHacchuControl = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [企業CD]"                        '0
    xSql = xSql & ",ISNULL([発注分類表示制御使用ﾌﾗｸﾞ_部門],0) " '1    
    xSql = xSql & ",ISNULL([発注分類表示内容_選択なし]    ,1)"  '2
    xSql = xSql & ",ISNULL([発注分類表示内容_未登録]      ,1)"  '3
    xSql = xSql & ",ISNULL([発注分類表示内容_全食材]      ,1)"  '4
    xSql = xSql & " FROM [M_発注ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetHacchuControl(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetHacchuControl = True
        Set robjHacchuControl = New HacchuControl
        robjHacchuControl.lngKigyo                               = CLng(xTempTbl(0,0))
        robjHacchuControl.lngHacchuBunruiDispCtrl_Bumon          = CLng(xTempTbl(1,0))
        robjHacchuControl.lngHacchuBunrui_FlagNoSelect           = CLng(xTempTbl(2,0))
        robjHacchuControl.lngHacchuBunrui_EnableNotIncluded      = CLng(xTempTbl(3,0))
        robjHacchuControl.lngHacchuBunrui_EnableIncludedAny      = CLng(xTempTbl(4,0))
    Case SQL_DATA_NONE
        afGetHacchuControl = True
        Set robjHacchuControl = New HacchuControl
        robjHacchuControl.lngKigyo                               = vlngKigyoCd
        robjHacchuControl.lngHacchuBunruiDispCtrl_Bumon          = 0
        robjHacchuControl.lngHacchuBunrui_FlagNoSelect           = 1
        robjHacchuControl.lngHacchuBunrui_EnableNotIncluded      = 1
        robjHacchuControl.lngHacchuBunrui_EnableIncludedAny      = 1
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afInsertWork_UpdateFlags_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_UpdateFlags_MeisaiSearch
'*  機能概要    : フラグを更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : False時のapintResultCode
'*              : G_CON_RESULT_CODE_NG_RETRY_POSSIBLE:異常時（リトライ可能）
'*              : G_CON_RESULT_CODE_NG               :異常時
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.2.8   W/E判断部バグ修正 by tamura
'*              : Rev 16.10.3  DBタイムアウト対応 by 末永
'*              : Rev.17.10.12 W/E判断部バグ修正(棚卸初回考慮対応) by tamura
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRcdCount
    Dim xArray
    Dim xIdx
    
    afInsertWork_UpdateFlags_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WG_棚卸入力2015] SET"
    xSql = xSql & " [W条件ﾌﾗｸﾞ] = CASE WHEN (ISNULL(前回棚卸数,ISNULL(直近棚卸数,0))>0 OR 計算列_棚卸後入庫数>0) AND 棚卸数 IS NULL THEN 1 ELSE 0 END"
    xSql = xSql & ",[E条件ﾌﾗｸﾞ] = CASE WHEN ISNULL(前回棚卸数,ISNULL(直近棚卸数,0))+計算列_棚卸後入庫数-計算列_棚卸後出庫数 < 棚卸数 THEN 1 ELSE 0 END"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID, nvarchar(60)
        
    'UPDATE実行
    Call csMonitorLog("default_vbsfunction.asp", "afInsertWork_UpdateFlags_MeisaiSearch")
    Call csSQLMonitorLog("default_vbsfunction.asp", "afInsertWork_UpdateFlags_MeisaiSearch", xSql, xParameterList)
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_UpdateFlags_MeisaiSearch(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afInsertWork_UpdateFlags_MeisaiSearch = True
    
End Function


Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ページ遷移時 or 更新ボタン押下時に呼び出される
'*  備考        : False時のapintResultCode
'*              : G_CON_RESULT_CODE_NG_RETRY_POSSIBLE:異常時（リトライ可能）
'*              : G_CON_RESULT_CODE_NG               :異常時
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev.17.10.12 No.16_070 【その他】サーバ負荷とエラー対策(s-9)・更新を主キーだけで行うように修正 by 吉村
'*              : Rev 19.8.5   検索実行時の件数取得不具合修正(help-4016) by 末永
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xMappingCnt
    Dim xMappingTbl()
    Dim xMinRowNumber
    Dim xMaxRowNumber
    Dim xRowNumber
    Dim xMaxRowNumber2
    Dim xRowNumber2
    Dim xKigyoCode
    Dim xShokuzaiCode
    Dim xHenkanRate
    Dim xTaniCode
    Dim xIdx
    
    afUpdateWork_Input = False
    
    xMinRowNumber = apRequestDataMap.GetLng("hidMinRowNumber", 0)
    xMaxRowNumber = apRequestDataMap.GetLng("hidMaxRowNumber", 0)
    Call csOutputLogDebug("afUpdateWork_Input(default_vbsfunction.asp)", err.Description & ":xMinRowNumber=" & xMinRowNumber & ", xMaxRowNumber=" & xMaxRowNumber, apblnConst_DebugMode)
    If (xMaxRowNumber - xMinRowNumber) >= 0 Then
        Set xParameterList = New ParameterList
        'SQL文
        xSql = ""
        xSql = xSql & "SELECT"
        xSql = xSql & " [WG_中間棚卸2015].[企業CD]"         '0
        xSql = xSql & ",[WG_中間棚卸2015].[企業食材CD]"     '1
        xSql = xSql & ",[WG_中間棚卸2015].[変換倍率]"       '2
        xSql = xSql & ",[WG_中間棚卸2015].[単位CD]"         '3
        xSql = xSql & ",[WG_棚卸入力2015].[行番号]"         '4
        xSql = xSql & ",[WG_中間棚卸2015].[食材別行番号]"   '5
        xSql = xSql & " FROM [WG_中間棚卸2015] WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [WG_棚卸入力2015] WITH(NOLOCK)"
        xSql = xSql & " ON [WG_棚卸入力2015].[作成日時] = [WG_中間棚卸2015].[作成日時]"
        xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = [WG_中間棚卸2015].[AspitID]"
        xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = [WG_中間棚卸2015].[企業CD]"
        xSql = xSql & " AND [WG_棚卸入力2015].[企業食材CD] = [WG_中間棚卸2015].[企業食材CD]"
        xSql = xSql & " AND [WG_棚卸入力2015].[行番号] BETWEEN ? AND ?"
        Call xParameterList.AddNumeric(xMinRowNumber, 5, 0)     '行番号:Numeric(5, 0)
        Call xParameterList.AddNumeric(xMaxRowNumber, 5, 0)     '行番号:Numeric(5, 0)
        xSql = xSql & " WHERE [WG_中間棚卸2015].[作成日時] = ?"
        xSql = xSql & " AND [WG_中間棚卸2015].[AspitID] = ?"
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
            
        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xMappingCnt, xMappingTbl, "afUpdateWork_Input(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
            'リスト取得
        Case SQL_DATA_NONE
            apintResultCode = G_CON_RESULT_CODE_NG
            Set xParameterList = Nothing
            Exit Function
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                apintResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
        Set xParameterList = Nothing
        For xRowNumber = xMinRowNumber To xMaxRowNumber
            xMaxRowNumber2 = apRequestDataMap.GetLng("hidMaxRowNumber2_" & xRowNumber, 0)
            If xMaxRowNumber2 - 1 >= 0 Then
                For xRowNumber2 = 1 To xMaxRowNumber2
                    '[WG_中間棚卸2015]をレコード単位に更新
                    For xIdx = 0 To UBound(xMappingTbl, 2)
                        If CLng(xMappingTbl(4, xIdx)) = xRowNumber And CLng(xMappingTbl(5, xIdx)) = xRowNumber2 Then
                            xKigyoCode    = xMappingTbl(0, xIdx)
                            xShokuzaiCode = xMappingTbl(1, xIdx)
                            xHenkanRate   = xMappingTbl(2, xIdx)
                            xTaniCode     = xMappingTbl(3, xIdx)
                            Exit For
                        End If
                    Next
                    If Not afUpdateWork_Input_Row2(xRowNumber, xRowNumber2, xKigyoCode, xShokuzaiCode, xHenkanRate, xTaniCode) Then
                        Exit Function
                    End If
                Next
            End If
        Next
        
        '[WG_中間棚卸2015]のデータを[WG_棚卸入力2015]に反映
        If Not afUpdateWorkFromWGChukanTanaoroshi_MeisaiSearch(False) Then
            Exit Function
        End If
        
        'フラグのUPDATE
        If Not afInsertWork_UpdateFlags_MeisaiSearch() Then
            Exit Function
        End If
    End If
    
    afUpdateWork_Input = True
    
End Function


Function afUpdateWork_Input_Row2(ByVal vRowNumber, ByVal vRowNumber2, ByVal vKigyoCode, ByVal vShokuzaiCode, ByVal vHenkanRate, ByVal vTaniCode)
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Row2
'*  機能概要    : 画面の内容をワークテーブルに反映([WG_中間棚卸2015]のレコード単位の処理)
'*  引数        : ByVal vRowNumber    : 行番号
'*              : ByVal vRowNumber2   : 食材別行番号
'*              : ByVal vKigyoCode    : 企業CD
'*              : ByVal vShokuzaiCode : 企業食材CD
'*              : ByVal vHenkanRate   : 変換倍率
'*              : ByVal vTaniCode     : 単位CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ページ遷移時 or 更新ボタン押下時にafUpdateWork_Input()から呼び出される
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev.16.6.3   No.16_007 ホンダ開発  by 末永
'*              : Rev 16.10.3  DBタイムアウト対応 by 末永
'*              : Rev.17.10.12 No.16_070 【その他】サーバ負荷とエラー対策(s-9)・更新を主キーだけで行うように修正 by 吉村
'*              : Rev 18.11.14 No.18_006 同一食材の棚卸入力同時更新(s-784) by 石川
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xAmount
    Dim xNohinbi
    Dim xShoumiKigen
    Dim xRcdCount
    
    afUpdateWork_Input_Row2 = False
    
    xAmount = apRequestDataMap.GetCur("txtTanaAmount_" & vRowNumber & "_" & vRowNumber2, Null)
    If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
        apblnBikoDispFlg = apRequestDataMap.GetBool("blnBikoDispFlg")
        xNohinbi = apRequestDataMap.GetStr("txtNohinbi_" & vRowNumber & "_" & vRowNumber2)
        xShoumiKigen = apRequestDataMap.GetStr("txtShoumiKigen_" & vRowNumber & "_" & vRowNumber2)
    End If
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WG_中間棚卸2015] SET"
    xSql = xSql & " [棚卸数] = ?"
    Call xParameterList.AddMoney(xAmount)               '棚卸数:Money (数値(12,3))
    If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
        If apblnBikoDispFlg Then
            xSql = xSql & ",[納品日] = ?"
            Call xParameterList.AddVarchar(cfNullToDefault(xNohinbi,""),50)         '納品日:Varchar(50)
            xSql = xSql & ",[賞味期限] = ?"
            Call xParameterList.AddVarchar(cfNullToDefault(xShoumiKigen,""),50)     '賞味期限:Varchar(50)
        End If
    End If
    xSql = xSql & " ,[実績F更新日時] = ? "
    Call xParameterList.AddVarchar(cfNullToDefault(apstrUpdateDate, cfSetDatetime()), 19) 
    xSql = xSql & " WHERE [作成日時] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    xSql = xSql & " AND [AspitID] = ?"
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xSql = xSql & " AND [企業CD] = ?"
    Call xParameterList.AddNumeric(vKigyoCode, 8, 0)        '企業CD:Numeric(8, 0)
    xSql = xSql & " AND [企業食材CD] = ?"
    Call xParameterList.AddVarchar(vShokuzaiCode, 13)       '企業食材CD:Varchar(13)
    xSql = xSql & " AND [変換倍率] = ?"
    Call xParameterList.AddNumeric(vHenkanRate, 23, 15)     '変換倍率:Decimal(23, 15)
    xSql = xSql & " AND [単位CD] = ?"
    Call xParameterList.AddNumeric(vTaniCode, 4, 0)         '単位CD:Numeric(4, 0)
    'UPDATE実行
    Call csMonitorLog("default_vbsfunction.asp", "afUpdateWork_Input_Row2")
    Call csSQLMonitorLog("default_vbsfunction.asp", "afUpdateWork_Input_Row2", xSql, xParameterList)
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateWork_Input_Row2(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afUpdateWork_Input_Row2 = True
    
End Function


Function afUpdateWorkFromWGChukanTanaoroshi_MeisaiSearch(ByVal vIsFirst)
'************************************************************************
'*  関数名      : Function afUpdateWorkFromWGChukanTanaoroshi_MeisaiSearch
'*  機能概要    : [WG_中間棚卸2015]のデータを[WG_棚卸入力2015]に反映
'*  引数        : ByVal vIsFirst  : 検索時初回の場合True
'*  戻り値      : True:正常時、False:異常時
'*  備考        : False時のapintResultCode
'*              : G_CON_RESULT_CODE_NG_RETRY_POSSIBLE:異常時（リトライ可能）
'*              : G_CON_RESULT_CODE_NG               :異常時
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xAmount
    Dim xRcdCount
    
    afUpdateWorkFromWGChukanTanaoroshi_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WG_棚卸入力2015] SET"
    xSql = xSql & " [棚卸数] = 中間集計.棚卸数"
    If vIsFirst Then
        xSql = xSql & ",[検索時棚卸金額] = ROUND(中間集計.棚卸数 * [WG_棚卸入力2015].[棚卸単価], 0)"
    End If
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [AspitID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",ROUND(SUM([棚卸数] / [変換倍率]), 3) AS 棚卸数"
    xSql = xSql & " FROM [WG_中間棚卸2015]"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID, nvarchar(60)
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [AspitID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ") AS 中間集計"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID, nvarchar(60)
    xSql = xSql & " AND [WG_棚卸入力2015].[作成日時] = 中間集計.[作成日時]"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = 中間集計.[AspitID]"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = 中間集計.[企業CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業食材CD] = 中間集計.[企業食材CD]"
    If Not vIsFirst Then
        xSql = xSql & " AND [WG_棚卸入力2015].[行番号] BETWEEN ? AND ?"
        Call xParameterList.AddNumeric(apRequestDataMap.GetLng("hidMinRowNumber", 0), 5, 0) '行番号:Numeric(5, 0)
        Call xParameterList.AddNumeric(apRequestDataMap.GetLng("hidMaxRowNumber", 0), 5, 0) '行番号:Numeric(5, 0)
    End If
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'UPDATE実行
    Call csMonitorLog("default_vbsfunction.asp", "afUpdateWorkFromWGChukanTanaoroshi_MeisaiSearch")
    Call csSQLMonitorLog("default_vbsfunction.asp", "afUpdateWorkFromWGChukanTanaoroshi_MeisaiSearch", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateWorkFromWGChukanTanaoroshi_MeisaiSearch(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afUpdateWorkFromWGChukanTanaoroshi_MeisaiSearch = True
    
End Function


Function afGetKessanDayGatsudoFlg(ByVal vlngKigyoCd, ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByVal vlngKigyoCd    : 企業CD(OUT)
'*              : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : False時のapintResultCode
'*              : G_CON_RESULT_CODE_NO_DATA          :データ無し
'*              : G_CON_RESULT_CODE_NG_RETRY_POSSIBLE:異常時（リトライ可能）
'*              : G_CON_RESULT_CODE_NG               :異常時
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.10.3  DBタイムアウト対応 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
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
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rintKessanDay     = CLng(xTempTbl(0,0))
        rintGatsudoFlg    = CLng(xTempTbl(1,0))
        afGetKessanDayGatsudoFlg = True
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(default_vbsfunction.asp):SQL_DATA_NONE", xSql, xParameterList)
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afGetTenpoKubun(ByVal vlngKigyoCd, ByVal vintTenpoCd, ByRef rintTenpoKubun)
'************************************************************************
'*  関数名      : Function afGetTenpoKubun
'*  機能概要    : 店舗区分を取得
'*  引数        : ByVal vlngKigyoCd    : 企業CD(IN)
'*              : ByVal vintTenpoCd    : 店舗CD(IN)
'*              : ByRef rintTenpoKubun : 店舗区分(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : False時のapintResultCode
'*              : G_CON_RESULT_CODE_NG_RETRY_POSSIBLE:異常時（リトライ可能）
'*              : G_CON_RESULT_CODE_NG               :異常時
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.10.3  DBタイムアウト対応 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afGetTenpoKubun = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_店舗].[店舗区分]"
    xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
    xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(vintTenpoCd, 4, 0)   '店舗CD:Numeric(4, 0)
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rintTenpoKubun, "afGetTenpoKubun(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rintTenpoKubun     = CLng(rintTenpoKubun)
        afGetTenpoKubun = True
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetTenpoKubun(default_vbsfunction.asp):SQL_DATA_NONE", xSql, xParameterList)
        apintResultCode = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afGetTanaoroshiCalendarInfo(ByVal vlngKigyo, ByVal vintTenpoCd, ByVal vobjZaikoCtl, ByRef rListCnt, ByRef rListTbl)
'************************************************************************
'*  関数名      : Function afGetTanaoroshiCalendarInfo
'*  機能概要    : 棚卸カレンダー情報取得する
'*  引数        : ByVal vlngKigyo   : 企業CD(IN)
'*              : ByVal vintTenpoCd : 店舗CD(IN)
'*              : ByVal vobjZaikoCtl: 在庫コントロール情報(IN)
'*              : ByRef rListCnt    : 検索結果レコード数(OUT)
'*              : ByRef rListTbl    : リストデータ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : False時のapintResultCode
'*              : G_CON_RESULT_CODE_NG_RETRY_POSSIBLE:異常時（リトライ可能）
'*              : G_CON_RESULT_CODE_NG               :異常時
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.4.19  棚卸カレンダの仕様変更対応 by 土井
'*              : Rev 16.10.3  DBタイムアウト対応 by 末永
'************************************************************************
    Dim xstrNext1Gatsudo
    Dim xstrNext2Gatsudo
    Dim xstrKikanFrom
    Dim xstrKikanTo
    Dim xTemp
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xstrEnabledDate
    Dim xIsEnabled
    Dim xIdx
    
    afGetTanaoroshiCalendarInfo = False
    
    xstrNext1Gatsudo = Left(cfFormatDateYMD(DateAdd("m", 1, vobjZaikoCtl.strShimeYM & "/01")), 7)
    xstrNext2Gatsudo = Left(cfFormatDateYMD(DateAdd("m", 2, vobjZaikoCtl.strShimeYM & "/01")), 7)
    Call csGetGetudoDate(xstrNext1Gatsudo, apintKessanDay, apintGatsudoFlg, xstrKikanFrom, xTemp)
    Call csGetGetudoDate(xstrNext2Gatsudo, apintKessanDay, apintGatsudoFlg, xTemp, xstrKikanTo)
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " 棚卸カレンダー.[棚卸日]"
    xSql = xSql & ",COUNT([G_棚卸F].[企業食材CD]) AS 件数"
    xSql = xSql & ",SUM(ISNULL([G_棚卸F].[棚卸数], 0)) AS 棚卸数"
    xSql = xSql & ",SUM(ISNULL([G_棚卸F].[棚卸金額], 0)) AS 棚卸金額"
    xSql = xSql & ",1 AS isEnabled"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT DISTINCT"
    xSql = xSql & " [M_棚卸ｶﾚﾝﾀﾞｰ].[棚卸日]"
    xSql = xSql & " FROM [M_棚卸ｶﾚﾝﾀﾞｰ] WITH(NOLOCK) "
    xSql = xSql & " WHERE [M_棚卸ｶﾚﾝﾀﾞｰ].[企業CD] = ?"
    Call xParameterList.AddNumeric(vlngKigyo, 8, 0)         '企業CD:Numeric(8, 0)
    If vobjZaikoCtl.intTanaCalenderUseKubun = P_CON_TANA_CALENDER_USE_KUBUN_USE_TENPO Then
        xSql = xSql & " AND [M_棚卸ｶﾚﾝﾀﾞｰ].[店舗CD] = ?"
        Call xParameterList.AddNumeric(vintTenpoCd, 4, 0)   '店舗CD:Numeric(4, 0)
    End If
    xSql = xSql & " AND [M_棚卸ｶﾚﾝﾀﾞｰ].[棚卸日] BETWEEN ? AND ?"
    Call xParameterList.AddVarchar(xstrKikanFrom, 10)       '棚卸日:Varchar(10)
    Call xParameterList.AddVarchar(xstrKikanTo, 10)         '棚卸日:Varchar(10)
    xSql = xSql & ") AS 棚卸カレンダー"
    xSql = xSql & " LEFT JOIN [G_棚卸F] WITH(NOLOCK)"
    xSql = xSql & " ON [G_棚卸F].[年月日] = 棚卸カレンダー.[棚卸日]"
    xSql = xSql & " AND [G_棚卸F].[企業CD] = ?"
    Call xParameterList.AddNumeric(vlngKigyo, 8, 0)         '企業CD:Numeric(8, 0)
    xSql = xSql & " AND [G_棚卸F].[店舗CD] = ?"
    Call xParameterList.AddNumeric(vintTenpoCd, 4, 0)       '店舗CD:Numeric(4, 0)
    xSql = xSql & " GROUP BY"
    xSql = xSql & " 棚卸カレンダー.[棚卸日]"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " 棚卸カレンダー.[棚卸日]"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, rListCnt, rListTbl, "afGetTanaoroshiCalendarInfo(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'在庫基本マスタの「棚卸日表示区分」の選択値によって比較日付を変更する
		If vobjZaikoCtl.intDefaultTanaDayKubun = 0 Then
		    '前日以前の直近の場合
	    	xstrEnabledDate = cfFormatDateYMD(DateAdd("d", -1, Now))
		Else
		    '当日を含むの直近の場合
	    	xstrEnabledDate = cfFormatDateYMD(Now) 
		End If
        '編集可否を設定する(未来日は月末棚卸有効時の直近未来日が月度末日の場合のみ有効)
        xIsEnabled = 1
        For xIdx = 0 To rListCnt - 1
            rListTbl(4, xIdx) = xIsEnabled
            If xIsEnabled = 1 Then
                If CStr(rListTbl(0, xIdx)) > xstrEnabledDate Then
                    '直近未来日以降、通常は無効
                    xIsEnabled = 0
                    rListTbl(4, xIdx) = 0
                    If vobjZaikoCtl.intMonthEndTanaKubun <> P_CON_MONTH_END_TANA_KUBUN_NONE Then
                        If apintKessanDay = Day(rListTbl(0, xIdx)) Or (apintKessanDay = 99 And cfGetDaysInMonth(rListTbl(0, xIdx)) = Day(rListTbl(0, xIdx))) Then
                            '月末棚卸有効時で月度末日の場合例外的に有効
                            rListTbl(4, xIdx) = 1
                        End If
                    End If
                End If
            End If
        Next
        afGetTanaoroshiCalendarInfo = True
    Case SQL_DATA_NONE
        rListCnt = 0
        Erase rListTbl
        afGetTanaoroshiCalendarInfo = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Public Function afStringifyJSON_TanaoroshiCalendarInfo()
'************************************************************************
'*  関数名      : Function afStringifyJSON_TanaoroshiCalendarInfo
'*  機能概要    : 棚卸カレンダー情報のJSON形式の文字列を取得する
'*  引数        : 無し
'*  戻り値      : 棚卸カレンダー情報のJSON形式の文字列
'*  備考        :
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'************************************************************************
    Dim xTempDateYMD
    Dim xTempDate
    Dim xTempDateStr
    Dim xTempIsEndDay
    Dim xTempCount
    Dim xTempAmount
    Dim xTempKingaku
    Dim xTempIsEnabled
    Dim xIdx
    Dim xTmp
    xTmp = "["
    For xIdx = 0 To aplngTanaCalendarCnt - 1
        If xIdx > 0 Then
            xTmp = xTmp & ","
        End If
        xTempDateYMD = aparrTanaCalendarTbl(0, xIdx)
        xTempCount   = aparrTanaCalendarTbl(1, xIdx)
        xTempAmount  = aparrTanaCalendarTbl(2, xIdx)
        xTempKingaku = aparrTanaCalendarTbl(3, xIdx)
        xTempIsEnabled = aparrTanaCalendarTbl(4, xIdx)
        xTempDate = CDate(xTempDateYMD)
        xTempDateStr = cfFormatDateNengappi(xTempDate) & "(" & WeekDayName(Weekday(xTempDate), True) & ")"
        xTempIsEndDay = False
        If apobjZaikoCtl.intMonthEndTanaKubun <> P_CON_MONTH_END_TANA_KUBUN_NONE Then
            '月末棚卸が有効な場合、月度末日を判定する
            If apintKessanDay < 99 Then
                If Day(xTempDate) = apintKessanDay Then
                    xTempIsEndDay = True
                End If
            Else
                If Day(xTempDate) = cfGetDaysInMonth(xTempDate) Then
                    xTempIsEndDay = True
                End If
            End If
        End If
        
        xTmp = xTmp & "{" & afWrapStr("dateYMD")   & ":" & afWrapStr(xTempDateYMD)
        xTmp = xTmp & "," & afWrapStr("dateStr")   & ":" & afWrapStr(xTempDateStr)
        xTmp = xTmp & "," & afWrapStr("isEndDay")  & ":" & cfIIf(xTempIsEndDay, "true", "false")
        xTmp = xTmp & "," & afWrapStr("count")     & ":" & afWrapStr(FormatNumber(xTempCount, 0, -1, 0, -1))
        xTmp = xTmp & "," & afWrapStr("amount")    & ":" & afWrapStr(FormatNumber(xTempAmount, 0, -1, 0, -1))
        xTmp = xTmp & "," & afWrapStr("kingaku")   & ":" & afWrapStr(FormatNumber(xTempKingaku, 0, -1, 0, -1))
        xTmp = xTmp & "," & afWrapStr("isEnabled") & ":" & cfIIf(xTempIsEnabled, "true", "false")
        xTmp = xTmp & "}"
    Next
    xTmp = xTmp & "]"
    
    afStringifyJSON_TanaoroshiCalendarInfo = xTmp
End Function

Function afGetHacchuBunrui_FlagNoSelect()
'************************************************************************
'*  関数名      : Sub afGetHacchuBunrui_FlagNoSelect()
'*  機能概要    : 発注分類リストの「全ての発注分類」の表示制御フラグを返却する
'*  引数        : 無し
'*  戻り値      : 表示制御ﾌﾗｸﾞ(0:表示しない  1:表示する)
'*  備考        : 
'*  更新履歴    : Rev 18.9.19 No.18_048  【ウオクニ様対応含】棚卸入力画面の発注分類表示制御(s-880) 新規作成 by 藤本
'************************************************************************

    If apobjZaikoCtl.blnHacchuBunruiDispControlUse And (Not apobjHacchuControl.blnHacchuBunrui_FlagNoSelect) Then
        '[M_在庫基本].[発注分類表示内容_使用ﾌﾗｸﾞ]が1で[M_発注ｺﾝﾄﾛｰﾙ].[発注分類表示内容_選択なし]が0の場合-->非表示確定のため0を設定
	    afGetHacchuBunrui_FlagNoSelect = 0
    Else    
        '上記以外の場合-->[M_在庫基本]の設定に依存
	    afGetHacchuBunrui_FlagNoSelect = apobjZaikoCtl.lngHacchuBunrui_FlagNoSelect
    End If

End Function


Function afGetHacchuBunrui_EnableNotIncluded()
'************************************************************************
'*  関数名      : Sub afGetHacchuBunrui_EnableNotIncluded()
'*  機能概要    : 発注分類リストの「いずれの発注分類にも含まれない食材」の表示制御フラグを返却する
'*  引数        : 無し
'*  戻り値      : 表示制御ﾌﾗｸﾞ(0:表示しない  1:表示する)
'*  備考        : 
'*  更新履歴    : Rev 18.9.19 No.18_048  【ウオクニ様対応含】棚卸入力画面の発注分類表示制御(s-880) 新規作成 by 藤本
'************************************************************************

    '[M_在庫基本].[発注分類表示内容_使用ﾌﾗｸﾞ]で、[M_在庫基本],[M_発注ｺﾝﾄﾛｰﾙ]どちらの設定を見るか制御
    If apobjZaikoCtl.blnHacchuBunruiDispControlUse Then
	    afGetHacchuBunrui_EnableNotIncluded = apobjHacchuControl.lngHacchuBunrui_EnableNotIncluded
    Else
	    afGetHacchuBunrui_EnableNotIncluded = apobjZaikoCtl.lngHacchuBunrui_EnableNotIncluded
    End If

End Function


Function afGetHacchuBunrui_EnableIncludedAny()
'************************************************************************
'*  関数名      : Sub afGetHacchuBunrui_EnableIncludedAny()
'*  機能概要    : 発注分類リストの「いずれかの発注分類に含まれる食材」の表示制御フラグを返却する
'*  引数        : 無し
'*  戻り値      : 表示制御ﾌﾗｸﾞ(0:表示しない  1:表示する)
'*  備考        : 
'*  更新履歴    : Rev 18.9.19 No.18_048  【ウオクニ様対応含】棚卸入力画面の発注分類表示制御(s-880) 新規作成 by 藤本
'************************************************************************

    If apobjZaikoCtl.blnHacchuBunruiDispControlUse And (Not apobjHacchuControl.blnHacchuBunrui_EnableIncludedAny) Then
        '[M_在庫基本].[発注分類表示内容_使用ﾌﾗｸﾞ]が1で[M_発注ｺﾝﾄﾛｰﾙ].[発注分類表示内容_全食材]が0の場合-->非表示確定のため0を設定
	    afGetHacchuBunrui_EnableIncludedAny = 0
    Else    
        '上記以外の場合-->[M_在庫基本]の設定に依存
	    afGetHacchuBunrui_EnableIncludedAny = apobjZaikoCtl.lngHacchuBunrui_EnableIncludedAny
    End If

End Function

Sub awFormatAmount(ByVal vcurAmount)
'************************************************************************
'*  関数名      : Sub awFormatAmount()
'*  機能概要    : 数量のカンマ区切りフォーマット出力処理
'*  引数        : ByVal vcurAmount : 数量
'*  備考        : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'************************************************************************
    cwStr(cfFormatCommaNumber(vcurAmount, 3))
End Sub

Sub awFormatTanka(ByVal vcurTanka)
'************************************************************************
'*  関数名      : Sub awFormatTanka()
'*  機能概要    : 単価のカンマ区切りフォーマット出力処理
'*  引数        : ByVal vcurTanka : 単価
'*  備考        : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'************************************************************************
    cwStr(cfFormatCommaNumber(vcurTanka, 2))
End Sub

Sub awFormatKingaku(ByVal vcurKingaku)
'************************************************************************
'*  関数名      : Sub awFormatKingaku()
'*  機能概要    : 金額のカンマ区切りフォーマット出力処理
'*  引数        : ByVal vcurKingaku : 金額
'*  備考        : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'************************************************************************
    cwStr(cfFormatCommaNumber(vcurKingaku, 0))
End Sub


Function afWrapStr(ByVal vStr)
    afWrapStr = """" & vStr & """"
End Function
Function afWrapVal(ByVal vStr)
    afWrapVal = vStr
End Function
%>

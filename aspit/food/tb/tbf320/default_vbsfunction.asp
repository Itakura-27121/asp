<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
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
        xMessage = Replace(MSG_INF005, "{0}", "勤怠基本")
    Case 104
        xMessage = Replace(MSG_INF005, "{0}", "部署")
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
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub

Function afGetKessanDayGatsudoFlg(ByVal vlngKigyoCd, ByRef rlngKessanDay, ByRef rlngGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByVal vlngKigyoCd    : 企業CD(OUT)
'*              : ByRef rlngKessanDay  : 決算日(OUT)
'*              : ByRef rlngGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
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
    If vlngKigyoCd > 0 Then
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    Else
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, 0, "0", xParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " WHERE WK_店舗.企業CD = [M_企業].[企業CD]"
        xSql = xSql & ")"
        xSql = xSql & " ORDER BY [M_企業].[企業CD]"
    End If
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(default_vbsfunction.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rlngKessanDay     = CLng(xTempTbl(0,0))
        rlngGatsudoFlg    = CLng(xTempTbl(1,0))
        afGetKessanDayGatsudoFlg = True
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(default_vbsfunction.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        'SQL_NG
    End Select
    Set xParameterList = Nothing
    
End Function

Function afGetFcTenpoConfig(ByVal vKigyoCd, ByRef rErrorCode)
'************************************************************************
'*  関数名      : Function afGetFcTenpoConfig()
'*  機能概要    : FC店舗設定を取得
'*  引数        : ByVal vKigyoCd:企業CD
'*              : ByRef rErrorCode:エラーコード
'*  備考        :
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTemp
    Dim xResultCode

    afGetFcTenpoConfig = False

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " SELECT FC店舗設定"
    xSql = xSql & " FROM M_企業修正"
    xSql = xSql & " WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)     '企業CD, numeric(8, 0)

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afGetFcOwnerKigyoCd(kensaku_vbs.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        aplngFcTenpoConfig = CLng(xTemp)
    Case SQL_DATA_NONE
        rErrorCode = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
        rErrorCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)

        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afGetFcTenpoConfig = True

End Function

Function afGetKintaiKihonMasterInfo(ByVal vKigyoCd, ByRef rErrorCode)
'************************************************************************
'*  関数名      : Function afGetKintaiKihonMasterInfo()
'*  機能概要    : 勤怠基本マスタ情報を取得
'*  引数        : ByVal vKigyoCd:企業CD
'*              : ByRef rErrorCode:エラーコード
'*  備考        :
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xTempCnt
    Dim xTempTbl()

    afGetKintaiKihonMasterInfo = False

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " 締日"
    xSql = xSql & ",月度ﾌﾗｸﾞ"
    xSql = xSql & ",締日PA"
    xSql = xSql & ",月度ﾌﾗｸﾞPA"
    xSql = xSql & " FROM M_勤怠基本"
    xSql = xSql & " WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)              '企業CD, numeric(8, 0)


    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKintaiKihonMasterInfo(default_vbsfunction.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        aplngShimebi_Shain      = CLng(xTempTbl(0,0))
        aplngGatsudoFlg_Shain   = CLng(xTempTbl(1,0))
        aplngShimebi_PA         = CLng(xTempTbl(2,0))
        aplngGatsudoFlg_PA      = CLng(xTempTbl(3,0))

        '社員、PAの月度をそれぞれ算出
        Call csGetGetudo(cfSetDatetime, aplngShimebi_Shain, aplngGatsudoFlg_Shain, apstrGatsudo_Shain)
        Call csGetGetudo(cfSetDatetime, aplngShimebi_PA, aplngGatsudoFlg_PA, apstrGatsudo_PA)


    Case SQL_DATA_NONE
        rErrorCode = 103
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        rErrorCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afGetKintaiKihonMasterInfo = True
End Function



Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xlngRecordCnt
    Dim xIdx
    Dim xlngSelectFlg
    Dim xlngHyojiJun
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xTempCnt

    
    afUpdateWork_Input = False
    
    xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)

    

    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WTB_違算人件費再計算対象] SET"

    xSql = xSql & " [選択フラグ] = CASE WHEN [表示順] IN(0"
    For xIdx = 1 To xlngRecordCnt
        xlngSelectFlg           = apRequestDataMap.GetLng("blnSelectFlg_" & xIdx, 0)
        xlngHyojiJun            = apRequestDataMap.GetLng("lngHyojiJun_" & xIdx, 0)
        If xlngSelectFlg = 1 Then 
            xSql = xSql & ",?"
            Call xParameterList.AddNumeric(xlngHyojiJun,8,0)
        End If
    Next
    xSql = xSql & " ) THEN 1 ELSE 0 END"
    xSql = xSql & " FROM [WTB_違算人件費再計算対象]"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & " AND [表示順] BETWEEN ? AND ?"
    Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngHyojiJun_1", 0),8,0)
    Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngHyojiJun_" & xlngRecordCnt , 0),8,0)

    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateWork_Input(default_vbsfunction.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afUpdateWork_Input = True
    Case Else
        'SQL_NG
        afUpdateWork_Input = False
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)

    End Select
    Set xParameterList = Nothing

End Function

Function afGetGyotaiCd(ByVal vKigyoCd, ByVal vTenpoCd)
'************************************************************************
'*  関数名      : Function afGetGyotaiCd()
'*  機能概要    : 業態CDを取得
'*  引数        : vKigyoCd:企業CD
'*              : vTenpoCd:店舗CD
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xTemp

    afGetGyotaiCd = False

    Set xParameterList = New ParameterList
    xSql = xSql & " SELECT"
    xSql = xSql & " [業態CD]"
    xSql = xSql & " FROM [M_店舗]"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(vTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)    

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afGetGyotaiCd(kensakuAjax_KintaiRirekiLayer.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        aplngGyotaiCd = CLng(xTemp)

        afGetGyotaiCd = True
    Case SQL_DATA_NONE
        rErrorCode = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
        rErrorCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)

    End Select

    Set xParameterList = Nothing
End Function


Function afGetFcTenpoConfigAndKigyoCd()
'************************************************************************
'*  関数名      : Function afGetFcTenpoConfigAndKigyoCd()
'*  機能概要    : FC店舗設定、抽出条件企業CDを取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xTemp

    afGetFcTenpoConfigAndKigyoCd = False

    If aplngOwnerKigyoCd = 0 Then
        aplngKigyoCd_New = aplngKigyoCd
        aplngKigyoCd_Old = aplngKigyoCd
        apblnFcTenpoConfigDispFlg = False
        afGetFcTenpoConfigAndKigyoCd = True
        Exit Function
    End If
    '最新の設定を取得
    If Not afGetFcTenpoConfig(aplngOwnerKigyoCd, aplngResultCode) Then
        Exit Function
    End If
    aplngFcTenpoConfig_New = cfIIf(aplngFcTenpoConfig = 0,"準拠しない","準拠する")
    aplngKigyoCd_New = cfIIf(aplngFcTenpoConfig_New="準拠しない", aplngKigyoCd, aplngOwnerKigyoCd)

    Set xParameterList = New ParameterList
    '月度開始日の設定を取得
    xSql = ""
    xSql = xSql & " SELECT CASE WHEN [FC店舗設定] = 0 THEN '準拠しない' ELSE '準拠する' END"
    xSql = xSql & " FROM [M_履歴_企業修正] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [変更日付] >= ?"
    Call xParameterList.AddNumeric(aplngOwnerKigyoCd, 8, 0)  'FCｵｰﾅｰ企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)     '対象月度開始日, varchar(10)
    xSql = xSql & " ORDER BY [変更日付] ASC"

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afGetFcOwnerKigyoCd(default_vbsfunction.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        aplngFcTenpoConfig_Old = CStr(xTemp)

        aplngKigyoCd_Old = cfIIf(aplngFcTenpoConfig_Old="準拠しない", aplngKigyoCd, aplngOwnerKigyoCd)
    Case SQL_DATA_NONE
        aplngFcTenpoConfig_Old = aplngFcTenpoConfig_New
        aplngKigyoCd_Old = aplngKigyoCd_New
    Case Else
        'SQL_NG 
        rErrorCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    apblnFcTenpoConfigDispFlg = True

    afGetFcTenpoConfigAndKigyoCd = True

End Function


Function afGetKintaiKihonData(ByVal vblnDetailFlg)
'************************************************************************
'*  関数名      : Function afGetKintaiKihonData()
'*  機能概要    : 勤怠基本設定、カウント名を取得
'*  引数        : ByVal vblnDetailFlg:詳細表示フラグ
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xTempCnt
    Dim xTempTbl()
    Dim xKoumokuSql

    afGetKintaiKihonData = False

    xKoumokuSql = ""
    xKoumokuSql = xKoumokuSql & " CASE WHEN 締日 > 0 AND 締日 < 99 THEN CASE WHEN 月度ﾌﾗｸﾞ = 0 THEN STR(締日) + '（開始月）' WHEN 月度ﾌﾗｸﾞ = 1 THEN STR(締日) + '（終了月）' END "
    xKoumokuSql = xKoumokuSql & "      WHEN 締日 = 99 THEN CASE WHEN 月度ﾌﾗｸﾞ = 0 THEN '月末' WHEN 月度ﾌﾗｸﾞ = 1 THEN '月末' END END"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN 月度ﾌﾗｸﾞ = 0 THEN '（開始月）' WHEN 月度ﾌﾗｸﾞ = 1 THEN '（終了月）' END"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN 締日PA > 0 AND 締日PA < 99 THEN CASE WHEN 月度ﾌﾗｸﾞPA = 0 THEN STR(締日PA) + '（開始月）' WHEN 月度ﾌﾗｸﾞPA = 1 THEN STR(締日PA) + '（終了月）' END "
    xKoumokuSql = xKoumokuSql & "      WHEN 締日PA = 99 THEN CASE WHEN 月度ﾌﾗｸﾞPA = 0 THEN '月末' WHEN 月度ﾌﾗｸﾞPA = 1 THEN '月末' END END"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN 月度ﾌﾗｸﾞPA = 0 THEN '（開始月）' WHEN 月度ﾌﾗｸﾞPA = 1 THEN '（終了月）' END"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [人件費適用区分] = 0 THEN '所属店舗情報' ELSE '応援先店舗情報' END"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [人件費まるめ区分] = 0 THEN '日々まるめ' ELSE '月まるめ' END"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [金額計算端数] = 0 THEN '切り上げ' WHEN [金額計算端数] = 1 THEN '切り捨て' ELSE '四捨五入' END"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [月給計上] = 0 THEN '対象月の日数で日割' ELSE '月末日に一括計上' END"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [交通費計上] = 0 THEN '対象月の日数で日割' ELSE '月末日に一括計上' END"
    xKoumokuSql = xKoumokuSql & ",[ｶｳﾝﾄ1名称]"
    xKoumokuSql = xKoumokuSql & ",[ｶｳﾝﾄ2名称]"
    xKoumokuSql = xKoumokuSql & ",[ｶｳﾝﾄ3名称]"
    xKoumokuSql = xKoumokuSql & ",[更新日付]"

    Set xParameterList = New ParameterList
    '最新の設定を取得
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & xKoumokuSql
    xSql = xSql & " FROM M_勤怠基本 WITH(NOLOCK)"
    xSql = xSql & " WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd_New, 8, 0)  '抽出条件企業CD, numeric(8, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKintaiKihonData(default_vbsfunction.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        aplngShimebi_Shain_New      = CStr(xTempTbl(0,0))
        aplngGatsudoFlg_Shain_New   = CStr(xTempTbl(1,0))
        aplngShimebi_PA_New         = CStr(xTempTbl(2,0))
        aplngGatsudoFlg_PA_New      = CStr(xTempTbl(3,0))
        aplngJinkenhiKbn_New        = CStr(xTempTbl(4,0))
        aplngJinkenhiMarumeKbn_New  = CStr(xTempTbl(5,0))
        aplngKingakuHasuu_New       = CStr(xTempTbl(6,0))
        aplngGekkyuuKeijo_New       = CStr(xTempTbl(7,0))
        aplngKoutsuhiKeijo_New      = CStr(xTempTbl(8,0))
        apstrCountName1_New         = CStr(xTempTbl(9,0))
        apstrCountName2_New         = CStr(xTempTbl(10,0))
        apstrCountName3_New         = CStr(xTempTbl(11,0))
        apstrUpdateDate_New         = CStr(xTempTbl(12,0))
    Case Else
        'SQL_NG & SQL_DATA_NONE
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)

        Set xParameterList = Nothing
        Exit Function
    End Select

    If cfFormatDateYMD(apstrUpdateDate_New) < apstrGatsudoFrom Then
        '更新日付＜月度開始日 の場合
        aplngShimebi_Shain_Old      = aplngShimebi_Shain_New     
        aplngGatsudoFlg_Shain_Old   = aplngGatsudoFlg_Shain_New  
        aplngShimebi_PA_Old         = aplngShimebi_PA_New        
        aplngGatsudoFlg_PA_Old      = aplngGatsudoFlg_PA_New     
        aplngJinkenhiKbn_Old        = aplngJinkenhiKbn_New       
        aplngJinkenhiMarumeKbn_Old = aplngJinkenhiMarumeKbn_New
        aplngKingakuHasuu_Old       = aplngKingakuHasuu_New      
        aplngGekkyuuKeijo_Old       = aplngGekkyuuKeijo_New      
        aplngKoutsuhiKeijo_Old      = aplngKoutsuhiKeijo_New     
        apstrCountName1_Old         = apstrCountName1_New        
        apstrCountName2_Old         = apstrCountName2_New        
        apstrCountName3_Old         = apstrCountName3_New        
        apstrUpdateDate_Old         = apstrUpdateDate_New    

        apblnKintaiKihonUpdateFlg = False
        afGetKintaiKihonData = True
        Set xParameterList = Nothing    
        Exit Function    
    End If

    xParameterList.Clear()
    '月度開始日の設定を取得
    xSql = ""
    xSql = xSql & " SELECT TOP 1"
    xSql = xSql & xKoumokuSql
    xSql = xSql & " FROM [M_履歴_勤怠基本] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd_Old, 8, 0)  '抽出条件企業CD, numeric(8, 0)
    xSql = xSql & " AND [変更日付] >= ?"
    xSql = xSql & " AND [更新日付] < ?"
    Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)     '対象月度開始日, varchar(10)
    Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)     '対象月度開始日, varchar(10)
    xSql = xSql & " ORDER BY [変更日付] ASC"

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKintaiKihonData(default_vbsfunction.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        aplngShimebi_Shain_Old      = CStr(xTempTbl(0,0))
        aplngGatsudoFlg_Shain_Old   = CStr(xTempTbl(1,0))
        aplngShimebi_PA_Old         = CStr(xTempTbl(2,0))
        aplngGatsudoFlg_PA_Old      = CStr(xTempTbl(3,0))
        aplngJinkenhiKbn_Old        = CStr(xTempTbl(4,0))
        aplngJinkenhiMarumeKbn_Old  = CStr(xTempTbl(5,0))
        aplngKingakuHasuu_Old       = CStr(xTempTbl(6,0))
        aplngGekkyuuKeijo_Old       = CStr(xTempTbl(7,0))
        aplngKoutsuhiKeijo_Old      = CStr(xTempTbl(8,0))
        apstrCountName1_Old         = CStr(xTempTbl(9,0))
        apstrCountName2_Old         = CStr(xTempTbl(10,0))
        apstrCountName3_Old         = CStr(xTempTbl(11,0))
        apstrUpdateDate_Old         = CStr(xTempTbl(12,0))
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)

        Set xParameterList = Nothing
        Exit Function
    End Select

    If vblnDetailFlg Then
        xParameterList.Clear()
        xSql = ""
        xSql = xSql & " SELECT"
        xSql = xSql & xKoumokuSql
        xSql = xSql & " FROM [M_履歴_勤怠基本]"
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(aplngKigyoCd_Old, 8, 0)  '抽出条件企業CD, numeric(8, 0)
        xSql = xSql & " AND [更新日付] >= ?"
        xSql = xSql & " AND [更新日付] < ?"
        Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)     '対象月度開始日, varchar(10)
        Call xParameterList.AddVarchar(cfFormatDateYMD(DateAdd("D", 1, apstrGatsudoTo)), 10)     '対象月度終了日, varchar(10)
        xSql = xSql & " ORDER BY [更新日付] ASC"

        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apMeisaiCnt, apMeisaiTbl, "afGetKintaiKihonData(default_vbsfunction.asp)", agstrLogName, agblnDebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
        Case Else
            'SQL_NG
            aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)

            Set xParameterList = Nothing
            Exit Function
        End Select
    End If


    Set xParameterList = Nothing

    
    afGetKintaiKihonData = True

End Function


Function afGetKoutsuhiMax(ByVal vblnDetailFlg)
'************************************************************************
'*  関数名      : Function afGetKoutsuhiMax()
'*  機能概要    : 交通費上限を取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xTempCnt
    Dim xTempTbl()
    Dim xTempCnt2
    Dim xTempTbl2()
    Dim xKoumokuSql

    afGetKoutsuhiMax = False

    xKoumokuSql = ""
    xKoumokuSql = xKoumokuSql & " [交通費]"
    xKoumokuSql = xKoumokuSql & ",[店舗CD]"
    xKoumokuSql = xKoumokuSql & ",[更新日付]"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [店舗CD] = 0 THEN '企業単位'"
    xKoumokuSql = xKoumokuSql & " ELSE '店舗単位' END AS 設定単位"

    Set xParameterList = New ParameterList
    '最新の設定を取得
    xSql = ""
    xSql = xSql & " SELECT TOP 1"
    xSql = xSql & xKoumokuSql
    xSql = xSql & " FROM [M_勤怠基本交通費] WITH(NOLOCK)"
    If aplngKigyoCd_Old = aplngOwnerKigyoCd Then
        xSql = xSql & " WHERE (([企業CD] = ? AND [店舗CD] = ?)"
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '所属企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)  '所属店舗CD, numeric(4, 0)
        xSql = xSql & " OR (企業CD = ? AND 店舗CD = 0))"
        Call xParameterList.AddNumeric(aplngOwnerKigyoCd, 8, 0)  'FCｵｰﾅｰ企業CD, numeric(8, 0)
    Else
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '所属企業CD, numeric(8, 0)
        xSql = xSql & " AND [店舗CD] IN (0,?)"
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)  '所属店舗CD, numeric(4, 0)
    End If
    xSql = xSql & " ORDER BY [店舗CD] DESC"

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKoutsuhiMax(default_vbsfunction.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        aplngKoutsuhi_New           = CLng(xTempTbl(0,0))
        aplngTenpoCd_New            = CLng(xTempTbl(1,0))
        apstrUpdateDate_New         = CStr(xTempTbl(2,0))
        apstrSetteiTani_New         = CStr(xTempTbl(3,0))

        If aplngTenpoCd_New <> 0 And cfFormatDateYMD(apstrUpdateDate_New) < apstrGatsudoFrom Then
            aplngKoutsuhi_Old       = aplngKoutsuhi_New
            apstrSetteiTani_Old     = apstrSetteiTani_New
            apblnKoutsuhiUpdateFlg  = False
            afGetKoutsuhiMax        = True
            Set xParameterList      = Nothing    
            Exit Function
        End If
    Case SQL_DATA_NONE
        aplngTenpoCd_New            = -1
    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)

        Set xParameterList = Nothing
        Exit Function
    End Select

    xParameterList.Clear()

    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & xKoumokuSql
    xSql = xSql & " FROM [M_勤怠基本交通費]"
    If aplngKigyoCd_Old = aplngOwnerKigyoCd Then
        xSql = xSql & " WHERE (([企業CD] = ? AND [店舗CD] = ?)"
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '所属企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)  '所属店舗CD, numeric(4, 0)
        xSql = xSql & " OR (企業CD = ? AND 店舗CD = 0))"
        Call xParameterList.AddNumeric(aplngOwnerKigyoCd, 8, 0)  'FCｵｰﾅｰ企業CD, numeric(8, 0)
    Else
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '所属企業CD, numeric(8, 0)
        xSql = xSql & " AND [店舗CD] IN (0,?)"
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)  '所属店舗CD, numeric(4, 0)
    End If
    xSql = xSql & " AND [更新日付] < ?"
    Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)     '対象月度開始日, varchar(10)
    xSql = xSql & " UNION ALL"
    xSql = xSql & " SELECT "
    xSql = xSql & " [交通費]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[更新日付]"
    xSql = xSql & ",CASE WHEN [店舗CD] = 0 THEN '企業単位'"
    xSql = xSql & " ELSE '店舗単位' END AS 設定単位"
    xSql = xSql & " FROM [M_履歴_勤怠基本交通費]"
    If aplngKigyoCd_Old = aplngOwnerKigyoCd Then
        xSql = xSql & " WHERE (([企業CD] = ? AND [店舗CD] = ?)"
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '所属企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)  '所属店舗CD, numeric(4, 0)
        xSql = xSql & " OR (企業CD = ? AND 店舗CD = 0))"
        Call xParameterList.AddNumeric(aplngOwnerKigyoCd, 8, 0)  'FCｵｰﾅｰ企業CD, numeric(8, 0)
    Else
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '所属企業CD, numeric(8, 0)
        xSql = xSql & " AND [店舗CD] IN (0,?)"
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)  '所属店舗CD, numeric(4, 0)
    End If
    xSql = xSql & " AND [変更日付] >= ?"
    Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)     '対象月度開始日, varchar(10)
    xSql = xSql & " AND [更新日付] < ?"
    Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)     '対象月度開始日, varchar(10)
    xSql = xSql & " ORDER BY [店舗CD] DESC, [更新日付] DESC"

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt2, xTempTbl2, "afGetKoutsuhiMax(default_vbsfunction.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        aplngKoutsuhi_Old           = CLng(xTempTbl2(0,0))
        aplngTenpoCd_Old            = CLng(xTempTbl2(1,0))
        apstrUpdateDate_Old         = CStr(xTempTbl2(2,0))
        apstrSetteiTani_Old         = CStr(xTempTbl2(3,0))
        If aplngKigyoCd_Old = aplngKigyoCd_New And aplngTenpoCd_Old = aplngTenpoCd_New And apstrUpdateDate_Old = apstrUpdateDate_New Then
            apblnKoutsuhiUpdateFlg = False
        End If
    Case SQL_DATA_NONE
        aplngTenpoCd_Old = -1
    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)

        Set xParameterList = Nothing
        Exit Function
    End Select

    If xTempCnt = 0 And xTempCnt2 = 0 Then
        apblnKoutsuhiDispFlg = False
    End If

    If vblnDetailFlg Then
        xParameterList.Clear()
        xSql = ""
        xSql = xSql & " SELECT "
        xSql = xSql & xKoumokuSql
        xSql = xSql & " FROM [M_履歴_勤怠基本交通費]"
        If aplngTenpoCd_Old <> 0 And aplngTenpoCd_New <> 0 Then
            '店舗単位のみ
            xSql = xSql & " WHERE [企業CD] = ?"
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '所属企業CD, numeric(8, 0)
            xSql = xSql & " AND [店舗CD] = ?"
            Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)  '所属店舗CD, numeric(4, 0)    
        ElseIf aplngTenpoCd_Old = 0 And aplngTenpoCd_New = 0 Then
            '企業単位のみ
            xSql = xSql & " WHERE [企業CD] = ?"
            Call xParameterList.AddNumeric(cfIIf(aplngKigyoCd_Old = aplngOwnerKigyoCd, aplngOwnerKigyoCd, aplngKigyoCd), 8, 0)  '所属企業CD, numeric(8, 0)
            xSql = xSql & " AND [店舗CD] = 0"
        Else
            '全ての設定単位
            xSql = xSql & " WHERE (([企業CD] = ? AND [店舗CD] IN(0,?))"
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '所属企業CD, numeric(8, 0)
            Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)  '所属店舗CD, numeric(4, 0)
            If aplngFcTenpoConfig = 1 Then
                xSql = xSql & " OR ([企業CD] = ? AND [店舗CD] = 0))"
                Call xParameterList.AddNumeric(aplngOwnerKigyoCd, 8, 0)  'FCｵｰﾅｰ企業CD, numeric(8, 0)    
            Else
                xSql = xSql & ")"
            End If
        End If

        xSql = xSql & " AND [更新日付] >= ?"
        Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)     '対象月度開始日, varchar(10)
        xSql = xSql & " AND [更新日付] < ?"
        Call xParameterList.AddVarchar(cfFormatDateYMD(DateAdd("D", 1, apstrGatsudoTo)), 10)     '対象月度終了日, varchar(10)
        xSql = xSql & " ORDER BY [更新日付] ASC, [店舗CD] DESC"

        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apMeisaiCnt, apMeisaiTbl, "afGetKintaiKihonData(default_vbsfunction.asp)", agstrLogName, agblnDebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
        Case Else
            'SQL_NG
            aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set xParameterList = Nothing
            Exit Function
        End Select
    End If

    Set xParameterList = Nothing

    afGetKoutsuhiMax = True

End Function

Function afGetCountTanka(ByVal vblnDetailFlg)
'************************************************************************
'*  関数名      : Function afGetCountTanka()
'*  機能概要    : カウント単価設定を取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xTempCnt
    Dim xTempTbl()
    Dim xTempCnt2
    Dim xTempTbl2()
    Dim xKoumokuSql

    afGetCountTanka = False

    xKoumokuSql = xKoumokuSql & " [店舗CD]"
    xKoumokuSql = xKoumokuSql & ",[ｶｳﾝﾄ1単価]"
    xKoumokuSql = xKoumokuSql & ",[ｶｳﾝﾄ2単価]"
    xKoumokuSql = xKoumokuSql & ",[ｶｳﾝﾄ3単価]"
    xKoumokuSql = xKoumokuSql & ",[ｶｳﾝﾄ1計上区分]"
    xKoumokuSql = xKoumokuSql & ",[ｶｳﾝﾄ2計上区分]"
    xKoumokuSql = xKoumokuSql & ",[ｶｳﾝﾄ3計上区分]"
    xKoumokuSql = xKoumokuSql & ",[更新日付]"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [店舗CD] = 0 THEN '企業単位'"
    xKoumokuSql = xKoumokuSql & " ELSE '店舗単位' END AS 設定単位"

    Set xParameterList = New ParameterList
    '最新の設定を取得
    xSql = ""
    xSql = xSql & " SELECT TOP 1"
    xSql = xSql & xKoumokuSql
    xSql = xSql & " FROM [M_勤怠基本ｶｳﾝﾄ単価設定] WITH(NOLOCK)" 
    If aplngKigyoCd_Old = aplngOwnerKigyoCd Then
        xSql = xSql & " WHERE (([企業CD] = ? AND [店舗CD] = ?)"
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '所属企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)  '所属店舗CD, numeric(4, 0)
        xSql = xSql & " OR (企業CD = ? AND 店舗CD = 0))"
        Call xParameterList.AddNumeric(aplngOwnerKigyoCd, 8, 0)  'FCｵｰﾅｰ企業CD, numeric(8, 0)
    Else
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '所属企業CD, numeric(8, 0)
        xSql = xSql & " AND [店舗CD] IN (0,?)"
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)  '所属店舗CD, numeric(4, 0)
    End If
    xSql = xSql & " ORDER BY [店舗CD] DESC"

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetCountTanka(default_vbsfunction.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        aplngTenpoCd_New        = CLng(xTempTbl(0,0))
        aplngCount1Tanka_New    = CLng(xTempTbl(1,0))
        aplngCount2Tanka_New    = CLng(xTempTbl(2,0))
        aplngCount3Tanka_New    = CLng(xTempTbl(3,0))
        aplngCount1KeijoKbn_New = CLng(xTempTbl(4,0))
        aplngCount2KeijoKbn_New = CLng(xTempTbl(5,0))
        aplngCount3KeijoKbn_New = CLng(xTempTbl(6,0))
        apstrUpdateDate_New     = CStr(xTempTbl(7,0))
        apstrSetteiTani_New     = CStr(xTempTbl(8,0))

        If aplngTenpoCd_New <> 0 And cfFormatDateYMD(apstrUpdateDate_New) < apstrGatsudoFrom Then
            aplngCount1Tanka_Old    = aplngCount1Tanka_New
            aplngCount2Tanka_Old    = aplngCount2Tanka_New
            aplngCount3Tanka_Old    = aplngCount3Tanka_New
            aplngCount1KeijoKbn_Old = aplngCount1KeijoKbn_New
            aplngCount2KeijoKbn_Old = aplngCount2KeijoKbn_New
            aplngCount3KeijoKbn_Old = aplngCount3KeijoKbn_New
            apstrSetteiTani_Old     = apstrSetteiTani_New
            apblnCountTankaUpdateFlg = False
            afGetCountTanka = True
            Set xParameterList = Nothing    
            Exit Function
        End If
    Case SQL_DATA_NONE
        aplngTenpoCd_New            = -1
    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)

        Set xParameterList = Nothing
        Exit Function
    End Select



    xParameterList.Clear()
    '月度開始時点の設定を取得
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & xKoumokuSql
    xSql = xSql & " FROM [M_勤怠基本ｶｳﾝﾄ単価設定]" 
    If aplngKigyoCd_Old = aplngOwnerKigyoCd Then
        xSql = xSql & " WHERE (([企業CD] = ? AND [店舗CD] = ?)"
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '所属企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)  '所属店舗CD, numeric(4, 0)
        xSql = xSql & " OR (企業CD = ? AND 店舗CD = 0))"
        Call xParameterList.AddNumeric(aplngOwnerKigyoCd, 8, 0)  'FCｵｰﾅｰ企業CD, numeric(8, 0)
    Else
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '所属企業CD, numeric(8, 0)
        xSql = xSql & " AND [店舗CD] IN (0,?)"
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)  '所属店舗CD, numeric(4, 0)
    End If
    xSql = xSql & " AND [更新日付] < ?"
    Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)     '対象月度開始日, varchar(10)
    xSql = xSql & " UNION ALL"
    xSql = xSql & " SELECT"
    xSql = xSql & xKoumokuSql
    xSql = xSql & " FROM [M_履歴_勤怠基本ｶｳﾝﾄ単価設定] WITH(NOLOCK)" 
    If aplngKigyoCd_Old = aplngOwnerKigyoCd Then
        xSql = xSql & " WHERE (([企業CD] = ? AND [店舗CD] = ?)"
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '所属企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)  '所属店舗CD, numeric(4, 0)
        xSql = xSql & " OR (企業CD = ? AND 店舗CD = 0))"
        Call xParameterList.AddNumeric(aplngOwnerKigyoCd, 8, 0)  'FCｵｰﾅｰ企業CD, numeric(8, 0)
    Else
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '所属企業CD, numeric(8, 0)
        xSql = xSql & " AND [店舗CD] IN (0,?)"
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)  '所属店舗CD, numeric(4, 0)
    End If
    xSql = xSql & " AND [変更日付] >= ?"
    Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)     '対象月度開始日, varchar(10)
    xSql = xSql & " AND [更新日付] < ?"
    Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)     '対象月度開始日, varchar(10)
    xSql = xSql & " ORDER BY [店舗CD] DESC, [更新日付] DESC"

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt2, xTempTbl2, "afGetCountTanka(default_vbsfunction.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        aplngTenpoCd_Old        = CLng(xTempTbl2(0,0))
        aplngCount1Tanka_Old    = CLng(xTempTbl2(1,0))
        aplngCount2Tanka_Old    = CLng(xTempTbl2(2,0))
        aplngCount3Tanka_Old    = CLng(xTempTbl2(3,0))
        aplngCount1KeijoKbn_Old = CLng(xTempTbl2(4,0))
        aplngCount2KeijoKbn_Old = CLng(xTempTbl2(5,0))
        aplngCount3KeijoKbn_Old = CLng(xTempTbl2(6,0))
        apstrUpdateDate_Old     = CStr(xTempTbl2(7,0))
        apstrSetteiTani_Old     = CStr(xTempTbl2(8,0))
        If aplngKigyoCd_Old = aplngKigyoCd_New And aplngTenpoCd_Old = aplngTenpoCd_New And apstrUpdateDate_Old = apstrUpdateDate_New Then
            apblnCountTankaUpdateFlg = False
        End If
    Case SQL_DATA_NONE
        aplngTenpoCd_Old            = -1
    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)

        Set xParameterList = Nothing
        Exit Function
    End Select

    If xTempCnt = 0 And xTempCnt2 = 0 Then
        apblnCountTankaDispFlg = False
    End If

    If vblnDetailFlg Then
        xParameterList.Clear()
        xSql = ""
        xSql = xSql & " SELECT"
        xSql = xSql & xKoumokuSql                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            
        xSql = xSql & " FROM [M_履歴_勤怠基本ｶｳﾝﾄ単価設定] WITH(NOLOCK)" 
        If aplngTenpoCd_Old <> 0 And aplngTenpoCd_New <> 0 Then
            '店舗単位のみ
            xSql = xSql & " WHERE [企業CD] = ?"
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '所属企業CD, numeric(8, 0)
            xSql = xSql & " AND [店舗CD] = ?"
            Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)  '所属店舗CD, numeric(4, 0)    
        ElseIf aplngTenpoCd_Old = 0 And aplngTenpoCd_New = 0 Then
            '企業単位のみ
            xSql = xSql & " WHERE [企業CD] = ?"
            Call xParameterList.AddNumeric(cfIIf(aplngKigyoCd_Old = aplngOwnerKigyoCd, aplngOwnerKigyoCd, aplngKigyoCd), 8, 0)  '所属企業CD, numeric(8, 0)
            xSql = xSql & " AND [店舗CD] = 0"
        Else
            '全ての設定単位
            xSql = xSql & " WHERE (([企業CD] = ? AND [店舗CD] IN(0,?))"
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '所属企業CD, numeric(8, 0)
            Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)  '所属店舗CD, numeric(4, 0)
            If aplngFcTenpoConfig = 1 Then
                xSql = xSql & " OR ([企業CD] = ? AND [店舗CD] = 0))"
                Call xParameterList.AddNumeric(aplngOwnerKigyoCd, 8, 0)  'FCｵｰﾅｰ企業CD, numeric(8, 0)    
            Else
                xSql = xSql & ")"
            End If
        End If


        xSql = xSql & " AND [更新日付] >= ?"
        Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)     '対象月度開始日, varchar(10)
        xSql = xSql & " AND [更新日付] < ?"
        Call xParameterList.AddVarchar(cfFormatDateYMD(DateAdd("D", 1, apstrGatsudoTo)), 10)      '対象月度終了日, varchar(10)
        xSql = xSql & " ORDER BY [店舗CD] DESC, [更新日付] ASC"

        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apMeisaiCnt, apMeisaiTbl, "afGetCountTanka(default_vbsfunction.asp)", agstrLogName, agblnDebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
        Case Else
            'SQL_NG
            aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)

            Set xParameterList = Nothing
            Exit Function
        End Select
    End If

    Set xParameterList = Nothing

    afGetCountTanka = True

End Function


Function afGetTankaJikan(ByVal vblnDetailFlg)
'************************************************************************
'*  関数名      : Function afGetTankaJikan()
'*  機能概要    : 単価時間設定を取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xTempCnt
    Dim xTempTbl()
    Dim xTempCnt2
    Dim xTempTbl2()
    Dim xIdx
    Dim xIdx2
    Dim xCount
    Dim xKoumokuSql
    Dim xExistGatsudoFromData

    afGetTankaJikan = False

    aparrTankaJikanCnt_Old = 0
    aparrTankaJikanCnt_New = 0

    Set xParameterList = New ParameterList
    'SQL取得項目
    xKoumokuSql = ""
    xKoumokuSql = xKoumokuSql & " WK_0.更新日付"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN WK_0.[店舗CD] = 0 AND WK_0.[業態CD] = 0 THEN '企業単位'"
    xKoumokuSql = xKoumokuSql & " WHEN WK_0.[店舗CD] = 0 THEN '業態単位'"
    xKoumokuSql = xKoumokuSql & " ELSE '店舗単位' END AS 設定単位"
    For xIdx = 0 To 5
        xKoumokuSql = xKoumokuSql & ",CASE WHEN WK_" & xIdx & ".更新日付 IS NULL THEN 0 ELSE 1 END"
        xKoumokuSql = xKoumokuSql & ",CASE WHEN WK_" & xIdx & ".[単価1UP設定区分] = 0     THEN REPLACE(CONVERT(nvarchar,CONVERT(money, WK_" & xIdx & ".[単価1UP設定]),    1), '.00', '') + '円' ELSE REPLACE(CONVERT(nvarchar,CONVERT(money, WK_" & xIdx & ".[単価1UP設定] * 100), 1), '.00', '') + '％' END AS 単価1UP設定"
        xKoumokuSql = xKoumokuSql & ",CASE WHEN WK_" & xIdx & ".[単価2UP設定区分] = 0     THEN REPLACE(CONVERT(nvarchar,CONVERT(money, WK_" & xIdx & ".[単価2UP設定]),    1), '.00', '') + '円' ELSE REPLACE(CONVERT(nvarchar,CONVERT(money, WK_" & xIdx & ".[単価2UP設定] * 100), 1), '.00', '') + '％' END AS 単価2UP設定"
        xKoumokuSql = xKoumokuSql & ",CASE WHEN WK_" & xIdx & ".[単価3UP設定区分] = 0     THEN REPLACE(CONVERT(nvarchar,CONVERT(money, WK_" & xIdx & ".[単価3UP設定]),    1), '.00', '') + '円' ELSE REPLACE(CONVERT(nvarchar,CONVERT(money, WK_" & xIdx & ".[単価3UP設定] * 100), 1), '.00', '') + '％' END AS 単価3UP設定"
        xKoumokuSql = xKoumokuSql & ",CASE WHEN WK_" & xIdx & ".[単価4UP設定区分] = 0     THEN REPLACE(CONVERT(nvarchar,CONVERT(money, WK_" & xIdx & ".[単価4UP設定]),    1), '.00', '') + '円' ELSE REPLACE(CONVERT(nvarchar,CONVERT(money, WK_" & xIdx & ".[単価4UP設定] * 100), 1), '.00', '') + '％' END AS 単価4UP設定"
        xKoumokuSql = xKoumokuSql & ",CASE WHEN WK_" & xIdx & ".[残業UP設定区分] = 0      THEN REPLACE(CONVERT(nvarchar,CONVERT(money, WK_" & xIdx & ".[残業UP設定]),     1), '.00', '') + '円' ELSE REPLACE(CONVERT(nvarchar,CONVERT(money, WK_" & xIdx & ".[残業UP設定] * 100), 1), '.00', '') + '％' END AS 残業UP設定"
        xKoumokuSql = xKoumokuSql & ",CASE WHEN WK_" & xIdx & ".[基本単価UP設定区分] = 0  THEN REPLACE(CONVERT(nvarchar,CONVERT(money, WK_" & xIdx & ".[基本単価UP設定]), 1), '.00', '') + '円' ELSE REPLACE(CONVERT(nvarchar,CONVERT(money, WK_" & xIdx & ".[基本単価UP設定] * 100), 1), '.00', '') + '％' END AS 基本単価UP設定"
        xKoumokuSql = xKoumokuSql & ",CASE WHEN WK_" & xIdx & ".[特定単価UP区分] = 0      THEN 'しない' WHEN WK_" & xIdx & ".[特定単価UP区分] = 1 THEN 'する' END"
        xKoumokuSql = xKoumokuSql & ",CASE WHEN WK_" & xIdx & ".[特殊日付FROM] <> '' THEN WK_" & xIdx & ".[特殊日付FROM] + '～' + WK_" & xIdx & ".[特殊日付TO] ELSE '' END"
        xKoumokuSql = xKoumokuSql & ",WK_" & xIdx & ".[特殊日付TO]"
    Next
    xKoumokuSql = xKoumokuSql & " ,WK_0.[店舗CD]"
    xKoumokuSql = xKoumokuSql & " ,WK_0.[業態CD]"


    '最新設定の設定を取得
    xSql = ""
    xSql = xSql & " SELECT TOP 1"
    xSql = xSql & xKoumokuSql
    xSql = xSql & " FROM [M_単価時間設定] WK_0 WITH(NOLOCK)"

    For xIdx = 1 To 5
        xSql = xSql & " LEFT JOIN [M_単価時間設定] WK_" & xIdx
        xSql = xSql & " ON WK_0.[企業CD] = WK_" & xIdx & ".[企業CD]"
        xSql = xSql & " AND WK_0.[業態CD] = WK_" & xIdx & ".[業態CD]"
        xSql = xSql & " AND WK_0.[店舗CD] = WK_" & xIdx & ".[店舗CD]"
        xSql = xSql & " AND WK_" & xIdx & ".[適用区分] = ?"
        Call xParameterList.AddNumeric(xIdx, 1, 0)  '適用区分, numeric(1, 0)
    Next

    If aplngKigyoCd_New = aplngOwnerKigyoCd Then
        xSql = xSql & " WHERE ((WK_0.[企業CD] = ? AND WK_0.[店舗CD] = ?)"
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '所属企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)  '所属店舗CD, numeric(4, 0)

        xSql = xSql & " OR (WK_0.企業CD = ? AND WK_0.店舗CD = 0 AND WK_0.業態CD = 0))"
        Call xParameterList.AddNumeric(aplngOwnerKigyoCd, 8, 0)  'FCｵｰﾅｰ企業CD, numeric(8, 0)
        xSql = xSql & " AND WK_0.[適用区分] = 0"
        xSql = xSql & " ORDER BY WK_0.[店舗CD] DESC"
    Else
        xSql = xSql & " WHERE WK_0.[企業CD] = ?"
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '所属企業CD, numeric(8, 0)
        xSql = xSql & " AND WK_0.[店舗CD] IN (0,?)"
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)  '所属店舗CD, numeric(4, 0)
        xSql = xSql & " AND WK_0.[業態CD] IN (0,?)"
        Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0) '所属業態CD, numeric(4, 0)
        xSql = xSql & " AND WK_0.[適用区分] = 0"
        xSql = xSql & " ORDER BY WK_0.[店舗CD] DESC, WK_0.[業態CD] DESC"
    End If



    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, aparrTankaJikanCnt_New, aparrTankaJikanTbl_New, "afGetTankaJikan(default_vbsfunction.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        If aparrTankaJikanTbl_New(1,0) = "店舗単位" And aparrTankaJikanTbl_New(0,0) < apstrGatsudoFrom Then
            xCount = UBound(aparrTankaJikanTbl_New, 1)
            ReDim aparrTankaJikanTbl_Old(xCount,0)
            For xIdx = 0 To xCount - 1
                aparrTankaJikanTbl_Old(xIdx, 0) = aparrTankaJikanTbl_New(xIdx, 0)
            Next
            aparrTankaJikanCnt_Old = aparrTankaJikanCnt_New
            apblnTankaJikanUpdateFlg = False
        End If
    Case SQL_DATA_NONE

    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select    

    xParameterList.Clear()    

    '月度開始設定を取得
    If aparrTankaJikanCnt_Old <> 1 Then
        xSql = ""
        For xIdx2 = 0 To 1
            If xIdx2 = 1 Then
                xSql = xSql & " UNION"
            End If
            xSql = xSql & " SELECT"
            xSql = xSql & xKoumokuSql
            xSql = xSql & " FROM [M_" & cfIIf(xIdx2=1,"履歴_","") & "単価時間設定] WK_0"

            For xIdx = 1 To 5
                xSql = xSql & " LEFT JOIN [M_" & cfIIf(xIdx2=1,"履歴_","") & "単価時間設定] WK_" & xIdx
                xSql = xSql & " ON WK_0.[企業CD] = WK_" & xIdx & ".[企業CD]"
                xSql = xSql & " AND WK_0.[業態CD] = WK_" & xIdx & ".[業態CD]"
                xSql = xSql & " AND WK_0.[店舗CD] = WK_" & xIdx & ".[店舗CD]"
                xSql = xSql & " AND WK_" & xIdx & ".[適用区分] = ?"
                Call xParameterList.AddNumeric(xIdx, 1, 0)  '適用区分, numeric(1, 0)
                xSql = xSql & " AND WK_0.[更新日付] = WK_" & xIdx & ".[更新日付]" 
            Next

            If aplngKigyoCd_Old = aplngOwnerKigyoCd Then
                xSql = xSql & " WHERE ((WK_0.[企業CD] = ? AND WK_0.[店舗CD] = ? AND WK_0.[業態CD] = ?)"
                Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '所属企業CD, numeric(8, 0)
                Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)  '所属店舗CD, numeric(4, 0)
                Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)  '所属業態CD, numeric(4, 0)
                xSql = xSql & " OR (WK_0.企業CD = ? AND WK_0.店舗CD = 0 AND WK_0.業態CD = 0))"
                Call xParameterList.AddNumeric(aplngOwnerKigyoCd, 8, 0)  'FCｵｰﾅｰ企業CD, numeric(8, 0)
            Else
                xSql = xSql & " WHERE WK_0.[企業CD] = ?"
                Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '所属企業CD, numeric(8, 0)
                xSql = xSql & " AND WK_0.[店舗CD] IN (0,?)"
                Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)  '所属店舗CD, numeric(4, 0)
                xSql = xSql & " AND WK_0.[業態CD] IN (0,?)"
                Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0) '所属業態CD, numeric(4, 0)
            End If
            xSql = xSql & " AND WK_0.[適用区分] = 0"
            xSql = xSql & " AND WK_0.[更新日付] < ?" 
            Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)    '対象月度開始日, varchar(10)
            If xIdx2 = 1 Then
                xSql = xSql & " AND WK_0.[変更日付] >= ?" 
                Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)     '対象月度開始日, varchar(10)
            End If
        Next


        xSql = xSql & " ORDER BY WK_0.[店舗CD] DESC, WK_0.[業態CD] DESC, WK_0.[更新日付] ASC"


        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, aparrTankaJikanCnt_Old, aparrTankaJikanTbl_Old, "afGetTankaJikan(default_vbsfunction.asp)", agstrLogName, agblnDebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS

        Case SQL_DATA_NONE
            '時間帯設定が存在しない場合は項目非表示
            If aparrTankaJikanCnt_New = 0 Then
                apblnTankaJikanDispFlg = False
                afGetTankaJikan = True
                Set xParameterList = Nothing        
                Exit Function                

            End If
        Case Else
            'SQL_NG
            aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set xParameterList = Nothing
            Exit Function
        End Select    
    End If

    '月度開始設定もしくは最新設定が存在しない場合、空白を追加
    If aparrTankaJikanCnt_Old = 0 Then
        xCount = UBound(aparrTankaJikanTbl_New,1)
        ReDim aparrTankaJikanTbl_Old(xCount,0)
        For xIdx = 0 To xCount
            aparrTankaJikanTbl_Old(xIdx, 0) = ""
        Next
    ElseIf aparrTankaJikanCnt_New = 0 Then
        xCount = UBound(aparrTankaJikanTbl_Old,1)
        ReDim aparrTankaJikanTbl_New(xCount,0)
        For xIdx = 0 To xCount
            aparrTankaJikanTbl_New(xIdx, 0) = ""
        Next
    End If


    
    If vblnDetailFlg Then
        
        xParameterList.Clear()   


        xSql = ""
        xSql = xSql & " SELECT"
        xSql = xSql & xKoumokuSql
        xSql = xSql & " FROM [M_履歴_単価時間設定] WK_0 WITH(NOLOCK)"

        For xIdx = 1 To 5
            xSql = xSql & " LEFT JOIN [M_履歴_単価時間設定] WK_" & xIdx
            xSql = xSql & " ON WK_0.[企業CD] = WK_" & xIdx & ".[企業CD]"
            xSql = xSql & " AND WK_0.[業態CD] = WK_" & xIdx & ".[業態CD]"
            xSql = xSql & " AND WK_0.[店舗CD] = WK_" & xIdx & ".[店舗CD]"
            xSql = xSql & " AND WK_" & xIdx & ".[適用区分] = ?"
            Call xParameterList.AddNumeric(xIdx, 1, 0)  '適用区分, numeric(1, 0)
            xSql = xSql & " AND WK_0.[更新日付] = WK_" & xIdx & ".[更新日付]" 
        Next

        If aparrTankaJikanTbl_Old(1,0) = "店舗単位" And aparrTankaJikanTbl_New(1,0) = "店舗単位" Then
            '店舗単位のみ
            xSql = xSql & " WHERE WK_0.[企業CD] = ?"
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '所属企業CD, numeric(8, 0)
            xSql = xSql & " AND WK_0.[店舗CD] = ?"
            Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)  '所属店舗CD, numeric(4, 0)
        ElseIf aparrTankaJikanTbl_Old(1,0) = "業態単位" And aparrTankaJikanTbl_New(1,0) = "業態単位" Then
            '業態単位のみ
            xSql = xSql & " WHERE WK_0.[企業CD] = ?"
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '所属企業CD, numeric(8, 0)
            xSql = xSql & " AND WK_0.[業態CD] = ?"
            Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)  '所属業態CD, numeric(4, 0)            
            xSql = xSql & " AND WK_0.[店舗CD] = 0"
        ElseIf aparrTankaJikanTbl_Old(1,0) = "企業単位" And aparrTankaJikanTbl_New(1,0) = "企業単位" Then
            '企業単位のみ
            xSql = xSql & " WHERE WK_0.[企業CD] = ?"
            Call xParameterList.AddNumeric(cfIIf(aplngFcTenpoConfig = 1, aplngOwnerKigyoCd, aplngKigyoCd), 8, 0)  '所属企業CD, numeric(8, 0)
            xSql = xSql & " AND WK_0.[店舗CD] = 0 AND WK_0.[業態CD] = 0"
        Else
            '全ての設定単位
            xSql = xSql & " WHERE ((WK_0.[企業CD] = ? AND WK_0.[店舗CD] IN (0,?) AND WK_0.[業態CD] IN (0,?))"
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '所属企業CD, numeric(8, 0)
            Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)  '所属店舗CD, numeric(4, 0)
            Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0) '所属業態CD, numeric(4, 0)  
            If aplngFcTenpoConfig = 1 Then
                xSql = xSql & " OR (WK_0.[企業CD] = ? AND WK_0.[店舗CD] = 0 AND WK_0.[業態CD] = 0))"
                Call xParameterList.AddNumeric(aplngOwnerKigyoCd, 8, 0)  'FCｵｰﾅｰ企業CD, numeric(8, 0)    
            Else
                xSql = xSql & ")"
            End If
        End If  
        xSql = xSql & " AND WK_0.[適用区分] = 0"
        xSql = xSql & " AND WK_0.[更新日付] >= ?" 
        Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)    '対象月度開始日, varchar(10)
        xSql = xSql & " AND WK_0.[更新日付] < ?" 
        Call xParameterList.AddVarchar(cfFormatDateYMD(DateAdd("D", 1, apstrGatsudoTo)), 10)      '対象月度終了日, varchar(10)
        xSql = xSql & " ORDER BY WK_0.[更新日付] ASC" 
 
        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apMeisaiCnt, apMeisaiTbl, "afGetTankaJikan(default_vbsfunction.asp)", agstrLogName, agblnDebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS

        Case SQL_DATA_NONE
        Case Else
            'SQL_NG
            aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)

            Set xParameterList = Nothing
            Exit Function
        End Select
    End If

    afGetTankaJikan = True

End Function


Function afGetShainInfo(ByVal vblnDetailFlg) 
'************************************************************************
'*  関数名      : Function afGetShain()
'*  機能概要    : 社員マスタの情報を取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xTempCnt
    Dim xTempTbl()
    Dim xKoumokuSql

    afGetShainInfo = False

    Set xParameterList = New ParameterList

    xKoumokuSql = ""
    xKoumokuSql = xKoumokuSql & " WK_店舗.[店舗CD]"
    xKoumokuSql = xKoumokuSql & ",WK_部署.[部署CD]"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [新店舗開始日] = '9999/99/99' THEN '' ELSE [新店舗開始日] END"
    xKoumokuSql = xKoumokuSql & ",[新店舗CD]"
    xKoumokuSql = xKoumokuSql & ",[新部署CD]"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [給与区分] = 0 THEN '月給' WHEN [給与区分] = 1 THEN '日給' ELSE '時給' END"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [給与区分] = 2 THEN STR([基本単価]) ELSE '' END"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [給与区分] = 2 THEN STR([単価1]) ELSE '' END"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [給与区分] = 2 THEN STR([単価2]) ELSE '' END"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [給与区分] = 2 THEN STR([単価3]) ELSE '' END"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [給与区分] = 2 THEN STR([単価4]) ELSE '' END"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [給与区分] = 2 THEN CASE WHEN [単価UP適用区分] = 0 THEN '基本設定に準拠' WHEN [単価UP適用区分] = 1 THEN '単価UP適用' ELSE '単価UP適用しない' END ELSE '' END"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [給与区分] = 1 THEN STR([日給]) ELSE '' END"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [給与区分] = 0 THEN STR([月給]) ELSE '' END"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [新単価開始日] = '9999/99/99' THEN '' ELSE [新単価開始日] END"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [給与区分] = 2 AND [新単価開始日] <> '9999/99/99' THEN STR([新基本単価]) ELSE '' END"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [給与区分] = 2 AND [新単価開始日] <> '9999/99/99' THEN STR([新単価1]) ELSE '' END"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [給与区分] = 2 AND [新単価開始日] <> '9999/99/99' THEN STR([新単価2]) ELSE '' END"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [給与区分] = 2 AND [新単価開始日] <> '9999/99/99' THEN STR([新単価3]) ELSE '' END"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [給与区分] = 2 AND [新単価開始日] <> '9999/99/99' THEN STR([新単価4]) ELSE '' END"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [給与区分] = 2 AND [新単価開始日] <> '9999/99/99' THEN CASE WHEN [新単価UP適用区分] = 0 THEN '基本設定に準拠' WHEN [新単価UP適用区分] = 1 THEN '単価UP適用' ELSE '単価UP適用しない' END ELSE '' END"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [給与区分] = 1 AND [新単価開始日] <> '9999/99/99' THEN STR([新日給]) ELSE '' END"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [給与区分] = 0 AND [新単価開始日] <> '9999/99/99' THEN STR([新月給]) ELSE '' END"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [交通費区分] = 0 THEN '月単位' WHEN [交通費区分] = 1 THEN '日単位' ELSE '日単位（上限有り）' END"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [交通費区分] = 2 AND [交通費上限] <> 0 THEN STR([交通費上限]) ELSE '' END"
    xKoumokuSql = xKoumokuSql & ",STR([交通費])"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [新交通費開始日] = '9999/99/99' THEN '' ELSE [新交通費開始日] END"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [新交通費開始日] <> '9999/99/99' THEN STR([新交通費]) ELSE '' END"
    xKoumokuSql = xKoumokuSql & ",WK_社員.[更新日付]"
    xKoumokuSql = xKoumokuSql & ",WK_店舗.[店舗名称] AS 店舗名称"
    xKoumokuSql = xKoumokuSql & ",WK_部署.[部署名称] AS 部署名称"
    xKoumokuSql = xKoumokuSql & ",WK_新店舗.[店舗名称] AS 新店舗名称"
    xKoumokuSql = xKoumokuSql & ",WK_新部署.[部署名称] AS 新部署名称"
    xKoumokuSql = xKoumokuSql & ",CASE WHEN [社員区分] = 0 THEN '社員' WHEN [社員区分] = 1 THEN 'パート' ELSE 'アルバイト' END"

    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & xKoumokuSql
    xSql = xSql & " FROM [M_社員] WK_社員 WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_店舗] WK_店舗"
    xSql = xSql & " ON WK_社員.[企業CD] = WK_店舗.[企業CD]"
    xSql = xSql & " AND WK_社員.[店舗CD] = WK_店舗.[店舗CD]"
    xSql = xSql & " LEFT JOIN [M_店舗] WK_新店舗"
    xSql = xSql & " ON WK_社員.[企業CD] = WK_新店舗.[企業CD]"
    xSql = xSql & " AND WK_社員.[新店舗CD] = WK_新店舗.[店舗CD]"
    xSql = xSql & " LEFT JOIN [M_部署] WK_部署"
    xSql = xSql & " ON WK_社員.[企業CD] = WK_部署.[企業CD]"
    xSql = xSql & " AND WK_社員.[部署CD] = WK_部署.[部署CD]"
    xSql = xSql & " LEFT JOIN [M_部署] WK_新部署"
    xSql = xSql & " ON WK_社員.[企業CD] = WK_新部署.[企業CD]"
    xSql = xSql & " AND WK_社員.[新部署CD] = WK_新部署.[部署CD]"
    xSql = xSql & " WHERE WK_社員.[企業CD] = ?"
    xSql = xSql & " AND WK_社員.[社員CD] = ?"

    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngStaffCd, 8, 0)  '社員CD, numeric(8, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetShainInfo(default_vbsfunction.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        aplngTenpoCd_New            = CLng(xTempTbl(0,0))
        aplngBushoCd_New            = CLng(xTempTbl(1,0))
        apstrNewTenpoDateFrom_New   = CStr(xTempTbl(2,0))
        aplngNewTenpoCd_New         = CLng(xTempTbl(3,0))
        aplngNewBushoCd_New         = CLng(xTempTbl(4,0))
        aplngSalaryKbn_New          = CStr(xTempTbl(5,0))
        aplngKihonTanka_New         = CStr(xTempTbl(6,0))
        aplngTanka1_New             = CStr(xTempTbl(7,0))
        aplngTanka2_New             = CStr(xTempTbl(8,0))
        aplngTanka3_New             = CStr(xTempTbl(9,0))
        aplngTanka4_New             = CStr(xTempTbl(10,0))
        aplngTankaUpTekiyo_New      = CStr(xTempTbl(11,0))
        aplngNikkyu_New             = CStr(xTempTbl(12,0))
        aplngGekkyu_New             = CStr(xTempTbl(13,0))
        apstrNewTankaDateFrom_New   = CStr(xTempTbl(14,0))
        aplngNewKihonTanka_New      = CStr(xTempTbl(15,0))
        aplngNewTanka1_New          = CStr(xTempTbl(16,0))
        aplngNewTanka2_New          = CStr(xTempTbl(17,0))
        aplngNewTanka3_New          = CStr(xTempTbl(18,0))
        aplngNewTanka4_New          = CStr(xTempTbl(19,0))
        aplngNewTankaUpTekiyo_New   = CStr(xTempTbl(20,0))
        aplngNewNikkyu_New          = CStr(xTempTbl(21,0))
        aplngNewGekkyu_New          = CStr(xTempTbl(22,0))
        aplngKoutsuhiKbn_New        = CStr(xTempTbl(23,0))
        aplngKoutsuhiMax_New        = CStr(xTempTbl(24,0))
        aplngKoutsuhi_New           = CStr(xTempTbl(25,0))
        apstrNewKoutsuhiDateFrom_New= CStr(xTempTbl(26,0))
        aplngNewKoutsuhi_New        = CStr(xTempTbl(27,0))
        apstrUpdateDate_New         = CStr(xTempTbl(28,0))
        apstrTenpoName_New          = CStr(xTempTbl(29,0))
        apstrBushoName_New          = CStr(xTempTbl(30,0))
        apstrNewTenpoName_New       = CStr(cfNullToDefault(xTempTbl(31,0),""))
        apstrNewBushoName_New       = CStr(cfNullToDefault(xTempTbl(32,0),""))
        apstrStaffKbn_New           = CStr(xTempTbl(33,0))
    Case Else
        'SQL_NG & SQL_DATA_NONE
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)

        Set xParameterList = Nothing
        Exit Function
    End Select

    If apstrUpdateDate_New < apstrGatsudoFrom Then
        aplngTenpoCd_Old            = aplngTenpoCd_New            
        aplngBushoCd_Old            = aplngBushoCd_New            
        apstrNewTenpoDateFrom_Old   = apstrNewTenpoDateFrom_New   
        aplngNewTenpoCd_Old         = aplngNewTenpoCd_New         
        aplngNewBushoCd_Old         = aplngNewBushoCd_New         
        aplngSalaryKbn_Old          = aplngSalaryKbn_New          
        aplngKihonTanka_Old         = aplngKihonTanka_New         
        aplngTanka1_Old             = aplngTanka1_New             
        aplngTanka2_Old             = aplngTanka2_New             
        aplngTanka3_Old             = aplngTanka3_New             
        aplngTanka4_Old             = aplngTanka4_New             
        aplngTankaUpTekiyo_Old      = aplngTankaUpTekiyo_New      
        aplngNikkyu_Old             = aplngNikkyu_New             
        aplngGekkyu_Old             = aplngGekkyu_New             
        apstrNewTankaDateFrom_Old   = apstrNewTankaDateFrom_New   
        aplngNewKihonTanka_Old      = aplngNewKihonTanka_New      
        aplngNewTanka1_Old          = aplngNewTanka1_New          
        aplngNewTanka2_Old          = aplngNewTanka2_New          
        aplngNewTanka3_Old          = aplngNewTanka3_New          
        aplngNewTanka4_Old          = aplngNewTanka4_New          
        aplngNewTankaUpTekiyo_Old   = aplngNewTankaUpTekiyo_New   
        aplngNewNikkyu_Old          = aplngNewNikkyu_New          
        aplngNewGekkyu_Old          = aplngNewGekkyu_New          
        aplngKoutsuhiKbn_Old        = aplngKoutsuhiKbn_New        
        aplngKoutsuhiMax_Old        = aplngKoutsuhiMax_New        
        aplngKoutsuhi_Old           = aplngKoutsuhi_New           
        apstrNewKoutsuhiDateFrom_Old= apstrNewKoutsuhiDateFrom_New
        aplngNewKoutsuhi_Old        = aplngNewKoutsuhi_New        
        apstrUpdateDate_Old         = apstrUpdateDate_New    
        apstrTenpoName_Old          = apstrTenpoName_New
        apstrBushoName_Old          = apstrBushoName_New
        apstrNewTenpoName_Old       = apstrNewTenpoName_New
        apstrNewBushoName_Old       = apstrNewBushoName_New
        apstrStaffKbn_Old           = apstrStaffKbn_New
        afGetShainInfo = True
        apblnStaffKihonUpdateFlg = False
        Set xParameterList = Nothing
        Exit Function
    End If

    xParameterList.Clear()

    '月度開始時点の情報取得
    xSql = ""
    xSql = xSql & " SELECT TOP 1"
    xSql = xSql & xKoumokuSql
    xSql = xSql & " FROM [M_履歴_社員] WK_社員 WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_店舗] WK_店舗"
    xSql = xSql & " ON WK_社員.[企業CD] = WK_店舗.[企業CD]"
    xSql = xSql & " AND WK_社員.[店舗CD] = WK_店舗.[店舗CD]"
    xSql = xSql & " LEFT JOIN [M_店舗] WK_新店舗"
    xSql = xSql & " ON WK_社員.[企業CD] = WK_新店舗.[企業CD]"
    xSql = xSql & " AND WK_社員.[新店舗CD] = WK_新店舗.[店舗CD]"
    xSql = xSql & " LEFT JOIN [M_部署] WK_部署"
    xSql = xSql & " ON WK_社員.[企業CD] = WK_部署.[企業CD]"
    xSql = xSql & " AND WK_社員.[部署CD] = WK_部署.[部署CD]"
    xSql = xSql & " LEFT JOIN [M_部署] WK_新部署"
    xSql = xSql & " ON WK_社員.[企業CD] = WK_新部署.[企業CD]"
    xSql = xSql & " AND WK_社員.[新部署CD] = WK_新部署.[部署CD]"
    xSql = xSql & " WHERE WK_社員.[企業CD] = ?"
    xSql = xSql & " AND WK_社員.[社員CD] = ?"
    xSql = xSql & " AND WK_社員.[変更日付] >= ?"
    xSql = xSql & " AND WK_社員.[更新日付] < ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngStaffCd, 8, 0)  '社員CD, numeric(8, 0)    
    Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)  '変更日付, varchar(10)
    Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)  '更新日付, varchar(10)

    xSql = xSql & " ORDER BY [変更日付] ASC"

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetShainInfo(default_vbsfunction.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        aplngTenpoCd_Old            = CLng(xTempTbl(0,0))
        aplngBushoCd_Old            = CLng(xTempTbl(1,0))
        apstrNewTenpoDateFrom_Old   = CStr(xTempTbl(2,0))
        aplngNewTenpoCd_Old         = CLng(xTempTbl(3,0))
        aplngNewBushoCd_Old         = CLng(xTempTbl(4,0))
        aplngSalaryKbn_Old          = CStr(xTempTbl(5,0))
        aplngKihonTanka_Old         = CStr(xTempTbl(6,0))
        aplngTanka1_Old             = CStr(xTempTbl(7,0))
        aplngTanka2_Old             = CStr(xTempTbl(8,0))
        aplngTanka3_Old             = CStr(xTempTbl(9,0))
        aplngTanka4_Old             = CStr(xTempTbl(10,0))
        aplngTankaUpTekiyo_Old      = CStr(xTempTbl(11,0))
        aplngNikkyu_Old             = CStr(xTempTbl(12,0))
        aplngGekkyu_Old             = CStr(xTempTbl(13,0))
        apstrNewTankaDateFrom_Old   = CStr(xTempTbl(14,0))
        aplngNewKihonTanka_Old      = CStr(xTempTbl(15,0))
        aplngNewTanka1_Old          = CStr(xTempTbl(16,0))
        aplngNewTanka2_Old          = CStr(xTempTbl(17,0))
        aplngNewTanka3_Old          = CStr(xTempTbl(18,0))
        aplngNewTanka4_Old          = CStr(xTempTbl(19,0))
        aplngNewTankaUpTekiyo_Old   = CStr(xTempTbl(20,0))
        aplngNewNikkyu_Old          = CStr(xTempTbl(21,0))
        aplngNewGekkyu_Old          = CStr(xTempTbl(22,0))
        aplngKoutsuhiKbn_Old        = CStr(xTempTbl(23,0))
        aplngKoutsuhiMax_Old        = CStr(xTempTbl(24,0))
        aplngKoutsuhi_Old           = CStr(xTempTbl(25,0))
        apstrNewKoutsuhiDateFrom_Old= CStr(xTempTbl(26,0))
        aplngNewKoutsuhi_Old        = CStr(xTempTbl(27,0))
        apstrUpdateDate_Old         = CStr(xTempTbl(28,0))
        apstrTenpoName_Old          = CStr(xTempTbl(29,0))
        apstrBushoName_Old          = CStr(xTempTbl(30,0))
        apstrNewTenpoName_Old       = CStr(cfNullToDefault(xTempTbl(31,0),""))
        apstrNewBushoName_Old       = CStr(cfNullToDefault(xTempTbl(32,0),""))
        apstrStaffKbn_Old           = CStr(xTempTbl(33,0))
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG 
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)

        Set xParameterList = Nothing
        Exit Function
    End Select

    If vblnDetailFlg Then
        xParameterList.Clear()
        xSql = ""
        xSql = xSql & " SELECT"
        xSql = xSql & xKoumokuSql
        xSql = xSql & " FROM [M_履歴_社員] WK_社員 WITH(NOLOCK)"
        xSql = xSql & " LEFT JOIN [M_店舗] WK_店舗"
        xSql = xSql & " ON WK_社員.[企業CD] = WK_店舗.[企業CD]"
        xSql = xSql & " AND WK_社員.[店舗CD] = WK_店舗.[店舗CD]"
        xSql = xSql & " LEFT JOIN [M_店舗] WK_新店舗"
        xSql = xSql & " ON WK_社員.[企業CD] = WK_新店舗.[企業CD]"
        xSql = xSql & " AND WK_社員.[新店舗CD] = WK_新店舗.[店舗CD]"
        xSql = xSql & " LEFT JOIN [M_部署] WK_部署"
        xSql = xSql & " ON WK_社員.[企業CD] = WK_部署.[企業CD]"
        xSql = xSql & " AND WK_社員.[部署CD] = WK_部署.[部署CD]"
        xSql = xSql & " LEFT JOIN [M_部署] WK_新部署"
        xSql = xSql & " ON WK_社員.[企業CD] = WK_新部署.[企業CD]"
        xSql = xSql & " AND WK_社員.[新部署CD] = WK_新部署.[部署CD]"
        xSql = xSql & " WHERE WK_社員.[企業CD] = ?"
        xSql = xSql & " AND WK_社員.[社員CD] = ?"
        xSql = xSql & " AND WK_社員.[更新日付] >= ?"
        xSql = xSql & " AND WK_社員.[更新日付] < ?"
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(aplngStaffCd, 8, 0)  '社員CD, numeric(8, 0)    
        Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)  '変更日付, varchar(10)
        Call xParameterList.AddVarchar(cfFormatDateYMD(DateAdd("D", 1, apstrGatsudoTo)), 10)  '変更日付, varchar(10)  

        xSql = xSql & " ORDER BY WK_社員.[更新日付] ASC"

        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apMeisaiCnt, apMeisaiTbl, "afGetShainInfo(default_vbsfunction.asp)", agstrLogName, agblnDebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS

        Case SQL_DATA_NONE
        Case Else
            'SQL_NG 
            aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)

            Set xParameterList = Nothing
            Exit Function
        End Select

    End If

    Set xParameterList = Nothing

    afGetShainInfo = True

End Function


Function afGetKoutsuhi(ByVal vblnDetailFlg)
'************************************************************************
'*  関数名      : Function afGetKoutsuhi()
'*  機能概要    : 応援交通費の情報を取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xSubSql
    Dim xParameterList
    Dim xResultCode
    Dim xIdx


    afGetKoutsuhi = False
    
    apblnOuenKoutsuhiUpdateFlg = False

    Set xParameterList = New ParameterList

    xSubSql = ""
    xSubSql = xSubSql & " SELECT DISTINCT"
    xSubSql = xSubSql & " [企業CD]"
    xSubSql = xSubSql & ",[応援先店舗CD]"
    xSubSql = xSubSql & " FROM [M_従業員別応援先店舗]"
    xSubSql = xSubSql & " WHERE [企業CD] = ?"
    xSubSql = xSubSql & " AND [社員CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngStaffCd, 8, 0)  '社員CD, numeric(8, 0)    
    xSubSql = xSubSql & " UNION "
    xSubSql = xSubSql & " SELECT DISTINCT"
    xSubSql = xSubSql & " [企業CD]"
    xSubSql = xSubSql & ",[応援先店舗CD]"
    xSubSql = xSubSql & " FROM [M_履歴_従業員別応援先店舗]"
    xSubSql = xSubSql & " WHERE [企業CD] = ?"
    xSubSql = xSubSql & " AND [社員CD] = ?"
    xSubSql = xSubSql & " AND [変更日付] >= ?"
    xSubSql = xSubSql & " AND [更新日付] < ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngStaffCd, 8, 0)  '社員CD, numeric(8, 0)  
    Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)  '変更日付, varchar(10)
    Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)  '更新日付, varchar(10)
    If vblnDetailFlg Then
        xSubSql = xSubSql & " UNION "
        xSubSql = xSubSql & " SELECT DISTINCT"
        xSubSql = xSubSql & " [企業CD]"
        xSubSql = xSubSql & ",[応援先店舗CD]"
        xSubSql = xSubSql & " FROM [M_履歴_従業員別応援先店舗]"
        xSubSql = xSubSql & " WHERE [企業CD] = ?"
        xSubSql = xSubSql & " AND [社員CD] = ?"
        xSubSql = xSubSql & " AND [更新日付] >= ?"
        xSubSql = xSubSql & " AND [更新日付] < ?"    
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(aplngStaffCd, 8, 0)  '社員CD, numeric(8, 0)  
        Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)  '更新日付, varchar(10)
        Call xParameterList.AddVarchar(cfFormatDateYMD(DateAdd("D", 1, apstrGatsudoTo)), 10)  '更新日付, varchar(10)  
    End If


    xSql = ""
    xSql = xSql & " SELECT"
    '最新設定
    xSql = xSql & " ISNULL(WK_従業員別応援先店舗.[応援先店舗CD], '')"
    xSql = xSql & ",ISNULL(LTRIM(STR(WK_応援先店舗_最新設定.[応援交通費])),'')"
    xSql = xSql & ",ISNULL(CASE WHEN WK_応援先店舗_最新設定.[交通費支払元] = 0 THEN '（応援元）' WHEN WK_応援先店舗_最新設定.[交通費支払元] = 1 THEN '（応援先）' END,'')"
    xSql = xSql & ",ISNULL(WK_店舗.[店舗名称], '')"
    xSql = xSql & ",ISNULL(WK_応援先店舗_最新設定.[更新日付],'')"
    '月度開始時設定
    xSql = xSql & ",ISNULL(WK_従業員別応援先店舗.[応援先店舗CD], '')"
    xSql = xSql & ",ISNULL(LTRIM(STR(WK_応援先店舗_月度開始設定.[応援交通費])),'')"
    xSql = xSql & ",ISNULL(CASE WHEN WK_応援先店舗_月度開始設定.[交通費支払元] = 0 THEN '（応援元）' WHEN WK_応援先店舗_月度開始設定.[交通費支払元] = 1 THEN '（応援先）' END,'')"
    xSql = xSql & ",ISNULL(WK_店舗.[店舗名称], '')"
    xSql = xSql & ",ISNULL(WK_応援先店舗_月度開始設定.[更新日付],'')"
    xSql = xSql & " FROM (" & xSubSql & ") WK_従業員別応援先店舗"
    xSql = xSql & " LEFT JOIN [M_従業員別応援先店舗] WK_応援先店舗_最新設定"
    xSql = xSql & " ON  WK_従業員別応援先店舗.[企業CD] = WK_応援先店舗_最新設定.[企業CD]"
    xSql = xSql & " AND WK_従業員別応援先店舗.[応援先店舗CD] = WK_応援先店舗_最新設定.[応援先店舗CD]"
    xSql = xSql & " AND WK_応援先店舗_最新設定.[社員CD] = ?"
    Call xParameterList.AddNumeric(aplngStaffCd, 8, 0)  '社員CD, numeric(8, 0) 
    xSql = xSql & " LEFT JOIN [M_履歴_従業員別応援先店舗] WK_応援先店舗_月度開始設定"
    xSql = xSql & " ON  WK_従業員別応援先店舗.[企業CD] = WK_応援先店舗_月度開始設定.[企業CD]"
    xSql = xSql & " AND WK_従業員別応援先店舗.[応援先店舗CD] = WK_応援先店舗_月度開始設定.[応援先店舗CD]"
    xSql = xSql & " AND WK_応援先店舗_月度開始設定.[社員CD] = ?"
    xSql = xSql & " AND WK_応援先店舗_月度開始設定.[変更日付] >= ?"
    xSql = xSql & " AND WK_応援先店舗_月度開始設定.[更新日付] < ?"
    Call xParameterList.AddNumeric(aplngStaffCd, 8, 0)  '社員CD, numeric(8, 0) 
    Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)  '変更日付, varchar(10)
    Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)  '更新日付, varchar(10)
    xSql = xSql & " LEFT JOIN [M_店舗] WK_店舗"
    xSql = xSql & " ON WK_従業員別応援先店舗.[企業CD] = WK_店舗.[企業CD]"
    xSql = xSql & " AND WK_従業員別応援先店舗.[応援先店舗CD] = WK_店舗.[店舗CD]"

    xSql = xSql & " ORDER BY WK_従業員別応援先店舗.[応援先店舗CD]"
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apMeisaiKoutsuhiCnt, apMeisaiKoutsuhiTbl, "afGetKoutsuhi(default_vbsfunction.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
         apblnOuenKoutsuhiDispFlg = True
        For xIdx = 0 To apMeisaiKoutsuhiCnt - 1
            '月度開始日の設定が最新と同じかどうか
            If CStr(apMeisaiKoutsuhiTbl(4,xIdx)) <> "" And CStr(apMeisaiKoutsuhiTbl(4,xIdx)) < apstrGatsudoFrom Then
                apMeisaiKoutsuhiTbl(6,xIdx) = apMeisaiKoutsuhiTbl(1,xIdx)
                apMeisaiKoutsuhiTbl(7,xIdx) = apMeisaiKoutsuhiTbl(2,xIdx)
            End If
            '月度開始時と最新設定に違いがある場合、詳細履歴確認ボタンを表示
            If apMeisaiKoutsuhiTbl(1,xIdx) <> apMeisaiKoutsuhiTbl(6,xIdx) Or apMeisaiKoutsuhiTbl(2,xIdx) <> apMeisaiKoutsuhiTbl(7,xIdx) Then
                apblnOuenKoutsuhiUpdateFlg = True
            End If

        Next
    Case SQL_DATA_NONE
        Exit Function
    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)

        Set xParameterList = Nothing
        Exit Function
    End Select


    If vblnDetailFlg Then

        xParameterList.Clear()

        xSql = ""
        xSql = xSql & " SELECT"
        xSql = xSql & " WK_従業員別応援先店舗.[企業CD]"
        xSql = xSql & ",ISNULL(WK_従業員別応援先店舗.[応援先店舗CD], '')"
        xSql = xSql & ",ISNULL(LTRIM(STR(WK_応援先店舗_履歴.[応援交通費])),'')"
        xSql = xSql & ",ISNULL(CASE WHEN WK_応援先店舗_履歴.[交通費支払元] = 0 THEN '（応援元）' WHEN WK_応援先店舗_履歴.[交通費支払元] = 1 THEN '（応援先）' END,'')"
        xSql = xSql & ",ISNULL(WK_店舗.[店舗名称], '')"
        xSql = xSql & ",ISNULL(WK_応援先店舗_履歴.[更新日付],'')"
        xSql = xSql & " FROM (" & xSubSql & ") WK_従業員別応援先店舗"
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(aplngStaffCd, 8, 0)  '社員CD, numeric(8, 0)  
      
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(aplngStaffCd, 8, 0)  '社員CD, numeric(8, 0)  
        Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)  '変更日付, varchar(10)
        Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)  '更新日付, varchar(10)

        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(aplngStaffCd, 8, 0)  '社員CD, numeric(8, 0)  
        Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)  '更新日付, varchar(10)
        Call xParameterList.AddVarchar(cfFormatDateYMD(DateAdd("D", 1, apstrGatsudoTo)), 10)  '更新日付, varchar(10)  
        xSql = xSql & " LEFT JOIN [M_履歴_従業員別応援先店舗] WK_応援先店舗_履歴"
        xSql = xSql & " ON  WK_従業員別応援先店舗.[企業CD] = WK_応援先店舗_履歴.[企業CD]"
        xSql = xSql & " AND WK_従業員別応援先店舗.[応援先店舗CD] = WK_応援先店舗_履歴.[応援先店舗CD]"
        xSql = xSql & " AND WK_応援先店舗_履歴.[社員CD] = ?"
        xSql = xSql & " AND [更新日付] >= ?"
        xSql = xSql & " AND [更新日付] < ?"    
        Call xParameterList.AddNumeric(aplngStaffCd, 8, 0)  '社員CD, numeric(8, 0) 
        Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)  '変更日付, varchar(10)
        Call xParameterList.AddVarchar(cfFormatDateYMD(DateAdd("D", 1, apstrGatsudoTo)), 10)  '更新日付, varchar(10)
        xSql = xSql & " LEFT JOIN [M_店舗] WK_店舗"
        xSql = xSql & " ON WK_従業員別応援先店舗.[企業CD] = WK_店舗.[企業CD]"
        xSql = xSql & " AND WK_従業員別応援先店舗.[応援先店舗CD] = WK_店舗.[店舗CD]"
        xSql = xSql & " WHERE WK_応援先店舗_履歴.[更新日付] <> ''"
        xSql = xSql & " ORDER BY WK_応援先店舗_履歴.[更新日付]"

        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apMeisaiCnt, apMeisaiTbl, "afGetKoutsuhi(default_vbsfunction.asp)", agstrLogName, agblnDebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
            apblnOuenKoutsuhiDispFlg = True
        Case SQL_DATA_NONE
        Case Else
            'SQL_NG
            aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set xParameterList = Nothing
            Exit Function
        End Select


            
    End If


    Set xParameterList = Nothing

    afGetKoutsuhi = True

End Function

Function afFormatCommaNumber(ByVal vcurValue, ByVal vintShosuKeta)
'************************************************************************
'*  関数名      : Function afFormatCommaNumber()
'*  機能概要    : 数値のカンマ区切りフォーマット処理
'*  引数        : ByVal vcurValue : 数値
'*              : ByVal vintShosuKeta : 小数部桁数
'*  戻り値      : 数値のカンマ区切りフォーマット済み文字列
'*  更新履歴    : Rev 15.3.4   新規作成 by 末永
'************************************************************************
Const X_CON_SHOW_ZERO   = -1    '-1:小数点の左側のゼロを表示する
Const X_CON_USE_MINUS   =  0    '0:マイナスの数をかっこで囲まない
Const X_CON_USE_COMMA   = -1    '-1:カンマで桁区切り
    If vcurValue = "" Then
        afFormatCommaNumber = ""
    Else
        afFormatCommaNumber = FormatNumber(vcurValue, vintShosuKeta, X_CON_SHOW_ZERO, X_CON_USE_MINUS, X_CON_USE_COMMA)
    End If
End Function


Sub asMeisaiKoumokuHtml(vTitle, vOldData, vNewData, vTitleSpan)
'************************************************************************
'*  関数名      : Sub asMeisaiKoumokuHtml()
'*  機能概要    : マスタ変更履歴レイヤの明細項目HTMLを出力する
'*  引数        : vTitle:項目名
'*              : vOldData:月度開始時データ
'*              : vNewData:最新データ
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
<tr>
    <% Call asMeisaiKoumokuHtml_Sub(vTitle, vOldData, vNewData, vTitleSpan) %>
</tr>
<%
End Sub

Sub asMeisaiKoumokuHtml_Sub(vTitle, vOldData, vNewData, vTitleSpan)
'************************************************************************
'*  関数名      : Sub asMeisaiKoumokuHtml_Sub()
'*  機能概要    : マスタ変更履歴レイヤの明細項目HTMLを出力する
'*  引数        : vTitle:項目名
'*              : vOldData:月度開始時データ
'*              : vNewData:最新データ
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xSame
    Dim xDif
    xSame = "cell_field_layer_same"
    xDif = "cell_field_layer_different"
%>
    <td class="cell_field_layer" colspan="<% cwStr(vTitleSpan) %>" nowrap>
        <% cwStr(vTitle) %>
    </td>
    <td class="<% cwStr(cfIIf(vOldData=vNewData,xSame,xDif)) %>" nowrap>
        <% 
        cwStr(vOldData)
        %>
    </td>
    <td class="<% cwStr(cfIIf(vOldData=vNewData,xSame,xDif)) %>" nowrap>
        <% 
        cwStr(vNewData)
        %>
    </td>
<%

End Sub

Function afGetSelTenpoIndex(xintMode, xstrLogonKigyoCd, xstrLogonTenpoCd, xstrLogonUserId, xstrSelKigyoCd)
'************************************************************************
'*  関数名		: Function afGetSelTenpoIndex()
'*  機能概要	: ログオン店舗のインデックスを取得
'*  引数		: xintMode	       : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*				: xstrLogonKigyoCd : ログオン企業CD
'*				: xstrLogonTenpoCd : ログオン店舗CD
'*				: xstrLogonUserId  : ログオンユーザID
'*				: xstrSelKigyoCd   : 選択企業CD
'*  戻り値		: ログオン店舗のインデックス
'*  備考		: 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
    Dim xParameterList
    Dim xResultCode
	
	afGetSelTenpoIndex = False
	
    Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT 表示順"
	xSql = xSql & "  FROM " & cfGetTargetMasterTableName_Param(xintMode) & " WK_TBL"
	xSql = xSql & " WHERE WK_TBL.ﾛｸﾞｵﾝ企業CD = ?"
    Call xParameterList.AddNumeric(xstrLogonKigyoCd, 8, 0)  '企業CD, numeric(8, 0)
	If xintMode = 3 Then
		xSql = xSql & "   AND WK_TBL.ﾛｸﾞｵﾝﾕｰｻﾞID = '" & xstrLogonUserId & "'"
        Call xParameterList.AddVarchar(xstrLogonUserId, 8)  'ﾛｸﾞｲﾝﾕｰｻﾞID, varchar(8)
	End If
	xSql = xSql & "   AND WK_TBL.表示企業CD = ?"
	xSql = xSql & "   AND WK_TBL.表示店舗CD = ?"
    Call xParameterList.AddNumeric(xstrSelKigyoCd, 8, 0)  '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(xstrLogonTenpoCd, 4, 0)  '店舗CD, numeric(8, 0)
	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetSelTenpoIndex(kensaku_vbs.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apstrTenpoIndex = Trim(CStr(xTempTbl(0,0)))
        afGetSelTenpoIndex = True
    Case Else
        'SQL_NG
        aplngErrorCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)

        Set xParameterList = Nothing
        Exit Function
    End Select

	
End Function

%>

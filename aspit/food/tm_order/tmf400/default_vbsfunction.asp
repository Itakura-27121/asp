<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 16.3.17  基点日の取得処理を省略 by 森川
'*              : Rev 16.5.9   センターフィー設定の項目追加と全企業オープン（No.15_086 仕入データアップロード） by 高木
'*              : Rev 17.3.23  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*              : Rev 18.11.21 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev 18.11.21 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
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
        xMessage = Replace(MSG_INF005, "{0}", "仕入先")
    Case 104
        xMessage = Replace(MSG_INF005, "{0}", "銀行")
	Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
		xMessage = MSG_ERR001
	Case G_CON_RESULT_CODE_NG
		xMessage = MSG_ERR057
    Case P_CON_RESULT_CODE_LINKAGE_DATA_NONE_ROUTE_CODE
        xMessage = "承認ルート設定にて関連付けされていない承認ルートCDが選択されています。"
    Case Else
        xMessage = MSG_ERR001
    End Select
    
    afGetMessage = xMessage
    
End Function

Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'************************************************************************
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub

Function afGetKessanDayGatsudoFlg(ByVal vlngKigyoCd, ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByVal vlngKigyoCd    : 企業CD(OUT)
'*              : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ※Rev 16.3.17 基点日の取得が不要のため、この関数は呼ばれない
'*              : ※Rev 16.5.9  部門基点日の取得で使用する
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev 16.3.17  基点日の取得処理を省略 by 森川
'*              : Rev 16.5.9   センターフィー設定の項目追加と全企業オープン（No.15_086 仕入データアップロード） by 高木
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode
    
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
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, 0, "0", xParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " WHERE WK_店舗.企業CD = [M_企業].[企業CD]"
        xSql = xSql & ")"
        xSql = xSql & " ORDER BY [M_企業].[企業CD]"
    End If

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rintKessanDay     = CInt(xTempTbl(0,0))
        rintGatsudoFlg    = CInt(xTempTbl(1,0))
        afGetKessanDayGatsudoFlg = True
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(default_vbsfunction.asp):SQL_DATA_NONE", xSql, xParameterList)
        apintErrorCode = 101
    Case Else
        'SQL_NG
        apintErrorCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

    Set xParameterList = Nothing
    
End Function

Function afIsExistGinko()
'************************************************************************
'*  関数名      : Function afIsExistGinko
'*  機能概要    : M_銀行とM_銀行支店の存在可否を判断
'*  引数        : 無し
'*  戻り値      : True:存在する False:存在しない
'*  備考        :
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode
    
    afIsExistGinko = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT TOP 1 * "
    xSql = xSql & " FROM [M_銀行] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_銀行支店] WITH(NOLOCK)"
    xSql = xSql & " ON [M_銀行].[銀行CD] = [M_銀行支店].[銀行CD] "
    
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afGetKessanDayGatsudoFlg(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afIsExistGinko = True
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(default_vbsfunction.asp):SQL_DATA_NONE", xSql, xParameterList)
        apintErrorCode = 104
    Case Else
        'SQL_NG
        apintErrorCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

    Set xParameterList = Nothing

End Function

Function afIsExistFTPKigyoKanriNew()
'************************************************************************
'*  関数名      : Function afIsExistFTPKigyoKanriNew
'*  機能概要    : M_FTP企業管理_新の存在可否を判断
'*  引数        : 無し
'*  戻り値      : True:存在する False:存在しない
'*  備考        :
'*  更新履歴    : Rev 23.4.17   新規作成 by 徳永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode
    
    afIsExistFTPKigyoKanriNew = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT TOP 1 * "
    xSql = xSql & " FROM [M_FTP企業管理_新] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_FTP企業管理_新].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8,0) '企業CD, numeric(8, 0)
    
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afIsExistFTPKigyoKanriNew(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afIsExistFTPKigyoKanriNew = True
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afIsExistFTPKigyoKanriNew(default_vbsfunction.asp):SQL_DATA_NONE", xSql, xParameterList)
        apintErrorCode = 104
    Case Else
        'SQL_NG
        apintErrorCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

    Set xParameterList = Nothing

End Function

Function afIsExistTorihikiSetteiNkaUseKubun()
'************************************************************************
'*  関数名      : Function afIsExistTorihikiSetteiNka
'*  機能概要    : M_取引設定.N値使用区分=1の存在可否を判断
'*  引数        : 無し
'*  戻り値      : True:存在する False:存在しない
'*  備考        :
'*  更新履歴    : Rev 23.4.18   新規作成 by 徳永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode
    
    afIsExistTorihikiSetteiNkaUseKubun = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT TOP 1 * "
    xSql = xSql & " FROM [M_取引設定] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_取引設定].[企業CD] = ?"
    xSql = xSql & " AND [M_取引設定].[仕入先CD] = ?"
    xSql = xSql & " AND [M_取引設定].[N価使用区分] = 1"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8,0) '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngShiiresakiCode, 8,0) '仕入先CD, numeric(8, 0)

    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afIsExistTorihikiSetteiNka(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afIsExistTorihikiSetteiNkaUseKubun = True
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afIsExistTorihikiSetteiNka(default_vbsfunction.asp):SQL_DATA_NONE", xSql, xParameterList)
        apintErrorCode = 104
    Case Else
        'SQL_NG
        apintErrorCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

    Set xParameterList = Nothing

End Function

Function afIsExistGinko()
'************************************************************************
'*  関数名      : Function afIsExistGinko
'*  機能概要    : M_銀行とM_銀行支店の存在可否を判断
'*  引数        : 無し
'*  戻り値      : True:存在する False:存在しない
'*  備考        :
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode
    
    afIsExistGinko = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT TOP 1 * "
    xSql = xSql & " FROM [M_銀行] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_銀行支店] WITH(NOLOCK)"
    xSql = xSql & " ON [M_銀行].[銀行CD] = [M_銀行支店].[銀行CD] "
    
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afGetKessanDayGatsudoFlg(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afIsExistGinko = True
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(default_vbsfunction.asp):SQL_DATA_NONE", xSql, xParameterList)
        apintErrorCode = 104
    Case Else
        'SQL_NG
        apintErrorCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

    Set xParameterList = Nothing

End Function

Function afGetTenpoList()
'************************************************************************
'*  関数名      : Function afGetTenpoList
'*  機能概要    : M_店舗のリスト取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 15.7.13   新規作成 by 藤本
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afGetTenpoList = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT [店舗CD],[店舗名称] "
    xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_店舗].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8,0)   '企業CD, numeric(8, 0)
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, aplngTenpoCnt, aparrTenpoTbl, "afGetTenpoList(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetTenpoList = True
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetTenpoList(default_vbsfunction.asp):SQL_DATA_NONE", xSql, xParameterList)
        apintResultCode = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG) 
    End Select

    Set xParameterList = Nothing

End Function


Sub asCenterFeeFlgValueSetting()
'************************************************************************
'*  関数名      : Function asCenterFeeFlgValueSetting
'*  機能概要    : ログイン企業がｾﾝﾀｰﾌｨｰ企業かどうか判別するﾌﾗｸﾞの設定
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 15.7.13   新規作成 by 藤本
'************************************************************************
    Dim xIdx
    if P_CON_CENTER_FEE_TAISHO_KIGYO_CSV = "" Then
        apblnCenterFeeKigyo = True
    Else
        For xIdx = 0 to UBound(Split(P_CON_CENTER_FEE_TAISHO_KIGYO_CSV,","))
            If CDbl(Replace(Split(P_CON_CENTER_FEE_TAISHO_KIGYO_CSV,",")(xIdx)," ","")) = aplngLogonKigyoCd Then
                apblnCenterFeeKigyo = True
            End If
        Next
    End If
End Sub
%>

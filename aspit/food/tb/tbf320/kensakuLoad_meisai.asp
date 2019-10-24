<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tbf320/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'*              : Rev 16.4.5  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    aplngFcMode                 = apRequestDataMap.GetLng("idSelect_Common_Mode", G_CON_FC_MODE_NORMAL)
    aplngStaffKbn               = apRequestDataMap.GetLng("rdoStaffKbn",0)
    apstrGatsudo                = Left(CDate(apRequestDataMap.GetInt("dateGatsudo_Y", 0) & "/" & apRequestDataMap.GetInt("dateGatsudo_M", 0)),7)
    aplngKessanDay              = apRequestDataMap.GetStr(cfIIf(aplngStaffKbn=P_CON_KBN_STAFF_SHAIN,"idShimebi_Shain","idShimebi_PA"))
    aplngGatsudoFlg             = apRequestDataMap.GetStr(cfIIf(aplngStaffKbn=P_CON_KBN_STAFF_SHAIN,"idGatsudoFlg_Shain","idGatsudoFlg_PA"))
    aplngShimebi_Shain          = apRequestDataMap.GetStr("idShimebi_Shain")
    aplngGatsudoFlg_Shain       = apRequestDataMap.GetStr("idGatsudoFlg_Shain")
    aplngShimebi_PA             = apRequestDataMap.GetStr("idShimebi_PA")
    aplngGatsudoFlg_PA          = apRequestDataMap.GetStr("idGatsudoFlg_PA")
    aplngSelKigyoCd             = apRequestDataMap.GetLng("lngKigyo",aplngLogonKigyoCd)
    apstrSelTenpoCdCsv          = apRequestDataMap.GetStr("lngTenpo")
    apstrSelBushoCdCsv          = apRequestDataMap.GetStr("lngBusho")
    aplngSelTenpoCdList         = Split(apstrSelTenpoCdCsv, ",")
    aplngSelBushoCdList         = Split(apstrSelBushoCdCsv, ",")
    apstrKigyoName              = apRequestDataMap.GetStr("idSelectKigyoName")
    apstrTenpoName              = cfIIf(apblnIsTenpo, cfTryCStr(Trim(Session("wk_BrcName"))), apRequestDataMap.GetStr("idSelectTenpoName"))
    apstrBushoName              = apRequestDataMap.GetStr("idSelectBushoName")
    aplngStaffCd                = apRequestDataMap.GetLng("lngStaffCode",0)
    aplngSortKbn                = apRequestDataMap.GetLng("rdoSortKbn",0)

    aplngDisplayCount           = apRequestDataMap.GetInt("lngDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apblnIsError                = apRequestDataMap.GetBool("blnIsError")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    aplngCurrentPage            = apRequestDataMap.GetInt("lngCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    If apstrSourceId = "" Then
        Call csCollectOperationLog("検索実行")
        'データ取得時アクセスログの出力
        Call csWriteAccessLog("違算人件費チェック／再計算")
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_MeisaiSearch()
        If apstrSourceId = "" Then
            'データ取得成功時アクセスログの出力
            Call csWriteAccessLogSuccess("違算人件費チェック／再計算")
        End If
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    
    If apblnIsError Then
        'エラー動作の確認
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
    If aplngFcMode = G_CON_FC_MODE_SEE Then
        '勤怠基本マスタ存在チェック
        If aplngGatsudoFlg = "" Then
            aplngResultCode = P_CON_KINTAI_NO_DATA
            Exit Sub
        End If
    End If

    Call csGetGetudo(cfSetDatetime, aplngShimebi_Shain, aplngGatsudoFlg_Shain, apstrGatsudo_Shain)
    Call csGetGetudo(cfSetDatetime, aplngShimebi_PA, aplngGatsudoFlg_PA, apstrGatsudo_PA)
    Call csGetGetudoDate(apstrGatsudo, aplngKessanDay, aplngGatsudoFlg, apstrGatsudoFrom, apstrGatsudoTo)
        
    If apstrSourceId = "" Or apstrSourceId = "imgReDisplay" Then
        '--------------------------------------------------------
        ' 従業員名を取得
        '--------------------------------------------------------
        If Not afGetStaffName() Then
            Exit Sub
        End If

        '--------------------------------------------------------
        ' 月度チェック
        '--------------------------------------------------------
        If Not afCheckGatsudo() Then
            Exit Sub
        End If

        '--------------------------------------------------------
        ' ワークテーブル内のデータ事前削除
        '--------------------------------------------------------
        If Not afDeleteWork_MeisaiSearch() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
        ' 検索結果を全てワークテーブルに登録
        '--------------------------------------------------------
        If Not afInsertWork_MeisaiSearch() Then
            Exit Sub
        End If
    Else
        '--------------------------------------------------------
        ' 画面の内容をワークテーブルに反映
        '--------------------------------------------------------
        If Not afUpdateWork_Input() Then
            Exit Sub
        End If
    End If
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If
    If apstrSourceId = "" And aplngDataCount = 0 Then
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    
End Sub

Function afGetStaffName()
'************************************************************************
'*  関数名      : Function afGetStaffName
'*  機能概要    : 従業員名を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xTempCnt
    Dim xTempTbl()
    afGetStaffName = False
    If aplngStaffCd = 0 Then
        apstrStaffName = "指定なし"
        afGetStaffName = True
        Exit Function
    End If

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " 氏名"
    xSql = xSql & ",CASE WHEN 社員区分 = 0 THEN 1 ELSE 2 END AS 従業員区分"
    xSql = xSql & " FROM M_社員"
    xSql = xSql & " WHERE 企業CD = ?"
    xSql = xSql & " AND 社員CD = ?"
    If aplngFcMode = G_CON_FC_MODE_NORMAL Then
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ﾛｸﾞｵﾝ企業CD, numeric(8, 0)
    Else
        Call xParameterList.AddNumeric(aplngSelKigyoCd, 8, 0)          '選択企業CD, numeric(8, 0)
    End If
    Call xParameterList.AddNumeric(aplngStaffCd, 8, 0)          '社員CD, numeric(8, 0)
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetStaffName(kensakuLoad_meisai.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apstrStaffName  = "（" & aplngStaffCd & "）" & CStr(xTempTbl(0,0))
        aplngStaffKbn   = CLng(xTempTbl(1,0))
    Case SQL_DATA_NONE
        aplngResultCode = P_CON_RESULT_CODE_NOT_EXIST_STAFF_CODE
        Exit Function
    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)

        Set xParameterList = Nothing
        Exit Function
    End Select

    afGetStaffName = True
End Function

Function afCheckGatsudo()
'************************************************************************
'*  関数名      : Function afCheckGatsudo
'*  機能概要    : 指定従業員の月度チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    
    afCheckGatsudo = False

    Select Case aplngStaffKbn
    Case P_CON_KBN_STAFF_SHAIN
        apstrGatsudoSelectFrom = Left(DateAdd("m", -2, apstrGatsudo_Shain & "/01"), 7)
        apstrGatsudoSelectTo   = apstrGatsudo_Shain
        If apstrGatsudo < apstrGatsudoSelectFrom Or apstrGatsudo > apstrGatsudoSelectTo Then
            aplngResultCode = P_CON_RESULT_CODE_GASUTO_ERROR
            Exit Function
        End If
        aplngKessanDay  = aplngShimebi_Shain
        aplngGatsudoFlg = aplngGatsudoFlg_Shain
        
    Case Else
        apstrGatsudoSelectFrom = Left(DateAdd("m", -2, apstrGatsudo_PA & "/01"), 7)
        apstrGatsudoSelectTo   = apstrGatsudo_PA
        If apstrGatsudo < apstrGatsudoSelectFrom Or apstrGatsudo > apstrGatsudoSelectTo Then
            aplngResultCode = P_CON_RESULT_CODE_GASUTO_ERROR
            Exit Function
        End If
        aplngKessanDay  = aplngShimebi_PA
        aplngGatsudoFlg = aplngGatsudoFlg_PA
        
    End Select


    afCheckGatsudo = True

End Function

Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xTempCnt
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WTB_違算人件費再計算対象] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afDeleteWork_MeisaiSearch(kensakuLoad_meisai.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afDeleteWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        afDeleteWork_MeisaiSearch = False
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select
    Set xParameterList = Nothing
    
End Function


Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xTempCnt
    Dim xArray
    Dim xIdx
    
    afInsertWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WTB_違算人件費再計算対象] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[表示順]"
    xSql = xSql & ",[対象月度]"
    xSql = xSql & ",[対象期間_開始]"
    xSql = xSql & ",[対象期間_終了]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業名称]"
    xSql = xSql & ",[社員CD]"
    xSql = xSql & ",[社員区分]"
    xSql = xSql & ",[氏名]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & ",[部署CD]"
    xSql = xSql & ",[部署名称]"
    xSql = xSql & ",[FCｵｰﾅｰ企業CD]"
    xSql = xSql & ",[マスタ変更有無フラグ_勤怠基本]"
    xSql = xSql & ",[マスタ変更有無フラグ_従業員]"
    xSql = xSql & ",[違算有無フラグ_人件費]"
    xSql = xSql & ",[違算有無フラグ_交通費]"
    xSql = xSql & ",[違算有無フラグ_所属]"
    xSql = xSql & ",[再計算最終実行日時]"
    xSql = xSql & ",[選択フラグ]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    If aplngSortKbn = P_CON_SORT_TENPO_BUSHO_STAFF Then
        xSql = xSql & ",ROW_NUMBER() OVER (ORDER BY"
        xSql = xSql & " CASE WHEN [M_社員].[新店舗開始日] <= ? THEN [M_社員].[新店舗CD] ELSE [M_社員].[店舗CD] END"
        Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)            '対象期間_開始, varchar(10)
        xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= ? THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END"
        Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)            '対象期間_開始, varchar(10)s
        xSql = xSql & ",[B_勤怠再計算対象].[社員CD]) AS 表示順"
    Else
        xSql = xSql & ",ROW_NUMBER() OVER (ORDER BY [B_勤怠再計算対象].[社員CD]) AS 表示順"
    End If
    
    xSql = xSql & ",[B_勤怠再計算対象].[対象月度]"
    xSql = xSql & ",? AS 対象期間_開始"
    Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)            '対象期間_開始, varchar(10)
    xSql = xSql & ",? AS 対象期間_終了"
    Call xParameterList.AddVarchar(apstrGatsudoTo, 10)              '対象期間_終了, varchar(10)
    xSql = xSql & ",[B_勤怠再計算対象].[企業CD]"
    xSql = xSql & ",[M_企業].[企業名称]"
    xSql = xSql & ",[B_勤怠再計算対象].[社員CD]"
    xSql = xSql & ",[M_社員].[社員区分]"
    xSql = xSql & ",[M_社員].[氏名]"
    xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= ? THEN [M_社員].[新店舗CD] ELSE [M_社員].[店舗CD] END"
    Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)            '対象期間_開始, varchar(10)
    xSql = xSql & ",[M_店舗].[店舗名称]"
    xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= ? THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END"
    Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)            '対象期間_開始, varchar(10)
    xSql = xSql & ",[M_部署].[部署名称]"
    xSql = xSql & ",[M_店舗].[FCｵｰﾅｰ企業CD]"
    xSql = xSql & ",CASE WHEN MAX([入力元区分] % 10) >= 1 THEN 1 ELSE 0 END AS マスタ変更有無フラグ_勤怠基本"
    xSql = xSql & ",CASE WHEN MAX([入力元区分] / 10) >= 1 THEN 1 ELSE 0 END AS マスタ変更有無フラグ_従業員"
    xSql = xSql & ",CASE WHEN MAX([再計算対象区分] % 10) >= 1 THEN 1 ELSE 0 END AS 違算有無フラグ_人件費"
    xSql = xSql & ",CASE WHEN MAX([再計算対象区分] / 10 % 10) >= 1 THEN 1 ELSE 0 END AS 違算有無フラグ_交通費"
    xSql = xSql & ",CASE WHEN MAX([再計算対象区分] / 100) >= 1 THEN 1 ELSE 0 END AS 違算有無フラグ_所属"
    xSql = xSql & ",IsNull(Max([再計算実施日時]), '') AS 再計算最終実行日時"
    xSql = xSql & ",1 AS 選択フラグ"
    xSql = xSql & " FROM [B_勤怠再計算対象] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_企業] WITH(NOLOCK)"
    xSql = xSql & " ON [B_勤怠再計算対象].[企業CD] = [M_企業].[企業CD]" 
    xSql = xSql & " INNER JOIN [M_社員] WITH(NOLOCK)"
    xSql = xSql & " ON [B_勤怠再計算対象].[企業CD] = [M_社員].[企業CD]" 
    xSql = xSql & " AND [B_勤怠再計算対象].[社員CD] = [M_社員].[社員CD]" 
    xSql = xSql & " LEFT JOIN [M_店舗] WITH(NOLOCK)"
    xSql = xSql & " ON [B_勤怠再計算対象].[企業CD] = [M_店舗].[企業CD]" 
    xSql = xSql & " AND CASE WHEN [M_社員].[新店舗開始日] <= ? THEN [M_社員].[新店舗CD] ELSE [M_社員].[店舗CD] END = [M_店舗].[店舗CD]"
    Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)            '対象期間_開始, varchar(10)
    xSql = xSql & " LEFT JOIN [M_部署] WITH(NOLOCK)"
    xSql = xSql & " ON [B_勤怠再計算対象].[企業CD] = [M_部署].[企業CD]" 
    xSql = xSql & " AND CASE WHEN [M_社員].[新店舗開始日] <= ? THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END = [M_部署].[部署CD]"
    Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)            '対象期間_開始, varchar(10)
    xSql = xSql & " LEFT JOIN [B_勤怠締F] WK_勤怠締F_企業 WITH(NOLOCK)"
    xSql = xSql & " ON [B_勤怠再計算対象].[企業CD] = WK_勤怠締F_企業.[企業CD]"
    xSql = xSql & " AND WK_勤怠締F_企業.[店舗CD] = 0"
    xSql = xSql & " LEFT JOIN [B_勤怠締F] WK_勤怠締F_店舗 WITH(NOLOCK)"
    xSql = xSql & " ON [B_勤怠再計算対象].[企業CD] = WK_勤怠締F_店舗.[企業CD]"
    xSql = xSql & " AND CASE WHEN [M_社員].[新店舗開始日] <= ? THEN [M_社員].[新店舗CD] ELSE [M_社員].[店舗CD] END = WK_勤怠締F_店舗.[店舗CD]"
    Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)            '対象期間_開始, varchar(10)
    xSql = xSql & " LEFT JOIN [L_違算人件費再計算] WITH(NOLOCK)"
    xSql = xSql & " ON [B_勤怠再計算対象].[企業CD] = [L_違算人件費再計算].[対象企業CD]"
    xSql = xSql & " AND [B_勤怠再計算対象].[対象月度] = [L_違算人件費再計算].[対象月度]"
    xSql = xSql & " LEFT JOIN [L_違算人件費再計算_社員] WITH(NOLOCK)"
    xSql = xSql & " ON [L_違算人件費再計算].[ID] = [L_違算人件費再計算_社員].[ID]"
    xSql = xSql & " AND [B_勤怠再計算対象].[社員CD] = [L_違算人件費再計算_社員].[対象社員CD]"
    xSql = xSql & " AND [L_違算人件費再計算_社員].[社員別処理ｽﾃｰﾀｽ] IN( " & P_CON_STATUS_SHORI_END & "," & P_CON_STATUS_DATA_NONE & ")"
    xSql = xSql & " INNER JOIN (" & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, "", _
                                        cfIIf(aplngFcMode = G_CON_FC_MODE_NORMAL,aplngLogonKigyoCd,aplngSelKigyoCd), cfIIf(aplngStaffCd=0,apstrSelTenpoCdCsv,0), xParameterList)
    xSql = xSql & "       ) AS WK_店舗"
    xSql = xSql & "    ON WK_店舗.企業CD = [M_店舗].[企業CD]"
    xSql = xSql & "   AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
    xSql = xSql & " WHERE [B_勤怠再計算対象].[企業CD] = ?"
    If aplngFcMode = G_CON_FC_MODE_NORMAL Then
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)       'ﾛｸﾞｵﾝ企業CD, numeric(8, 0)
        If Not apblnIsTenpo And aplngSelKigyoCd <> 0 Then
            If aplngSelKigyoCd <> aplngLogonKigyoCd Then
                xSql = xSql & " AND [M_店舗].[FCｵｰﾅｰ企業CD] = ?"
                Call xParameterList.AddNumeric(aplngSelKigyoCd, 8, 0)       '選択企業CD, numeric(8, 0)
            Else
                xSql = xSql & " AND [M_店舗].[FCｵｰﾅｰ企業CD] = 0"
            End If
        End If
    Else
        Call xParameterList.AddNumeric(aplngSelKigyoCd, 8, 0)       '選択企業CD, numeric(8, 0)
    End If

    xSql = xSql & " AND [B_勤怠再計算対象].[対象月度] = ?"
    Call xParameterList.AddVarchar(apstrGatsudo, 7)     '対象月度, varchar(7)
    
    xSql = xSql & " AND [B_勤怠再計算対象].[対象月度] > "
    xSql = xSql & " CASE WHEN [M_社員].[社員区分] = 0 THEN " 
    xSql = xSql & "     ISNULL(WK_勤怠締F_店舗.[締年月度], ISNULL(WK_勤怠締F_企業.[締年月度], ''))"
    xSql = xSql & " ELSE "
    xSql = xSql & "     ISNULL(WK_勤怠締F_店舗.[締年月度PA], ISNULL(WK_勤怠締F_企業.[締年月度PA], ''))"
    xSql = xSql & " END"

    If aplngStaffCd = 0 Then

        If aplngSelBushoCdList(xIdx) <> "0" Then
            xSql = xSql & " AND [M_部署].[部署CD] IN ("
            For xIdx = 0 To UBound(aplngSelBushoCdList)
                If xIdx > 0 Then
                    xSql = xSql & ","
                End If
                xSql = xSql & "?"
                Call xParameterList.AddNumeric(aplngSelBushoCdList(xIdx), 4, 0)     '選択部署CD, numeric(4, 0)
            Next
            xSql = xSql & " )"
        End If

        Select Case aplngStaffKbn
        Case P_CON_KBN_STAFF_SHAIN
            xSql = xSql & " AND [M_社員].[社員区分] = 0"
        Case P_CON_KBN_STAFF_PA
            xSql = xSql & " AND [M_社員].[社員区分] IN(1,2)"
        End Select

    Else
        xSql = xSql & " AND [B_勤怠再計算対象].[社員CD] = ?"
        Call xParameterList.AddNumeric(aplngStaffCd, 8, 0)     '社員CD, numeric(8, 0)
        If apblnIsTenpo Then
            xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
            Call xParameterList.AddNumeric(aplngLogonTenpoCd, 8, 0)     'ﾛｸﾞｵﾝ店舗CD, numeric(4, 0)
        End If        
    End If

    xSql = xSql & " GROUP BY [B_勤怠再計算対象].[企業CD]"
    xSql = xSql & "         ,[B_勤怠再計算対象].[社員CD]"
    xSql = xSql & "         ,[B_勤怠再計算対象].[対象月度]"
    xSql = xSql & "         ,[M_企業].[企業名称]"
    xSql = xSql & "         ,[M_社員].[社員区分]"
    xSql = xSql & "         ,[M_社員].[氏名]"
    xSql = xSql & "         ,[M_社員].[新店舗開始日]"
    xSql = xSql & "         ,[M_社員].[新店舗CD]"
    xSql = xSql & "         ,[M_社員].[店舗CD]"
    xSql = xSql & "         ,[M_社員].[部署CD]"
    xSql = xSql & "         ,[M_社員].[新部署CD]"
    xSql = xSql & "         ,[M_店舗].[店舗名称]"
    xSql = xSql & "         ,[M_部署].[部署名称]"
    xSql = xSql & "         ,[M_店舗].[FCｵｰﾅｰ企業CD]"

    
    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afInsertWork_MeisaiSearch(kensakuLoad_meisai.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        afInsertWork_MeisaiSearch = False
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)

    End Select
    Set xParameterList = Nothing
    
End Function



Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************

    Const IDX_HYOJIJUN = 14

    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xTemp
    Dim xIdx
    
    afGetWorkDataList = False
    
    xlngRecordFrom = aplngDisplayCount * (aplngCurrentPage - 1) + 1
    xlngRecordTo   = aplngDisplayCount * aplngCurrentPage
    
    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [WTB_違算人件費再計算対象] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [表示順] > 0"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afGetWorkDataList(kensakuLoad_meisai.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        aplngDataCount = CLng(xTemp)
        If aplngDataCount = 0 Then
            aplngResultCode = G_CON_RESULT_CODE_NO_DATA
            Set xParameterList = Nothing
            Exit Function
        End If
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG & SQL_DATA_NONE
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)

        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [社員CD]"                         '0
    xSql = xSql & ",[社員区分]"                       '1
    xSql = xSql & ",[氏名]"                           '2
    xSql = xSql & ",[店舗CD]"                         '3
    xSql = xSql & ",[店舗名称]"                       '4
    xSql = xSql & ",[部署CD]"                         '5
    xSql = xSql & ",[部署名称]"                       '6
    xSql = xSql & ",[マスタ変更有無フラグ_勤怠基本]"  '7
    xSql = xSql & ",[マスタ変更有無フラグ_従業員]"    '8
    xSql = xSql & ",[違算有無フラグ_所属]"            '9
    xSql = xSql & ",[違算有無フラグ_人件費]"          '10
    xSql = xSql & ",[違算有無フラグ_交通費]"          '11
    xSql = xSql & ",[再計算最終実行日時]"             '12
    xSql = xSql & ",[選択フラグ]"                     '13
    xSql = xSql & ",[表示順]"                         '14
    xSql = xSql & ",[企業CD]"                         '15
    xSql = xSql & ",[FCｵｰﾅｰ企業CD]"                   '16
    xSql = xSql & " FROM [WTB_違算人件費再計算対象] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [表示順] BETWEEN ? AND ?"
    xSql = xSql & " ORDER BY [表示順]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(xlngRecordFrom, 8, 0)    '表示順, numeric(8, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 8, 0)      '表示順, numeric(8, 0)
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apMeisaiCnt, apMeisaiTbl, "afGetWorkDataList(kensakuLoad_meisai.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    '表示ページ以外の明細選択チェック
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " COUNT(*)"
    xSql = xSql & " FROM [WTB_違算人件費再計算対象]" 
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & " AND 表示順 NOT IN("
    For xIdx = 0 To apMeisaiCnt - 1
        If xIdx > 0 Then
            xSql = xSql & ","
        End If
        xSql = xSql & "?"
        Call xParameterList.AddNumeric(apMeisaiTbl(IDX_HYOJIJUN, xIdx), 8, 0)      '表示順, numeric(8, 0)
        
    Next
    xSql = xSql & " )"
    xSql = xSql & " AND 選択フラグ = 1"

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afGetWorkDataList(kensakuLoad_meisai.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        If CLng(xTemp) > 0 Then
            apblnSelectFlg_OtherPage = True
        Else
            apblnSelectFlg_OtherPage = False
        End If
    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afGetWorkDataList = True
    
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xStaffKbnMeisho
    Dim xSortKbn

    Select Case aplngStaffKbn
    Case P_CON_KBN_STAFF_SHAIN
        xStaffKbnMeisho = "社員"
    Case P_CON_KBN_STAFF_PA
        xStaffKbnMeisho = "PA"
    Case P_CON_KBN_STAFF_ALL
        xStaffKbnMeisho = "全員"
    End Select

    Select Case aplngSortKbn
    Case P_CON_SORT_TENPO_BUSHO_STAFF
        If apblnIsTenpo Then
            xSortKbn = "部署、従業員"
        Else
            xSortKbn = "店舗、部署、従業員"
        End If
    Case P_CON_SORT_STAFF
        xSortKbn = "従業員"
    End Select
    
    If apstrSourceId = "" Then
        '検索ボタン押下時
%>
<div class="clearfix" class="divKensakuFrame">
    <div class="divKensakuJyoken left divKensakuFrame"  style="width:700px;margin : 5px;">
        <table>
        <tr>
            <td width="80px">
                対象期間
            </td>
            <td>：</td>
            <td width="*" nowrap>
                <% cwStr(afFormatShiteiKikan(apstrGatsudo, aplngKessanDay, aplngGatsudoFlg))%>
            </td>
        </tr>
        <tr>
            <td>企業名<% cwStr(cfIIf(aplngFcMode = G_CON_FC_MODE_SEE,"（Ｒ）","（Ｅ）")) %></td>
            <td>：</td>
            <td nowrap><% cwStr(apstrKigyoName) %></td>
        </tr>
        <tr>
            <td width="80px">店舗名</td>
            <td>：</td>
            <td width="160px" nowrap><% cwStr(apstrTenpoName) %></td>
            <td width="80px">部署名</td>
            <td>：</td>
            <td width="160px" nowrap><% cwStr(apstrBushoName) %></td>
        </tr>
        <tr>
            <td width="80px">従業員区分</td>
            <td>：</td>
            <td width="160px" nowrap><% cwStr(xStaffKbnMeisho) %></td>
            <td width="80px">従業員</td>
            <td>：</td>
            <td width="160px" nowrap><% cwStr(apstrStaffName) %></td>
        </tr>
        <tr>
            <td width="80px">表示順</td>
            <td>：</td>
            <td width="160px"><% cwStr(xSortKbn) %></td>
            <td width="45px">
                <img src="<% cwStr(G_CON_IMG_BTN_REDISPLAY) %>" id="imgReDisplay" class="img_button" alt="再表示" title="再表示"
                 onclick="asReDisplay_MeisaiSearch(this);" />
            </td>
        </tr>
        </table>
    </div>
</div>
<div id="divResult_MeisaiSearch">
<% Call asCreateHtml_MeisaiSearch_Result() %>
</div>
<%
    Else
        'ページ遷移時
        Call asCreateHtml_MeisaiSearch_Result()
    End If
End Sub

Sub asCreateHtml_MeisaiSearch_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTMLを出力する(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    
    ' 総ページ数
    xMaxPage = (aplngDataCount + aplngDisplayCount - 1) \ aplngDisplayCount
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If aplngCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If apMeisaiCnt > 0 And aplngCurrentPage < xMaxPage Then
        xVisibleBtnNext = "visible"
    End If
%>
<table id="tblPageButtons">
<tr>
    <td width="90px">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL) %>" id="imgSelectAll_MeisaiSearch" class="img_button" alt="全選択" title="全選択"
         onclick="$('#divResult_MeisaiSearch input.blnSelectFlg').prop('checked', true);" />
    </td>
    <td width="90px">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL) %>" id="imgSelectAllCancel_MeisaiSearch" class="img_button" alt="全選択解除" title="全選択解除"
         onclick="$('#divResult_MeisaiSearch input.blnSelectFlg').prop('checked', false);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right">
        <select id="lngCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% If apMeisaiCnt > 0 Then %>
        <%  For xIdx = 1 To xMaxPage %>
            <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, aplngCurrentPage)) %>><% cwStr(xIdx) %></option>
        <%  Next %>
        <% Else %>
            <option value="0" selected>0</option>
        <% End If %>
        </select>
        /<% cwStr(xMaxPage) %>ページ
    </td>
    <td width="60px" class="cell_left">
        （<% cwStr(aplngDataCount) %>件）
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right" style="padding-right: 10px">
        表示件数
        <select id="lngMeisaiDisplayCount" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% For xIdx = 0 To UBound(aparrMaxCount) %>
            <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
        <% Next %>
        </select>
        件
    </td>
</tr>
</table>
<table class="tbl_radius tbl_shadow" style="border-collapse:collapse;">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()
If apMeisaiCnt > 0 Then
    For xIdx = 0 To apMeisaiCnt - 1
        If aplngSortKbn = P_CON_SORT_TENPO_BUSHO_STAFF Then
            If xIdx = 0 Then
                Call asCreateHtml_MeisaiSearch_TableMeisaiHeader(xIdx)
            Else
                If CLng(apMeisaiTbl(3,xIdx-1)) <> CLng(apMeisaiTbl(3,xIdx)) Or CLng(apMeisaiTbl(5,xIdx-1)) <> CLng(apMeisaiTbl(5,xIdx)) Then
                    Call asCreateHtml_MeisaiSearch_TableMeisaiHeader(xIdx)
                End If
            End If
        End If
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
    Next
End If
%>
</table>
<div style="padding-top:5px;">
    <span style="color:red;">
        ※上記は、月度開始日以降にマスタ変更され、再計算処理が必要と判断された従業員の一覧となります。<br />
        　 (変更されたマスタ内容によっては、結果的に再計算処理が不要（金額に差異無し）の場合もあります）
    </span>
</div>
<% Call csWriteHiddenHtml("hidFcMode", "", aplngFcMode, agblnDebugMode) %>
<% Call csWriteHiddenHtml("hidMeisaiSearchResult", "", 0, agblnDebugMode) %>
<% Call csWriteHiddenHtml("strWorkCreateDate", "", apstrWorkCreateDate, agblnDebugMode) %>
<% Call csWriteHiddenHtml("lngRecordCnt", "", apMeisaiCnt, agblnDebugMode) %>
<% Call csWriteHiddenHtml("hidCurrentPage", "", aplngCurrentPage, agblnDebugMode) %>
<% Call csWriteHiddenHtml("hidMaxPage", "", xMaxPage, agblnDebugMode) %>
<% Call csWriteHiddenHtml("lngStaffKbn", "", aplngStaffKbn, agblnDebugMode) %>
<% Call csWriteHiddenHtml("hidStaffCode", "", aplngStaffCd, agblnDebugMode) %>
<% Call csWriteHiddenHtml("lngSortKbn", "", aplngSortKbn, agblnDebugMode) %>
<% Call csWriteHiddenHtml("hidGatsudo", "", apstrGatsudo, agblnDebugMode) %>
<% Call csWriteHiddenHtml("hidGatsudo_Y", "", apRequestDataMap.GetInt("dateGatsudo_Y", 0), agblnDebugMode) %>
<% Call csWriteHiddenHtml("hidGatsudo_M", "", apRequestDataMap.GetInt("dateGatsudo_M", 0), agblnDebugMode) %>
<% Call csWriteHiddenHtml("hidGatsudoFrom", "", apstrGatsudoFrom, agblnDebugMode) %>
<% Call csWriteHiddenHtml("hidGatsudoTo", "", apstrGatsudoTo, agblnDebugMode) %>
<% Call csWriteHiddenHtml("hidShimebi", "", aplngKessanDay, agblnDebugMode) %>
<% Call csWriteHiddenHtml("hidGatsudoFlg", "", aplngGatsudoFlg, agblnDebugMode) %>
<% Call csWriteHiddenHtml("hidKigyoCd", "", aplngSelKigyoCd, agblnDebugMode) %>
<% Call csWriteHiddenHtml("hidTenpoCd", "", apstrSelTenpoCdCsv, agblnDebugMode) %>
<% Call csWriteHiddenHtml("hidBushoCd", "", apstrSelBushoCdCsv, agblnDebugMode) %>
<% Call csWriteHiddenHtml("blnSelectFlg_OtherPage", "", apblnSelectFlg_OtherPage, agblnDebugMode) %>
<% Call csWriteHiddenHtml("strSourceId", "", "", agblnDebugMode) %>

<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
<tr>
    <td class="cell_none" colspan="4"></td>
    <td class="cell_header cell_center" width="120px" colspan="2" nowrap>マスタ変更状況</td>
    <td class="cell_header cell_center" width="180px" colspan="3" nowrap>違算状況</td>
</tr>
<tr>
    <td class="cell_header cell_center" width="40px" nowrap>選択</td>
    <td class="cell_header cell_center" width="80px" nowrap>従業員コード</td>
    <td class="cell_header cell_center" width="180px" nowrap>氏名</td>
    <td class="cell_header cell_center" width="80px" nowrap>従業員区分</td>
    <td class="cell_header cell_center" width="60px" nowrap>勤怠基本</td>
    <td class="cell_header cell_center" width="60px" nowrap>従業員</td>
    <td class="cell_header cell_center" width="60px" nowrap>所属変更</td>
    <td class="cell_header cell_center" width="60px" nowrap>人件費</td>
    <td class="cell_header cell_center" width="60px" nowrap>交通費</td>
    <td class="cell_header cell_center" width="140px" nowrap>再計算最終実施日時</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableMeisaiHeader(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableMeisaiHeader()
'*  機能概要    : 検索処理結果のテーブル明細ヘッダHTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Const IDX_TENPO_NAME                    = 4
    Const IDX_BUSHO_NAME                    = 6
%>
<tr>

    <td class="cell_field2 cell_left" colspan="10" nowrap>
        <% If Not apblnIsTenpo Then %>
        <div style="width:200px;" class="left">
        <% cwStr(apMeisaiTbl(IDX_TENPO_NAME, vIdx)) %>
        </div>
        <% End If %>
        <div style="width:200px;" class="left">
        <% cwStr(apMeisaiTbl(IDX_BUSHO_NAME, vIdx)) %>
        </div>
    </td>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Const IDX_STAFF_CODE                    = 0
    Const IDX_STAFF_KUBUN                   = 1
    Const IDX_STAFF_NAME                    = 2
    Const IDX_TENPO_CODE                    = 3
    Const IDX_TENPO_NAME                    = 4
    Const IDX_BUSHO_CODE                    = 5
    Const IDX_BUSHO_NAME                    = 6
    Const IDX_KINTAI_MASTER_UPDATE_FLG      = 7
    Const IDX_STAFF_MASTER_UPDATE_FLG       = 8
    Const IDX_SHOZOKU_ISAN_FLG              = 9
    Const IDX_JINKENHI_ISAN_FLG             = 10
    Const IDX_KOUTSUHI_ISAN_FLG             = 11
    Const IDX_LAST_DATE_RECALC              = 12
    Const IDX_SELECT_FLG                    = 13
    Const IDX_HYOJIJUN                      = 14
    Const IDX_KIGYO_CODE                    = 15
    Const IDX_OWNER_KIGYO_CODE              = 16

    Const STAFF_KBN_SHAIN       = 0
    Const STAFF_KBN_PART        = 1
    Const STAFF_KBN_ARUBAITO    = 2
    Dim xKubun
    Select Case CLng(apMeisaiTbl(IDX_STAFF_KUBUN, vIdx))
    Case STAFF_KBN_SHAIN
        xKubun = "社員"
    Case STAFF_KBN_PART
        xKubun = "ﾊﾟｰﾄ"
    Case STAFF_KBN_ARUBAITO
        xKubun = "ｱﾙﾊﾞｲﾄ"
    End Select
%>
<tr>
    <td class="cell_field cell_center" nowrap>
        <% Call csWriteHiddenHtml("lngHyojiJun_" & vIdx + 1, "", apMeisaiTbl(IDX_HYOJIJUN, vIdx), agblnDebugMode) %>
        <input type="checkbox" id="blnSelectFlg_<% cwStr(vIdx + 1) %>" value="1" class="blnSelectFlg"
         <% cwStr(cfCompareToChecked(CLng(apMeisaiTbl(IDX_SELECT_FLG, vIdx)), 1)) %> />
    </td>
    <td class="cell_field cell_left" nowrap>
        <% cwStr(apMeisaiTbl(IDX_STAFF_CODE, vIdx)) %>
        <% Call csWriteHiddenHtml("lngStaffCode_" & vIdx + 1, "", apMeisaiTbl(IDX_STAFF_CODE, vIdx), agblnDebugMode) %>
    </td>
    <td class="cell_field cell_left" nowrap>
        <% cwStr(apMeisaiTbl(IDX_STAFF_NAME, vIdx)) %>
        <% Call csWriteHiddenHtml("strStaffName_" & vIdx + 1, "", apMeisaiTbl(IDX_STAFF_NAME, vIdx), agblnDebugMode) %>
    </td>
    <td class="cell_field cell_center" nowrap>
        <label for="lngStaffKubun_<% cwStr(vIdx + 1) %>">
            <% cwStr(xKubun) %>
        </label>
    </td>
    <td class="cell_field cell_center" nowrap>
        <label id="lblKintaiMasterUpdateFlg_<% cwStr(vIdx + 1) %>"  class="forLinkText" onclick="asOpenPopupKintaiRirekiLayer(<% cwStr(vIdx + 1) %>);">
            <% cwStr(CfIIf(CLng(apMeisaiTbl(IDX_KINTAI_MASTER_UPDATE_FLG, vIdx)) = 1,"○","")) %>
        </label>
    </td>
    <td class="cell_field cell_center" nowrap>
        <label id="lblStaffMasterUpdateFlg_<% cwStr(vIdx + 1) %>"  class="forLinkText" onclick="asOpenPopupStaffRirekiLayer(<% cwStr(vIdx + 1) %>);">
            <% cwStr(CfIIf(CLng(apMeisaiTbl(IDX_STAFF_MASTER_UPDATE_FLG, vIdx)) = 1,"○","")) %>
        </label>
    </td>
    <td class="cell_field cell_center" nowrap>
        <label id="lblShozokuIsanFlg_<% cwStr(vIdx + 1) %>"  class="forLinkText" onclick="asOpenPopupIsanLayer(<% cwStr(vIdx + 1) %>,<% cwStr(P_CON_KBN_ISAN_SHOZOKU) %>);">
            <% cwStr(CfIIf(CLng(apMeisaiTbl(IDX_SHOZOKU_ISAN_FLG, vIdx)) = 1,"○","")) %>
        </label>
    </td>
    <td class="cell_field cell_center" nowrap>
        <label id="lblJinkenhiIsanFlg_<% cwStr(vIdx + 1) %>"  class="forLinkText" onclick="asOpenPopupIsanLayer(<% cwStr(vIdx + 1) %>,<% cwStr(P_CON_KBN_ISAN_JINKENHI) %>);">
            <% cwStr(CfIIf(CLng(apMeisaiTbl(IDX_JINKENHI_ISAN_FLG, vIdx)) = 1,"○","")) %>
        </label>
    </td>
    <td class="cell_field cell_center" nowrap>
        <label id="lblKoutsuhiIsanFlg_<% cwStr(vIdx + 1) %>"  class="forLinkText" onclick="asOpenPopupIsanLayer(<% cwStr(vIdx + 1) %>,<% cwStr(P_CON_KBN_ISAN_KOUTSUHI) %>);">
            <% cwStr(CfIIf(CLng(apMeisaiTbl(IDX_KOUTSUHI_ISAN_FLG, vIdx)) = 1,"○","")) %>
        </label>
    </td>
    <td class="cell_field cell_left" nowrap>
        <label id="lblLastDateReCalc_<% cwStr(vIdx + 1) %>" >
            <% cwStr(apMeisaiTbl(IDX_LAST_DATE_RECALC, vIdx)) %>
        </label>
    </td>
    <% Call csWriteHiddenHtml("lngTenpoCode_" & vIdx + 1, "", apMeisaiTbl(IDX_TENPO_CODE, vIdx), agblnDebugMode) %>
    <% Call csWriteHiddenHtml("lngKigyoCd_" & vIdx + 1, "", apMeisaiTbl(IDX_KIGYO_CODE, vIdx), agblnDebugMode) %>
    <% Call csWriteHiddenHtml("lngOwnerKigyoCd_" & vIdx + 1, "", apMeisaiTbl(IDX_OWNER_KIGYO_CODE, vIdx), agblnDebugMode) %>
    <% Call csWriteHiddenHtml("lngStaffKubun_" & vIdx + 1, "", apMeisaiTbl(IDX_STAFF_KUBUN, vIdx), agblnDebugMode) %>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xMessage
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"

    Call csWriteHiddenHtml("hidMeisaiSearchResult", "", aplngResultCode, agblnDebugMode)
    If aplngResultCode = P_CON_RESULT_CODE_GASUTO_ERROR Then
        xMessage = apstrGatsudoSelectFrom & "～" & apstrGatsudoSelectTo & "を選択してください。"
        Call csWriteHiddenHtml("hidMeisaiSearchResultMessage", "", xMessage, agblnDebugMode)
    End If

End Sub

Function afFormatShiteiKikan(ByVal vstrGatsudo, ByVal vlngKessanDay, ByVal vlngGatsudoFlg)
'************************************************************************
'*  関数名      : Function afFormatShiteiKikan
'*  機能概要    : 表示指定期間フォーマット
'*  引数        : vstrGatsudo     : 対象月度
'*              : vlngKessanDay   : 決算日
'*              : vlngGatsudoFlg  : 月度ﾌﾗｸﾞ
'*  戻り値      : 指定期間
'*  備考        :
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xstrShiteiKikan
    Dim xstrDateFrom
    Dim xstrDateTo

    '月度開始日を取得
    Call csGetGetudoDate(vstrGatsudo, vlngKessanDay, vlngGatsudoFlg, xstrDateFrom, xstrDateTo)

    xstrShiteiKikan = Left(vstrGatsudo,4) & "年" & Mid(vstrGatsudo,6,2) & "月度" & "(" 
    xstrShiteiKikan = xstrShiteiKikan & cfFormatDateNengappi(xstrDateFrom) & "(" & WeekDayName(Weekday(xstrDateFrom), True) & ")"
    xstrShiteiKikan = xstrShiteiKikan & "～" & cfFormatDateNengappi(xstrDateTo) & "(" & WeekDayName(Weekday(xstrDateTo), True) & ")"
    xstrShiteiKikan = xstrShiteiKikan & ")"

    afFormatShiteiKikan = xstrShiteiKikan
End Function
%>

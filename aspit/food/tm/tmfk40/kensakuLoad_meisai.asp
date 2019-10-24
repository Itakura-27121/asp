<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk40/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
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
    
    aplngDisplayCount           = apRequestDataMap.GetInt("lngDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    aplngSelTenpoCd             = apRequestDataMap.GetLng("lngTenpo",aplngLogonTenpoCd)
    apstrTenpoName              = cfIIf(apblnIsTenpo, cfTryCStr(Trim(Session("wk_BrcName"))), apRequestDataMap.GetStr("idSelectTenpoName"))
    apstrSelMenuGroupCdCsv      = apRequestDataMap.GetStr("lngMenuGroup")
    aplngSelMenuGroupCdList     = Split(apstrSelMenuGroupCdCsv, ",")
    apstrSelMenuBumonCdCsv      = apRequestDataMap.GetStr("lngMenuBumon")
    aplngSelMenuBumonCdList     = Split(apstrSelMenuBumonCdCsv, ",")
    apdateKijunDate             = apRequestDataMap.GetStr("dateKijunDate")
    apblnToriatsukai            = apRequestDataMap.GetInt("blnToriatsukai",0)
    apblnToriatsukaiMae         = apRequestDataMap.GetInt("blnToriatsukaiMae",0)
    apblnToriatsukaiEnd         = apRequestDataMap.GetInt("blnToriatsukaiEnd",0)
    apstrMenuCodeFrom           = apRequestDataMap.GetStr("strMenuCodeFrom")
    apstrMenuCodeTo             = apRequestDataMap.GetStr("strMenuCodeTo")
    apstrMenuCode               = apRequestDataMap.GetStr("strMenuCode")
    aplngMenuCodeMethod         = apRequestDataMap.GetInt("lngMenuCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrMenuName               = apRequestDataMap.GetStr("strMenuName")
    aplngKanriTaisyo            = apRequestDataMap.GetInt("lngKanriTaisyo", P_CON_KANRITAISYO_ALL)
    apblnMochikomiAri           = apRequestDataMap.GetInt("blnMochikomiAri",0)
    apblnMochidashiAri          = apRequestDataMap.GetInt("blnMochidashiAri",0)
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    aplngCurrentPage            = apRequestDataMap.GetInt("lngCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    apblnIsError                = apRequestDataMap.GetBool("blnIsError")
    apintPageHoukou             = apRequestDataMap.GetInt("intPageHoukou", 0)
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    If apstrSourceId = "" Then
        Call csCollectOperationLog("検索実行")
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
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    
    If apblnIsError Then
        'エラー動作の確認
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
    If apblnIsTenpo = True Then
        aplngTenpoCode = aplngLogonTenpoCd
    Else
        '店舗インデックスより、店舗コードを取得する
        aplngTenpoCode = cfGetTenpoCd_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, "", aplngLogonKigyoCd, aplngSelTenpoCd, agblnDebugMode)
    End If

    If apstrSourceId = "" Then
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


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xTempCnt
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WM_生産管理対象ﾒﾆｭｰ] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWork_MeisaiSearch(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        afDeleteWork_MeisaiSearch = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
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
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTemp()
    Dim xTempCnt
    Dim xArray
    Dim xIdx
    Dim xDBResult

    afInsertWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文(M_ﾒﾆｭｰ OR M_店舗ﾒﾆｭｰ　どちらを使用か判定用)
    xSql = ""
    xSql = xSql & " SELECT M_店舗.業態CD, ISNULL(M_ﾒﾆｭｰ.業態CD,0), ISNULL(M_店舗ﾒﾆｭｰ.店舗CD,0)"
    xSql = xSql & " FROM M_店舗"
    xSql = xSql & " LEFT JOIN (SELECT DISTINCT 企業CD, 業態CD FROM M_ﾒﾆｭｰ) M_ﾒﾆｭｰ "
    xSql = xSql & " ON M_店舗.企業CD=M_ﾒﾆｭｰ.企業CD "
    xSql = xSql & " AND M_店舗.業態CD=M_ﾒﾆｭｰ.業態CD"
    xSql = xSql & " LEFT JOIN (SELECT DISTINCT 企業CD, 店舗CD from M_店舗ﾒﾆｭｰ) M_店舗ﾒﾆｭｰ "
    xSql = xSql & " ON M_店舗.企業CD=M_店舗ﾒﾆｭｰ.企業CD "
    xSql = xSql & " AND M_店舗.店舗CD=M_店舗ﾒﾆｭｰ.店舗CD"
    xSql = xSql & " WHERE M_店舗.企業CD = ? "
    xSql = xSql & " AND M_店舗.店舗CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)       'ﾛｸﾞｵﾝ企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)         '店舗CD, numeric(4, 0)

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afInsertWork_MeisaiSearch(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        If Clng(xDBResult.RecordTbl(2,0)) <> 0 Then
            aplngGyotaiTenpoMenuKubun = P_CON_MENUCDKUBUN_TENPO
        Else 
            If Clng(xDBResult.RecordTbl(1,0)) <> 0 Then
                aplngGyotaiTenpoMenuKubun = P_CON_MENUCDKUBUN_GYOTAI 
            Else
                aplngResultCode = P_CON_RESULT_CODE_NO_MENU_DATA
                Set xParameterList = Nothing
                Exit Function
            End If
        End If    
        aplngGyotaiCode = CLng(xDBResult.RecordTbl(0,0))  
    Case SQL_DATA_NONE
        aplngResultCode = P_CON_RESULT_CODE_NO_MENU_DATA
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
     
    xParameterList.Clear()

    'SQL文(ワークに登録)
    xSql = ""
    xSql = xSql & "INSERT INTO [WM_生産管理対象ﾒﾆｭｰ] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[ﾒﾆｭｰ名称]"
    xSql = xSql & ",[取扱い判断区分]"
    xSql = xSql & ",[管理区分]"
    xSql = xSql & ",[持込み用食材CD]"
    xSql = xSql & ",[食材名称]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    xSql = xSql & ",? AS [企業CD]"
    xSql = xSql & ",? AS [店舗CD]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         'ﾛｸﾞｵﾝ企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)            '店舗CD, numeric(4, 0)
    xSql = xSql & ",M_使用ﾒﾆｭｰ.ﾒﾆｭｰCD"
    xSql = xSql & ",CASE WHEN M_使用ﾒﾆｭｰ.新予約日 <= ? "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)             '基準日, varchar(10)
    xSql = xSql & "     THEN M_使用ﾒﾆｭｰ.新ﾒﾆｭｰ名称"
    xSql = xSql & "     ELSE M_使用ﾒﾆｭｰ.ﾒﾆｭｰ名称"
    xSql = xSql & " END AS ﾒﾆｭｰ名称"
    xSql = xSql & ",CASE WHEN M_使用ﾒﾆｭｰ.予約日 > ? THEN 1"
    xSql = xSql & " ELSE CASE WHEN M_使用ﾒﾆｭｰ.終了日 < ? THEN 2"
    xSql = xSql & " ELSE 0 END END"
    xSql = xSql & " AS 取扱い判断区分"
    Call xParameterList.AddVarchar(apdateKijunDate, 10)                         '基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)                         '基準日, varchar(10)
    xSql = xSql & ", ISNULL(M_生産管理対象ﾒﾆｭｰ.管理区分,0) AS 管理区分"
    xSql = xSql & ", ISNULL(M_生産管理対象ﾒﾆｭｰ.持込み食材CD,'') AS 持込み食材CD"
    xSql = xSql & ", ISNULL(M_企業食材.企業食材名称,'') AS 食材名称"
    xSql = xSql & ", ?"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)            'ﾕｰｻﾞID, varchar(8)

    If aplngGyotaiTenpoMenuKubun = P_CON_MENUCDKUBUN_TENPO Then
    'M_店舗ﾒﾆｭｰの場合
        xSql = xSql & " FROM M_店舗ﾒﾆｭｰ AS M_使用ﾒﾆｭｰ  WITH(NOLOCK)"
        xSql = xSql & " LEFT JOIN M_店舗ﾒﾆｭｰ部門  AS M_使用ﾒﾆｭｰ部門"
        xSql = xSql & "   ON  M_使用ﾒﾆｭｰ.企業CD = M_使用ﾒﾆｭｰ部門.企業CD"
        xSql = xSql & "   AND M_使用ﾒﾆｭｰ.店舗CD = M_使用ﾒﾆｭｰ部門.店舗CD"
        xSql = xSql & "   AND CASE WHEN M_使用ﾒﾆｭｰ.新予約日 <= ? "
        Call xParameterList.AddVarchar(apdateKijunDate, 10)                         '基準日, varchar(10)
        xSql = xSql & "		    THEN M_使用ﾒﾆｭｰ.新ﾒﾆｭｰ部門CD "
        xSql = xSql & "		    ELSE M_使用ﾒﾆｭｰ.ﾒﾆｭｰ部門CD "
        xSql = xSql & "	      END = M_使用ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD "
    Else
    'M_ﾒﾆｭｰの場合
        xSql = xSql & " FROM M_ﾒﾆｭｰ AS M_使用ﾒﾆｭｰ  WITH(NOLOCK)"
        xSql = xSql & " LEFT JOIN M_ﾒﾆｭｰ部門  AS M_使用ﾒﾆｭｰ部門"
        xSql = xSql & "   ON  M_使用ﾒﾆｭｰ.企業CD = M_使用ﾒﾆｭｰ部門.企業CD"
        xSql = xSql & "   AND M_使用ﾒﾆｭｰ.業態CD = M_使用ﾒﾆｭｰ部門.業態CD"
        xSql = xSql & "   AND CASE WHEN M_使用ﾒﾆｭｰ.新予約日 <= ? "
        Call xParameterList.AddVarchar(apdateKijunDate, 10)                         '基準日, varchar(10)
        xSql = xSql & "		    THEN M_使用ﾒﾆｭｰ.新ﾒﾆｭｰ部門CD "
        xSql = xSql & "		    ELSE M_使用ﾒﾆｭｰ.ﾒﾆｭｰ部門CD "
        xSql = xSql & "	      END = M_使用ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD "
    End if
    xSql = xSql & " LEFT JOIN ( SELECT * FROM M_生産管理対象ﾒﾆｭｰ"
    xSql = xSql & "             WHERE M_生産管理対象ﾒﾆｭｰ.企業CD = ?"
    xSql = xSql & "               AND M_生産管理対象ﾒﾆｭｰ.店舗CD = ? ) AS M_生産管理対象ﾒﾆｭｰ "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         'ﾛｸﾞｵﾝ企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)           '店舗CD, numeric(4, 0)
    xSql = xSql & "   ON  M_使用ﾒﾆｭｰ.ﾒﾆｭｰCD = M_生産管理対象ﾒﾆｭｰ.ﾒﾆｭｰCD"
    xSql = xSql & " LEFT JOIN M_企業食材"
    xSql = xSql & "   ON  M_生産管理対象ﾒﾆｭｰ.企業CD = M_企業食材.企業CD"
    xSql = xSql & "   AND M_生産管理対象ﾒﾆｭｰ.持込み食材CD = M_企業食材.企業食材CD"
    xSql = xSql & " WHERE M_使用ﾒﾆｭｰ.企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         'ﾛｸﾞｵﾝ企業CD, numeric(8, 0)
    If aplngGyotaiTenpoMenuKubun = P_CON_MENUCDKUBUN_TENPO Then
        xSql = xSql & "  AND M_使用ﾒﾆｭｰ.店舗CD = ? "
        Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)       '店舗CD, numeric(4, 0)
    Else
        xSql = xSql & "  AND M_使用ﾒﾆｭｰ.業態CD = ?"
        Call xParameterList.AddNumeric(aplngGyotaiCode, 4, 0)       '業態CD, numeric(4, 0)
    End If
    'ﾒﾆｭｰｸﾞﾙｰﾌﾟ選択時（"選択無し" 以外を選択時）
    If aplngSelMenuGroupCdList(0) <> "0" Then
        xSql = xSql & " AND M_使用ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD IN ("
        For xIdx = 0 To UBound(aplngSelMenuGroupCdList)
            If xIdx > 0 Then
                xSql = xSql & ","
            End If
            xSql = xSql & "?"
            Call xParameterList.AddNumeric(aplngSelMenuGroupCdList(xIdx), 4, 0)     '選択ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, numeric(4, 0)
        Next
        xSql = xSql & " )"
    End If
    'ﾒﾆｭｰ部門選択時（"選択無し" 以外を選択時）
    If aplngSelMenuBumonCdList(0) <> "0" Then
        xSql = xSql & "  AND CASE WHEN M_使用ﾒﾆｭｰ.新予約日 <= ? "
        Call xParameterList.AddVarchar(apdateKijunDate, 10)                         '基準日, varchar(10)
        xSql = xSql & "		THEN M_使用ﾒﾆｭｰ.新ﾒﾆｭｰ部門CD "
        xSql = xSql & "		ELSE M_使用ﾒﾆｭｰ.ﾒﾆｭｰ部門CD "
        xSql = xSql & "	  END IN ("
        For xIdx = 0 To UBound(aplngSelMenuBumonCdList)
            If xIdx > 0 Then
                xSql = xSql & ","
            End If
            xSql = xSql & "?"
            Call xParameterList.AddNumeric(aplngSelMenuBumonCdList(xIdx), 4, 0)     '選択ﾒﾆｭｰ部門CD, numeric(4, 0)
        Next
        xSql = xSql & " )"
    End If
    'ﾒﾆｭｰｺｰﾄﾞ指定時
    Select Case aplngMenuCodeMethod
    Case G_CON_SHITEI_METHOD_VALUE
        If apstrMenuCodeFrom <> "" Then
            xSql = xSql & " AND M_使用ﾒﾆｭｰ.ﾒﾆｭｰCD = ?"
            Call xParameterList.AddVarchar(apstrMenuCodeFrom, 14)                   'ﾒﾆｭｰCD, varchar(14)
        End If
    Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
        If apstrMenuCodeFrom <> "" Then
            xSql = xSql & " AND CONVERT(Varchar, M_使用ﾒﾆｭｰ.ﾒﾆｭｰCD) LIKE ?"
            Call xParameterList.AddVarchar(apstrMenuCodeFrom & "%", 15)             'ﾒﾆｭｰCD, varchar(14)
        End If
    Case G_CON_SHITEI_METHOD_RANGE
        If apstrMenuCodeFrom <> "" Then
            xSql = xSql & " AND M_使用ﾒﾆｭｰ.ﾒﾆｭｰCD >= ?"
            Call xParameterList.AddVarchar(apstrMenuCodeFrom, 14)                   'ﾒﾆｭｰCD, varchar(14)
        End If
        If apstrMenuCodeTo <> "" Then
            xSql = xSql & " AND M_使用ﾒﾆｭｰ.ﾒﾆｭｰCD <= ?"
            Call xParameterList.AddVarchar(apstrMenuCodeTo, 14)                     'ﾒﾆｭｰCD, varchar(14)
        End If
    Case G_CON_SHITEI_METHOD_MULTIPLE
        If apstrMenuCode <> "" Then
            xArray = Split(apstrMenuCode, vbLf)
            xSql = xSql & " AND M_使用ﾒﾆｭｰ.ﾒﾆｭｰCD IN ("
            For xIdx = 0 To UBound(xArray)
                If xIdx > 0 Then
                    xSql = xSql & ", ?"
                Else
                    xSql = xSql & "?"
                End If
                Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 14)              'ﾒﾆｭｰCD, varchar(14)
            Next
            xSql = xSql & ")"
        End If
    End Select
    'ﾒﾆｭｰ名指定時
    If apstrMenuName <> "" Then
        xSql = xSql & "  AND CASE WHEN M_使用ﾒﾆｭｰ.新予約日 <= ? "
        Call xParameterList.AddVarchar(apdateKijunDate, 10)                         '基準日, varchar(10)
        xSql = xSql & "		THEN M_使用ﾒﾆｭｰ.新ﾒﾆｭｰ名称 "
        xSql = xSql & "		ELSE M_使用ﾒﾆｭｰ.ﾒﾆｭｰ名称 "
        xSql = xSql & "	  END LIKE ?"
        Call xParameterList.AddVarchar("%" & apstrMenuName & "%", 52)               'ﾒﾆｭｰ名称, varchar(50)
    End If
    '取扱いﾒﾆｭｰ ： ■取扱い中　■取扱い前　□終了
    If apblnToriatsukai = 1 AND apblnToriatsukaiMae = 1 And apblnToriatsukaiEnd = 0 Then
        xSql = xSql & "  AND M_使用ﾒﾆｭｰ.終了日 >= ?"
        Call xParameterList.AddVarchar(apdateKijunDate, 10)                         '基準日, varchar(10)
    End If
    '取扱いﾒﾆｭｰ ： ■取扱い中　□取扱い前　□終了
    If apblnToriatsukai = 1 AND apblnToriatsukaiMae = 0 And apblnToriatsukaiEnd = 0 Then
        xSql = xSql & "  AND M_使用ﾒﾆｭｰ.予約日 <= ? AND M_使用ﾒﾆｭｰ.終了日 >= ? "
        Call xParameterList.AddVarchar(apdateKijunDate, 10)                         '基準日, varchar(10)
        Call xParameterList.AddVarchar(apdateKijunDate, 10)                         '基準日, varchar(10)
    End If
    ' 取扱いﾒﾆｭｰ ： ■取扱い中　□取扱い前　■終了
    If apblnToriatsukai = 1 AND apblnToriatsukaiMae = 0 And apblnToriatsukaiEnd = 1 Then
        xSql = xSql & "  AND M_使用ﾒﾆｭｰ.予約日 <= ?"
        Call xParameterList.AddVarchar(apdateKijunDate, 10)                         '基準日, varchar(10)
    End If
    '取扱いﾒﾆｭｰ ： □取扱い中　■取扱い前　■終了
    If apblnToriatsukai = 0 AND apblnToriatsukaiMae = 1 And apblnToriatsukaiEnd = 1 Then
        xSql = xSql & "  AND (M_使用ﾒﾆｭｰ.予約日 >  ? OR  M_使用ﾒﾆｭｰ.終了日 <  ?)"
        Call xParameterList.AddVarchar(apdateKijunDate, 10)                         '基準日, varchar(10)
        Call xParameterList.AddVarchar(apdateKijunDate, 10)                         '基準日, varchar(10)
    End If
    '取扱いﾒﾆｭｰ ： □取扱い中　■取扱い前　□終了
    If apblnToriatsukai = 0 AND apblnToriatsukaiMae = 1 And apblnToriatsukaiEnd = 0 Then
        xSql = xSql & "  AND M_使用ﾒﾆｭｰ.予約日 >  ? "
        Call xParameterList.AddVarchar(apdateKijunDate, 10)                         '基準日, varchar(10)
    End If
    '取扱いﾒﾆｭｰ ： □取扱い中　□取扱い前　■終了
    If apblnToriatsukai = 0 AND apblnToriatsukaiMae = 0 And apblnToriatsukaiEnd = 1 Then
        xSql = xSql & "  AND M_使用ﾒﾆｭｰ.終了日 <  ?"
        Call xParameterList.AddVarchar(apdateKijunDate, 10)                         '基準日, varchar(10)
    End If
    '管理対象
    Select Case aplngKanriTaisyo
    Case P_CON_KANRITAISYO_TAISYOGAI
        '●対象外
        xSql = xSql & "  AND M_生産管理対象ﾒﾆｭｰ.管理区分 IS NULL"
    Case P_CON_KANRITAISYO_TAISYO
        '●対象
        xSql = xSql & "  AND M_生産管理対象ﾒﾆｭｰ.管理区分 IS NOT NULL"
    Case P_CON_KANRITAISYO_MOCHIKOMI
        '●持込みのみ
        xSql = xSql & "  AND M_生産管理対象ﾒﾆｭｰ.管理区分 = 1"
    Case P_CON_KANRITAISYO_TENPOSEISAN
        '●店舗生産（□持込み有り　□持出し有り）
        If apblnMochikomiAri = 0 And apblnMochidashiAri = 0 Then
            xSql = xSql & "  AND M_生産管理対象ﾒﾆｭｰ.管理区分 = 2"
        End If
        '●店舗生産（■持込み有り　□持出し有り）
        If apblnMochikomiAri = 1 And apblnMochidashiAri = 0 Then
            xSql = xSql & "  AND M_生産管理対象ﾒﾆｭｰ.管理区分 = 3"
        End If
        '●店舗生産（□持込み有り　■持出し有り）
        If apblnMochikomiAri = 0 And apblnMochidashiAri = 1 Then
            xSql = xSql & "  AND M_生産管理対象ﾒﾆｭｰ.管理区分 = 4"
        End If
    End Select

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        afInsertWork_MeisaiSearch = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select

    Set xParameterList = Nothing

    
End Function


Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xlngRecordCnt
    Dim xIdx
    
    afUpdateWork_Input = False
    
    xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
    Call csOutputLogDebug("afUpdateWork_Input(kensakuLoad_meisai.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, agblnDebugMode)
    If xlngRecordCnt > 0 Then
        For xIdx = 0 To xlngRecordCnt - 1
            If Not afUpdateWork_Input_Sub(xIdx) Then
                Exit Function
            End If
        Next
    End If
    
    afUpdateWork_Input = True
    
End Function


Function afUpdateWork_Input_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xstrMenuCode
    Dim xlngKanriTaisyo
    Dim xlngMochikomiAri
    Dim xlngMochidashiAri
    Dim xstrSyokuzaiCode
    Dim xstrSyokuzaiName
    Dim xKanriKubun
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_Input_Sub = False
    
    xstrMenuCode         = apRequestDataMap.GetStrNullToDefault("lngMenuCode_" & vIdx, "")
    xlngKanriTaisyo      = apRequestDataMap.GetInt("lngKanriTaisyo_" & vIdx, 0)
    xlngMochikomiAri     = apRequestDataMap.GetLng("blnMochikomiAri_" & vIdx, 0)
    xlngMochidashiAri    = apRequestDataMap.GetInt("blnMochidashiAri_" & vIdx, 0)
    xstrSyokuzaiCode     = apRequestDataMap.GetStrNullToDefault("hidSyokuzaiCode_" & vIdx, "")
    xstrSyokuzaiName     = apRequestDataMap.GetStrNullToDefault("hidSyokuzaiName_" & vIdx, "")
    
    xKanriKubun = xlngKanriTaisyo
    If xlngKanriTaisyo = P_CON_KANRITAISYO_TENPOSEISAN Then
        If xlngMochikomiAri = 1 Then
            xKanriKubun = P_CON_KANRITAISYO_TENPOSEISANMOCHIKOMI
        End If
        If xlngMochidashiAri = 1 Then
            xKanriKubun = P_CON_KANRITAISYO_TENPOSEISANMOCHIDASHI
        End If
    End If

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WM_生産管理対象ﾒﾆｭｰ] SET"
    xSql = xSql & " [管理区分] = ?"
    Call xParameterList.AddNumeric(xKanriKubun, 1, 0)           '管理区分, numeric(1, 0)
    xSql = xSql & ",[持込み用食材CD] = ?"
    Call xParameterList.AddVarchar(xstrSyokuzaiCode, 13)        '食材CD, varchar(13)
    xSql = xSql & ",[食材名称] = ?"
    Call xParameterList.AddVarchar(xstrSyokuzaiName, 50)        '食材名称, varchar(50)
    xSql = xSql & " WHERE [SESSIONID] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    xSql = xSql & " AND [作成日時] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ?"
    Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名   , varchar(20)
    xSql = xSql & " AND [ﾒﾆｭｰCD] = ?"
    Call xParameterList.AddVarchar(xstrMenuCode, 14)            'ﾒﾆｭｰCD, varchar(14)
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Input_Sub(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_Input_Sub = True
    Case Else
        'SQL_NG
        afUpdateWork_Input_Sub = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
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
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************

    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xSql
    Dim xParameterList
    Dim xTemp
    Dim xIdx
    Dim xDBResult
    
    afGetWorkDataList = False
    
    xlngRecordFrom = aplngDisplayCount * (aplngCurrentPage - 1) + 1
    xlngRecordTo   = aplngDisplayCount * aplngCurrentPage
    
    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [WM_生産管理対象ﾒﾆｭｰ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngDataCount = CLng(xDBResult.FirstData)
        If aplngDataCount = 0 Then
            aplngResultCode = G_CON_RESULT_CODE_NO_DATA
            Set xParameterList = Nothing
            Exit Function
        End If
    Case Else
        'SQL_NG & SQL_DATA_NONE
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()

    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT * FROM ("
    xSql = xSql & "SELECT "
    xSql = xSql & " [WM_生産管理対象ﾒﾆｭｰ].[店舗CD]"   '0
    xSql = xSql & ",[ﾒﾆｭｰCD]"                         '1
    xSql = xSql & ",[ﾒﾆｭｰ名称]"                       '2
    xSql = xSql & ",[取扱い判断区分]"                 '3
    xSql = xSql & ",[管理区分]"                       '4
    xSql = xSql & ",[持込み用食材CD]"                 '5
    xSql = xSql & ",[食材名称]"                       '6
    xSql = xSql & ",[店舗名称]"                       '7
    xSql = xSql & ",ROW_NUMBER() OVER (PARTITION BY [WM_生産管理対象ﾒﾆｭｰ].[店舗CD] ORDER BY [ﾒﾆｭｰCD]) 行番号"
    xSql = xSql & " FROM [WM_生産管理対象ﾒﾆｭｰ] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN M_店舗 ON [WM_生産管理対象ﾒﾆｭｰ].企業CD=M_店舗.企業CD AND WM_生産管理対象ﾒﾆｭｰ.店舗CD=M_店舗.店舗CD"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " ) AS WK"
    xSql = xSql & " WHERE [行番号] BETWEEN ? AND ?"
    xSql = xSql & " ORDER BY [ﾒﾆｭｰCD]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)    '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)      '行番号, numeric(4, 0)

    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
        apintSearchResult = apMeisaiDBResult.Code
        apstrTenpoName = apMeisaiDBResult.RecordTbl(7,0)
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    Set xParameterList = Nothing
    
    afGetWorkDataList = True
    
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    If apstrSourceId = "" Then
        '検索ボタン押下時
%>
<div class="clearfix">
    <div class="divKensakuJyoken left" style="margin : 5px;">
        <table>
        <tr>
            <td width="40px">店舗</td>
            <td>：</td>
            <td width="350px">
                <% cwStr(cstr(aplngTenpoCode)) & "　"%>
                <% cwStr(apstrTenpoName)%> 
            </td>
            <td width="60px">
                基準日
            </td>
            <td>：</td>
            <td width="150px">
                <% cwStr(cfFormatDateNengappi(apdateKijunDate) & " (" & WeekdayName(Weekday(apdateKijunDate), True) & ")")%>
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
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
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
    If apMeisaiDBResult.RecordCnt > 0 And aplngCurrentPage < xMaxPage Then
        xVisibleBtnNext = "visible"
    End If
%>
<table id="tblPageButtons" width="">
<tr>

    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right"nowrap>
        <select id="lngCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% If apMeisaiDBResult.RecordCnt > 0 Then %>
        <%  For xIdx = 1 To xMaxPage %>
            <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, aplngCurrentPage)) %>><% cwStr(xIdx) %></option>
        <%  Next %>
        <% Else %>
            <option value="0" selected>0</option>
        <% End If %>
        </select>
        /<% cwStr(xMaxPage) %>ページ
    </td>
    <td width="60px" class="cell_left"nowrap>
        （<% cwStr(aplngDataCount) %>件）
    </td>
    <td width="45px"nowrap>
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px"nowrap>
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="218px" class="cell_center" style="padding-right: 10px"nowrap>
        <select id="lngMeisaiDisplayCount" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% For xIdx = 0 To UBound(aparrMaxCount) %>
            <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
        <% Next %>
        </select>
        件表示
    </td>
    <td>
        <table width="630px" class="tbl_radius tbl_shadow tbl_border">
        <tr>
            <td class="cell_header" width="130px" nowrap>
                表示ﾒﾆｭｰの管理対象
            </td>
            <td class="cell_field" width="520px" nowrap>
                 <div id="idKanriTaisyoAll" class="">
                    <label for="idKanriTaisyoAll_<% cwStr(P_CON_KANRITAISYO_TAISYOGAI) %>">
                        <input type="radio" name="lngKanriTaisyoAll"
                         id="idKanriTaisyoAll_<% cwStr(P_CON_KANRITAISYO_TAISYOGAI) %>"
                         value="<% cwStr(P_CON_KANRITAISYO_TAISYOGAI) %>"
                         onclick="asChangeKanriTaisyoMeisai('All', false);" 
                         checked
                         />対象外
                    </label>
                    <label for="idKanriTaisyoAll_<% cwStr(P_CON_KANRITAISYO_MOCHIKOMI) %>">
                        <input type="radio" name="lngKanriTaisyoAll"
                         id="idKanriTaisyoAll_<% cwStr(P_CON_KANRITAISYO_MOCHIKOMI) %>"
                         value="<% cwStr(P_CON_KANRITAISYO_MOCHIKOMI) %>"
                         onclick="asChangeKanriTaisyoMeisai('All', false);" 
                         />持込みのみ
                    </label>
                    <label for="idKanriTaisyoAll_<% cwStr(P_CON_KANRITAISYO_TENPOSEISAN) %>">
                        <input type="radio" name="lngKanriTaisyoAll"
                         id="idKanriTaisyoAll_<% cwStr(P_CON_KANRITAISYO_TENPOSEISAN) %>"
                         value="<% cwStr(P_CON_KANRITAISYO_TENPOSEISAN) %>"
                         onclick="asChangeKanriTaisyoMeisai('All', false);" 
                         />店舗生産
                    </label>（
                    <label for="blnMochikomiAriAll" style="color:Gray" name="txtMochikomiAriAll" id="txtMochikomiAriAll">
                        <input type="checkbox" name="blnMochikomiAriAll" id="blnMochikomiAriAll" value="1" disabled
                         onclick="asChangeCheckMochikomiAriMeisai('All');" 
                         />持込み有り
                    </label>
                    <label for="blnMochidashiAriAll" style="color:Gray" name="txtMochidashiAriAll" id="txtMochidashiAriAll">
                        <input type="checkbox" name="blnMochidashiAriAll" id="blnMochidashiAriAll" value="1" disabled
                         onclick="asChangeCheckMochidashiAriMeisai('All');" 
                        />持出し有り
                    </label>
                    ）
                <img src="<% cwStr(G_CON_IMG_BTN_ALLSETTING_SHORT) %>" id="imgIkkatsu_MeisaiSearch" class="img_button right" alt="一括設定" title="一括設定"
                    onclick="afClickIkkatsuSettei();" />
                </div>
                
            </td>
        </tr>
        </table>
    </td>
</tr>
</table>
<table class="tbl_radius tbl_shadow tbl_border">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()
If apMeisaiDBResult.RecordCnt > 0 Then
    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
    Next
End If
%>
</table>
<table>
    <tr height="10px" colspan="6"><td></td> </tr>
    <tr>
        <td class="cell_field" width="40px"></td>
        <td width="250px">：基準日時点で取扱い中のメニュー</td>
        <td class="cell_field_yellow"width="40px"></td>
        <td width="250px">：基準日時点で取扱い前のメニュー</td>
        <td class="cell_field_gray"width="40px"></td>
        <td width="250px">：基準日時点で取扱い終了のメニュー</td>
    </tr>
</table>
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt"          value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="hidCurrentPage"        value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"            value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="strSourceId" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
<tr>
    <td class="cell_header cell_center" width="100px" nowrap>メニューコード</td>
    <td class="cell_header cell_center" width="300px" nowrap>メニュー名称</td>
    <td class="cell_header cell_center" width="430px" nowrap>管理対象</td>
    <td class="cell_header cell_center" width="420px" nowrap>持込み用食材選択</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Const IDX_TENPO_CODE          = 0
    Const IDX_MENU_CODE           = 1
    Const IDX_MENU_NAME           = 2
    Const IDX_TORIATUKAI_KUBUN    = 3
    Const IDX_KANRI_KUBUN         = 4
    Const IDX_SYOKUZAI_CODE       = 5
    Const IDX_SYOKUZAI_NAME       = 6


    Dim xKanriTaisyo
    Dim xDisabledMotikomiAri
    Dim xDisabledMotidashiAri
    Dim xColorMotikomiAri
    Dim xColorMotidashiAri
    Dim xCheckMotikomiAri
    Dim xCheckMotidashiAri
    Dim xFieldColorClass
    Dim xDisplaySentaku
    Dim xDisplayClear
    Dim xStatusMessage

    '管理区分により管理対象ラジオボタン設定、チェックボックスのDisabled設定
    Select Case Clng(apMeisaiDBResult.RecordTbl(IDX_KANRI_KUBUN, vIdx))
    Case P_CON_KANRITAISYO_TAISYOGAI,P_CON_KANRITAISYO_MOCHIKOMI
        xKanriTaisyo = apMeisaiDBResult.RecordTbl(IDX_KANRI_KUBUN, vIdx)
        xDisabledMotikomiAri = "disabled"
        xDisabledMotidashiAri = "disabled"
        xColorMotikomiAri = "style=color:gray"
        xColorMotidashiAri = "style=color:gray"
        xCheckMotikomiAri = ""
        xCheckMotidashiAri = ""
    Case Else
        xKanriTaisyo = P_CON_KANRITAISYO_TENPOSEISAN
        xDisabledMotikomiAri = ""
        xDisabledMotidashiAri = ""
        xColorMotikomiAri = "style=color:black"
        xColorMotidashiAri = "style=color:black"
        xCheckMotikomiAri = ""
        xCheckMotidashiAri = ""
        Select Case Clng(apMeisaiDBResult.RecordTbl(IDX_KANRI_KUBUN, vIdx))
        Case P_CON_KANRITAISYO_TENPOSEISANMOCHIKOMI
            xCheckMotikomiAri = "checked"
        Case P_CON_KANRITAISYO_TENPOSEISANMOCHIDASHI
            xCheckMotidashiAri = "checked"
        End Select
    End Select
    '管理区分により選択ボタンの表示非表示設定
    Select Case Clng(apMeisaiDBResult.RecordTbl(IDX_KANRI_KUBUN, vIdx))
    Case P_CON_KANRITAISYO_MOCHIKOMI,P_CON_KANRITAISYO_TENPOSEISANMOCHIKOMI
        xDisplaySentaku = "block"
    Case Else
        xDisplaySentaku = "none"
    End Select
    '食材が表示される場合のみクリアボタン表示
    If apMeisaiDBResult.RecordTbl(IDX_SYOKUZAI_CODE, vIdx) <> "" Then
        xDisplayClear = "block"
    Else
        xDisplayClear = "none"
    End If

    '取扱い判断区分により背景色指定
    Select Case Clng(apMeisaiDBResult.RecordTbl(IDX_TORIATUKAI_KUBUN, vIdx))
    Case P_CON_TORIATSUKAI_CHU
        xFieldColorClass = "cell_field"
        xStatusMessage = "" 
    Case P_CON_TORIATSUKAI_MAE
        xFieldColorClass = "cell_field_yellow"
        xStatusMessage = "[販売前]" 
    Case P_CON_TORIATSUKAI_End
        xFieldColorClass = "cell_field_gray"
        xStatusMessage = "[終売]" 
    End Select
%>
<tr>
    <td class="cell_field <% cwStr(xFieldColorClass)%> cell_left"  nowrap >
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_MENU_CODE, vIdx)) %>
        <input type="hidden" id="lngMenuCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_MENU_CODE, vIdx)) %>" />
    </td>
    <td class="cell_field <% cwStr(xFieldColorClass)%> cell_left" nowrap>
        <% cwStr(xStatusMessage)%><% cwStr(apMeisaiDBResult.RecordTbl(IDX_MENU_NAME, vIdx)) %>
    </td>
    <td class="cell_field <% cwStr(xFieldColorClass)%> cell_left" nowrap>
        <div id="idKanriTaisyo_<% cwStr(vIdx) %>" class="left">
            <label for="idKanriTaisyo_<% cwStr(P_CON_KANRITAISYO_TAISYOGAI) %>_<% cwStr(vIdx) %>">
                <input type="radio" name="lngKanriTaisyo_<% cwStr(vIdx) %>"
                    id="idKanriTaisyo_<% cwStr(P_CON_KANRITAISYO_TAISYOGAI) %>_<% cwStr(vIdx) %>"
                    value="<% cwStr(P_CON_KANRITAISYO_TAISYOGAI) %>"
                    <% cwStr(cfCompareToChecked(xKanriTaisyo, P_CON_KANRITAISYO_TAISYOGAI)) %>
                    onclick="asChangeKanriTaisyoMeisai('_<% cwStr(vIdx) %>', true);" 
                    />対象外
            </label>
            <label for="idKanriTaisyo_<% cwStr(P_CON_KANRITAISYO_MOCHIKOMI) %>_<% cwStr(vIdx) %>">
                <input type="radio" name="lngKanriTaisyo_<% cwStr(vIdx) %>"
                    id="idKanriTaisyo_<% cwStr(P_CON_KANRITAISYO_MOCHIKOMI) %>_<% cwStr(vIdx) %>"
                    value="<% cwStr(P_CON_KANRITAISYO_MOCHIKOMI) %>"
                    <% cwStr(cfCompareToChecked(xKanriTaisyo, P_CON_KANRITAISYO_MOCHIKOMI)) %>
                    onclick="asChangeKanriTaisyoMeisai('_<% cwStr(vIdx) %>', true);" 
                    />持込みのみ
            </label>
            <label for="idKanriTaisyo_<% cwStr(P_CON_KANRITAISYO_TENPOSEISAN) %>_<% cwStr(vIdx) %>">
                <input type="radio" name="lngKanriTaisyo_<% cwStr(vIdx) %>"
                    id="idKanriTaisyo_<% cwStr(P_CON_KANRITAISYO_TENPOSEISAN) %>_<% cwStr(vIdx) %>"
                    value="<% cwStr(P_CON_KANRITAISYO_TENPOSEISAN) %>"
                    <% cwStr(cfCompareToChecked(xKanriTaisyo, P_CON_KANRITAISYO_TENPOSEISAN)) %>
                    onclick="asChangeKanriTaisyoMeisai('_<% cwStr(vIdx) %>', true);" 
                    />店舗生産
            </label>（
            <label for="blnMochikomiAri_<% cwStr(vIdx) %>" name="txtMochikomiAri_<% cwStr(vIdx) %>" id="txtMochikomiAri_<% cwStr(vIdx) %>" <% cwStr(xColorMotikomiAri) %> >
                <input type="checkbox" name="blnMochikomiAri_<% cwStr(vIdx) %>" id="blnMochikomiAri_<% cwStr(vIdx) %>" 
                    value="1" 
                    <% cwStr(xDisabledMotikomiAri) %> <% cwStr(xCheckMotikomiAri) %> 
                    onclick="asChangeCheckMochikomiAriMeisai('_<% cwStr(vIdx) %>');" 
                    />
                持込み有り
            </label>
            <label for="blnMochidashiAri_<% cwStr(vIdx) %>"  name="txtMochidashiAri_<% cwStr(vIdx) %>" id="txtMochidashiAri_<% cwStr(vIdx) %>" <% cwStr(xColorMotidashiAri) %> >
                <input type="checkbox" name="blnMochidashiAri_<% cwStr(vIdx) %>" id="blnMochidashiAri_<% cwStr(vIdx) %>" 
                    value="1" 
                    <% cwStr(xDisabledMotidashiAri) %>  <% cwStr(xCheckMotidashiAri) %> 
                    onclick="asChangeCheckMochidashiAriMeisai('_<% cwStr(vIdx) %>');" 
                    />
                持出し有り
            </label>
            ） 
         </div>       
    </td>
    <td class="cell_field <% cwStr(xFieldColorClass)%> cell_left" nowrap>
        <table width="100%">
            <tr><td width="58px">
                    <div id="divSentaku_<% cwStr(vIdx) %>" style="display:<% cwStr(xDisplaySentaku) %>">
                    <img src="<% cwStr(G_CON_IMG_BTN_CHOOSE) %>" name="imgSentaku_<% cwStr(vIdx) %>" id="imgSentaku_<% cwStr(vIdx) %>" class="img_button" alt="選択" title="選択"
                    onclick="asOpenPopupSyokuzaiSearchLayer(<% cwStr(vIdx) %>)" />
                    </div>
                </td>
                <td>
                    <label name="lblSyokuzaiName_<% cwStr(vIdx) %>" id="lblSyokuzaiName_<% cwStr(vIdx) %>">
                        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_SYOKUZAI_NAME, vIdx)) %>
                    </label>
                </td>
                <td width="58px">
                    <div id="divClear_<% cwStr(vIdx)%>" style="display:<% cwStr(xDisplayClear) %>">
                    <img src="<% cwStr(G_CON_IMG_BTN_CLEAR_MEDIUM_OFF) %>" name="imgClear_<% cwStr(vIdx) %>" id="imgClear_<% cwStr(vIdx) %>" class="img_button" alt="クリア" title="クリア"
                    onclick="afSyokuzaiClear(<% cwStr(vIdx)%>) " />
                    </div>
                </td>
            </tr>
        </table>
        <input type="hidden" id="hidKanriTaisyo_<% cwStr(vIdx) %>"   value="<% cwStr(xKanriTaisyo) %>" />    
        <input type="hidden" id="hidSyokuzaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_SYOKUZAI_CODE, vIdx)) %>" />    
        <input type="hidden" id="hidSyokuzaiName_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_SYOKUZAI_NAME, vIdx)) %>" />    
    </td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub


%>

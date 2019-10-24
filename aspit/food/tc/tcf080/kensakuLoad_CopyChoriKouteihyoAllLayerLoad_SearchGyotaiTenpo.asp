<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf080/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_CopyChoriKouteihyoAllLayerLoad_SearchGyotaiTenpo.asp
'*  機能概要    : 調理工程表一括複写レイヤの業態店舗検索のajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim aplngTargetKubun    '複写元対象（業態 or 店舗）
    Dim apstrTargetName     '複写元名称
    Dim aplngCopyFromCount  '複写元調理工程表件数
    Dim apblnExistCopyOutofPage 'ページ外の複写対象有無
    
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
    agstrLogName        = apRequestDataMap.GetStr("strLogName")
    aplngTargetKubun    = apRequestDataMap.GetLng("idCopyChoriKouteihyoAllLayer_lngTargetKubun", P_CON_CHOURI_KBN_TENPO)
    apstrTargetName     = apRequestDataMap.GetStr("strTargetName")
    apstrWorkCreateDate = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    aplngDisplayCount   = apRequestDataMap.GetLng("lngDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    aplngCurrentPage    = apRequestDataMap.GetLng("lngCurrentPage", 1)
    apstrSourceId       = apRequestDataMap.GetStr("strSourceId")
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    If apstrSourceId = "" Then
        Call csCollectOperationLog("検索実行(一括複写レイヤ)")
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        'agblnDebugMode = True
        Call asAjaxMain()
        'agblnDebugMode = False
        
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
        Call asCreateHtml_Meisai()
    Else
        Call asCreateHtml_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xlngTenpo
    
    '店舗INDEX→店舗CD
    Select Case aplngTargetKubun
    Case P_CON_CHOURI_KBN_GYOTAI
        aplngGyotaiCd = apRequestDataMap.GetLng("idCopyChoriKouteihyoAllLayer_lngGyotai", 0)
        aplngTenpoCd = 0
    Case P_CON_CHOURI_KBN_TENPO
        aplngGyotaiCd = 0
        xlngTenpo = apRequestDataMap.GetLng("idCopyChoriKouteihyoAllLayer_lngTenpo", 0)
        aplngTenpoCd = cfGetTenpoCd_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, "", aplngLogonKigyoCd, xlngTenpo, agblnDebugMode)
    End Select
    
    If apstrSourceId = "" Then
        '--------------------------------------------------------
        ' ワーク作成処理
        '--------------------------------------------------------
        '複写元の情報をワークに登録する
        If Not afCreateWork_CopyFrom() Then
            Exit Sub
        End If
        
        '検索条件に合致した業態・店舗情報を取得しワークに登録する
        If Not afCreateWork_CopyTarget() Then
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
    
End Sub


Function afCreateWork_CopyFrom()
'************************************************************************
'*  関数名      : Function afCreateWork_CopyFrom
'*  機能概要    : 複写元情報テーブル[WC_複写元調理工程表情報]作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afCreateWork_CopyFrom = False
    
    aplngCopyFromCount = 0
    
    Set xParameterList = New ParameterList
    'SQL文(複写元情報テーブル[WC_複写元調理工程表情報]作成)
    xSql = ""
    xSql = xSql & "INSERT INTO [WC_複写元調理工程表情報] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[調理工程表ID]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[業態CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[業態店舗名称]"
    xSql = xSql & ",[ﾒﾆｭｰ区分]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[新旧区分]"
    xSql = xSql & ")"
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & ",[C_調理工程表].[調理工程表ID]"
    xSql = xSql & ",[C_調理工程表].[企業CD]"
    xSql = xSql & ",[C_調理工程表].[業態CD]"
    xSql = xSql & ",[C_調理工程表].[店舗CD]"
    Select Case aplngTargetKubun
    Case P_CON_CHOURI_KBN_GYOTAI
        xSql = xSql & ",[M_業態].[業態名称] AS 業態店舗名称"
    Case P_CON_CHOURI_KBN_TENPO
        xSql = xSql & ",[M_店舗].[店舗名称] AS 業態店舗名称"
    End Select
    xSql = xSql & ",[C_調理工程表].[ﾒﾆｭｰ区分]"
    xSql = xSql & ",[C_調理工程表].[ﾒﾆｭｰCD]"
    xSql = xSql & ",[C_調理工程表].[新旧区分]"
    xSql = xSql & " FROM [C_調理工程表]"
    Select Case aplngTargetKubun
    Case P_CON_CHOURI_KBN_GYOTAI
        xSql = xSql & " INNER JOIN [M_業態] WITH(NOLOCK)"
        xSql = xSql & " ON [M_業態].[企業CD] = [C_調理工程表].[企業CD]"
        xSql = xSql & " AND [M_業態].[業態CD] = [C_調理工程表].[業態CD]"
    Case P_CON_CHOURI_KBN_TENPO
        xSql = xSql & " INNER JOIN [M_店舗] WITH(NOLOCK)"
        xSql = xSql & " ON [M_店舗].[企業CD] = [C_調理工程表].[企業CD]"
        xSql = xSql & " AND [M_店舗].[店舗CD] = [C_調理工程表].[店舗CD]"
    End Select
    xSql = xSql & " WHERE [C_調理工程表].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD:Numeric(8, 0)
    Select Case aplngTargetKubun
    Case P_CON_CHOURI_KBN_GYOTAI
        xSql = xSql & " AND [C_調理工程表].[業態CD] = ?"
        xSql = xSql & " AND [C_調理工程表].[店舗CD] = 0"
        Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0) '業態CD:Numeric(4, 0)
    Case P_CON_CHOURI_KBN_TENPO
        xSql = xSql & " AND [C_調理工程表].[店舗CD] = ?"
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0) '店舗CD:Numeric(4, 0)
    End Select
    xSql = xSql & " AND [C_調理工程表].[作成日時] > ''"
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afCreateWork_CopyFrom(kensakuLoad_CopyChoriKouteihyoAllLayerLoad_SearchGyotaiTenpo.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngCopyFromCount = xDBResult.RecordCnt
        If aplngCopyFromCount > 0 Then
            afCreateWork_CopyFrom = True
        Else
            aplngResultCode = P_CON_RESULT_CODE_NO_COPY_FROM
        End If
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afCreateWork_CopyTarget()
'************************************************************************
'*  関数名      : Function afCreateWork_CopyTarget
'*  機能概要    : 複写先情報テーブル[WC_調理工程表複写対象]作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xblnGyotaiMenu
    Dim xarrGyotaiMenuGyotai
    Dim xblnTenpoMenu
    Dim xlngTenpoMenuGyotai
    Dim xarrTenpoMenuTenpo
    Dim xlngExistsType
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afCreateWork_CopyTarget = False
    
    xblnGyotaiMenu          = apRequestDataMap.GetBool("idCopyChoriKouteihyoAllLayer_blnGyotaiMenu")
    xarrGyotaiMenuGyotai    = apRequestDataMap.GetStr("idCopyChoriKouteihyoAllLayer_arrGyotaiMenuGyotai")
    xblnTenpoMenu           = apRequestDataMap.GetBool("idCopyChoriKouteihyoAllLayer_blnTenpoMenu")
    xlngTenpoMenuGyotai     = apRequestDataMap.GetLng("idCopyChoriKouteihyoAllLayer_lngTenpoMenuGyotai", 0)
    xarrTenpoMenuTenpo      = apRequestDataMap.GetStr("idCopyChoriKouteihyoAllLayer_arrTenpoMenuTenpo")
    xlngExistsType          = apRequestDataMap.GetLng("idCopyChoriKouteihyoAllLayer_lngExistsType", P_CON_KOUTEIHYO_SEARCH_TARGET_ALREADY_CREATED)
    
    Set xParameterList = New ParameterList
    'SQL文(複写先情報テーブル[WC_調理工程表複写対象]作成)
    xSql = ""
    xSql = xSql & "INSERT INTO [WC_調理工程表複写対象] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[業態CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[業態店舗名称]"
    xSql = xSql & ",[メニュー件数]"
    xSql = xSql & ",[調理工程表件数]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[業態CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[業態店舗名称]"
    xSql = xSql & ",[メニュー件数]"
    xSql = xSql & ",[調理工程表件数]"
    xSql = xSql & " FROM ("
    If xblnGyotaiMenu Then
        xSql = xSql & "SELECT"
        xSql = xSql & " [M_業態].[企業CD]"
        xSql = xSql & ",[M_業態].[業態CD]"
        xSql = xSql & ",0 AS 店舗CD"
        xSql = xSql & ",[M_業態].[業態名称] AS 業態店舗名称"
        xSql = xSql & ",COUNT(DISTINCT [M_ﾒﾆｭｰ].[ﾒﾆｭｰCD]) AS メニュー件数"
        xSql = xSql & ",SUM(CASE WHEN [C_調理工程表].[調理工程表ID] > 0 THEN 1 ELSE 0 END) AS 調理工程表件数"
        xSql = xSql & " FROM [M_業態] WITH(NOLOCK)"
        xSql = xSql & " LEFT JOIN [M_ﾒﾆｭｰ] WITH(NOLOCK)"
        xSql = xSql & " ON [M_ﾒﾆｭｰ].[企業CD] = [M_業態].[企業CD]"
        xSql = xSql & " AND [M_ﾒﾆｭｰ].[業態CD] = [M_業態].[業態CD]"
        xSql = xSql & " LEFT JOIN [C_調理工程表] WITH(NOLOCK)"
        xSql = xSql & " ON [C_調理工程表].[企業CD] = [M_業態].[企業CD]"
        xSql = xSql & " AND [C_調理工程表].[業態CD] = [M_業態].[業態CD]"
        xSql = xSql & " AND [C_調理工程表].[店舗CD] = 0"
        xSql = xSql & " AND [C_調理工程表].[ﾒﾆｭｰCD] = [M_ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
        xSql = xSql & " WHERE [M_業態].[企業CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD:Numeric(8, 0)
        If InStr("," & xarrGyotaiMenuGyotai & ",", ",0,") = 0 Then
            xArray = Split(xarrGyotaiMenuGyotai, ",")
            xSql = xSql & " AND [M_業態].[業態CD] IN ("
            For xIdx = 0 To UBound(xArray)
                If xIdx > 0 Then
                    xSql = xSql & ", ?"
                Else
                    xSql = xSql & "?"
                End If
                Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0) '業態CD:Numeric(4, 0)
            Next
            xSql = xSql & ")"
        End If
        xSql = xSql & " GROUP BY"
        xSql = xSql & " [M_業態].[企業CD]"
        xSql = xSql & ",[M_業態].[業態CD]"
        xSql = xSql & ",[M_業態].[業態名称]"
        Select Case xlngExistsType
        Case P_CON_KOUTEIHYO_SEARCH_TARGET_ALREADY_CREATED
            xSql = xSql & " HAVING SUM(CASE WHEN [C_調理工程表].[調理工程表ID] > 0 THEN 1 ELSE 0 END) > 0"
        Case P_CON_KOUTEIHYO_SEARCH_TARGET_NOT_CREATED
            xSql = xSql & " HAVING SUM(CASE WHEN [C_調理工程表].[調理工程表ID] > 0 THEN 1 ELSE 0 END) = 0"
        End Select
    End If
    If xblnGyotaiMenu And xblnTenpoMenu Then
        xSql = xSql & " "
        xSql = xSql & "UNION ALL"
        xSql = xSql & " "
    End If
    If xblnTenpoMenu Then
        xSql = xSql & "SELECT"
        xSql = xSql & " [M_店舗].[企業CD]"
        xSql = xSql & ",0 AS 業態CD"
        xSql = xSql & ",[M_店舗].[店舗CD]"
        xSql = xSql & ",[M_店舗].[店舗名称] AS 業態店舗名称"
        xSql = xSql & ",COUNT(DISTINCT [M_店舗ﾒﾆｭｰ].[ﾒﾆｭｰCD]) AS メニュー件数"
        xSql = xSql & ",SUM(CASE WHEN [C_調理工程表].[調理工程表ID] > 0 THEN 1 ELSE 0 END) AS 調理工程表件数"
        xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
        xSql = xSql & " LEFT JOIN [M_店舗ﾒﾆｭｰ] WITH(NOLOCK)"
        xSql = xSql & " ON [M_店舗ﾒﾆｭｰ].[企業CD] = [M_店舗].[企業CD]"
        xSql = xSql & " AND [M_店舗ﾒﾆｭｰ].[店舗CD] = [M_店舗].[店舗CD]"
        xSql = xSql & " LEFT JOIN [C_調理工程表] WITH(NOLOCK)"
        xSql = xSql & " ON [C_調理工程表].[企業CD] = [M_店舗].[企業CD]"
        xSql = xSql & " AND [C_調理工程表].[店舗CD] = [M_店舗].[店舗CD]"
        xSql = xSql & " AND [C_調理工程表].[ﾒﾆｭｰCD] = [M_店舗ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
        xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD:Numeric(8, 0)
        If xlngTenpoMenuGyotai > 0 Then
            xSql = xSql & " AND [M_店舗].[業態CD] = ?"
            Call xParameterList.AddNumeric(xlngTenpoMenuGyotai, 4, 0) '店舗CD:Numeric(4, 0)
        End If
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM "
        xSql = xSql & "("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, cfFormatDateYMD(Now), aplngLogonKigyoCd, xarrTenpoMenuTenpo, xParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
        xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
        xSql = xSql & ")"
        xSql = xSql & " GROUP BY"
        xSql = xSql & " [M_店舗].[企業CD]"
        xSql = xSql & ",[M_店舗].[店舗CD]"
        xSql = xSql & ",[M_店舗].[店舗名称]"
        Select Case xlngExistsType
        Case P_CON_KOUTEIHYO_SEARCH_TARGET_ALREADY_CREATED
            xSql = xSql & " HAVING SUM(CASE WHEN [C_調理工程表].[調理工程表ID] > 0 THEN 1 ELSE 0 END) > 0"
        Case P_CON_KOUTEIHYO_SEARCH_TARGET_NOT_CREATED
            xSql = xSql & " HAVING SUM(CASE WHEN [C_調理工程表].[調理工程表ID] > 0 THEN 1 ELSE 0 END) = 0"
        End Select
    End If
    xSql = xSql & ") AS TMP"
    Select Case aplngTargetKubun
    Case P_CON_CHOURI_KBN_GYOTAI
        xSql = xSql & " WHERE (TMP.[業態CD] <> ? OR TMP.[店舗CD] > 0)"
        Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0) '業態CD:Numeric(4, 0)
    Case P_CON_CHOURI_KBN_TENPO
        xSql = xSql & " WHERE TMP.[店舗CD] <> ?"
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0) '店舗CD:Numeric(4, 0)
    End Select
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afCreateWork_CopyTarget(kensakuLoad_CopyChoriKouteihyoAllLayerLoad_SearchGyotaiTenpo.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        If xDBResult.RecordCnt = 0 Then
            aplngResultCode = G_CON_RESULT_CODE_NO_DATA
            Set xParameterList = Nothing
            Exit Function
        End If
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
    xParameterList.Clear
    
    'SQL文(行番号を更新)
    xSql = ""
    xSql = xSql & "UPDATE [WC_調理工程表複写対象] SET"
    xSql = xSql & " [行番号] = TMP.行番号"
    xSql = xSql & " FROM"
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WC_調理工程表複写対象].[SESSIONID]"
    xSql = xSql & ",[WC_調理工程表複写対象].[作成日時]"
    xSql = xSql & ",[WC_調理工程表複写対象].[サーバー名]"
    xSql = xSql & ",[WC_調理工程表複写対象].[企業CD]"
    xSql = xSql & ",[WC_調理工程表複写対象].[業態CD]"
    xSql = xSql & ",[WC_調理工程表複写対象].[店舗CD]"
    xSql = xSql & ",ROW_NUMBER() OVER "
    xSql = xSql & "(ORDER BY"
    xSql = xSql & " CASE WHEN [WC_調理工程表複写対象].[業態CD] > 0 THEN 0 ELSE 1 END"
    xSql = xSql & ",[WC_調理工程表複写対象].[業態CD]"
    xSql = xSql & ",[WC_調理工程表複写対象].[店舗CD]"
    xSql = xSql & ") AS 行番号"
    xSql = xSql & " FROM [WC_調理工程表複写対象]"
    xSql = xSql & " WHERE [WC_調理工程表複写対象].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_調理工程表複写対象].[作成日時] = ?"
    xSql = xSql & " AND [WC_調理工程表複写対象].[サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.[SESSIONID] = [WC_調理工程表複写対象].[SESSIONID]"
    xSql = xSql & " AND TMP.[作成日時] = [WC_調理工程表複写対象].[作成日時]"
    xSql = xSql & " AND TMP.[サーバー名] = [WC_調理工程表複写対象].[サーバー名]"
    xSql = xSql & " AND TMP.[企業CD] = [WC_調理工程表複写対象].[企業CD]"
    xSql = xSql & " AND TMP.[業態CD] = [WC_調理工程表複写対象].[業態CD]"
    xSql = xSql & " AND TMP.[店舗CD] = [WC_調理工程表複写対象].[店舗CD]"
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afCreateWork_CopyTarget(kensakuLoad_CopyChoriKouteihyoAllLayerLoad_SearchGyotaiTenpo.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afCreateWork_CopyTarget = True
    Case Else
        'SQL_NG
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
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xlngRecordCnt
    Dim xIdx
    
    afUpdateWork_Input = False
    
    xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
    Call csWriteDebugLog("afUpdateWork_Input(kensakuLoad_CopyChoriKouteihyoAllLayerLoad_SearchGyotaiTenpo.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt)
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
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xlngGyotaiCode
    Dim xlngTenpoCode
    Dim xblnDisabled
    Dim xlngCopy
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_Input_Sub = False
    
    If apRequestDataMap.GetBool("blnDisabled_" & vIdx) Then
        afUpdateWork_Input_Sub = True
        Exit Function
    End If
    
    xlngGyotaiCode  = apRequestDataMap.GetLng("lngGyotaiCode_" & vIdx, 0)
    xlngTenpoCode   = apRequestDataMap.GetLng("lngTenpoCode_" & vIdx, 0)
    xlngCopy        = apRequestDataMap.GetLng("blnCopy_" & vIdx, 0)
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WC_調理工程表複写対象] SET"
    xSql = xSql & " [複写対象フラグ] = ?"
    Call xParameterList.AddInteger(xlngCopy)                    '複写対象フラグ, int
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [企業CD] = ?"
    xSql = xSql & " AND [業態CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xlngGyotaiCode, 4, 0)        '業態CD, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngTenpoCode, 4, 0)         '店舗CD, numeric(4, 0)
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Input_Sub(kensakuLoad_CopyChoriKouteihyoAllLayerLoad_SearchGyotaiTenpo.asp)")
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
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetWorkDataList = False
    
    xlngRecordFrom = aplngDisplayCount * (aplngCurrentPage - 1) + 1
    xlngRecordTo   = aplngDisplayCount * aplngCurrentPage
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [WC_調理工程表複写対象] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [行番号] > 0"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_CopyChoriKouteihyoAllLayerLoad_SearchGyotaiTenpo.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngDataCount = CLng(xDBResult.FirstData)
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
    
    'SQL文(ページ外の複写対象有無取得)
    xSql = ""
    xSql = xSql & "SELECT * FROM [WC_調理工程表複写対象] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [複写対象フラグ] = 1"
    xSql = xSql & " AND ([行番号] < ? OR [行番号] > ?)"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)    '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)      '行番号, numeric(4, 0)
    
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_CopyChoriKouteihyoAllLayerLoad_SearchGyotaiTenpo.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apblnExistCopyOutofPage = True
    Case SQL_DATA_NONE
        apblnExistCopyOutofPage = False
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
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [業態CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[業態店舗名称]"
    xSql = xSql & ",[メニュー件数]"
    xSql = xSql & ",[調理工程表件数]"
    xSql = xSql & ",[複写対象フラグ]"
    xSql = xSql & " FROM [WC_調理工程表複写対象] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [行番号] BETWEEN ? AND ?"
    xSql = xSql & " ORDER BY [行番号]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)    '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)      '行番号, numeric(4, 0)
    
    Set apLayerMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_CopyChoriKouteihyoAllLayerLoad_SearchGyotaiTenpo.asp)")
    Select Case apLayerMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    Case Else
        'SQL_NG
        If apLayerMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetWorkDataList = True
    
End Function


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    If apstrSourceId = "" Then
        '複写元情報
        Call asCreateHtml_CopyFromInfo()
        '検索系ボタン部分
        Call asCreateHtml_SearchAgain()
%>
<div id="idCopyChoriKouteihyoAllLayer_MeisaiMain">
<%
        '明細メイン部分
        Call asCreateHtml_Meisai_MeisaiMain()
%>
</div>
<div id="divCopyChoriKouteihyoAllLayer_CopyButtons" style="padding-top: 5px;">
    <%'複写系ボタン部分'%>
    <table width="620px">
    <tr>
        <td>
        </td>
        <td width="100px">
            <img src="<% cwStr(G_CON_IMG_BTN_COPY_OVERWRITE_COPYSAKI) %>" id="imgCopyChoriKouteihyoAllLayer_CopyOverwrite" alt="複写先に上書き複写" title="複写先に上書き複写" class="img_right img_button" />
        </td>
        <td width="100px">
            <img src="<% cwStr(G_CON_IMG_BTN_COPY_ONLY_CHORIKOUTEI_NONE) %>" id="imgCopyChoriKouteihyoAllLayer_CopyOnly" alt="存在しない調理工程表のみ複写" title="存在しない調理工程表のみ複写" class="img_right img_button" />
        </td>
    </tr>
    </table>
</div>
<%
    Else
        '明細メイン部分
        Call asCreateHtml_Meisai_MeisaiMain()
    End If
End Sub


Sub asCreateHtml_Meisai_MeisaiMain()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_MeisaiMain()
'*  機能概要    : 明細HTMLの明細メイン部分を出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Const IDX_GYOTAI_CODE  = 0
    Const IDX_TENPO_CODE   = 1
    Const IDX_GYOTEN_NAME  = 2
    Const IDX_MENU_COUNT   = 3
    Const IDX_COUNT_BEFORE = 4
    Const IDX_COPY_FLAG    = 5
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xGyotaiCode
    Dim xTenpoCode
    Dim xIdx
    
    xMaxPage = (aplngDataCount + aplngDisplayCount - 1) \ aplngDisplayCount
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If aplngCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If apLayerMeisaiDBResult.RecordCnt > 0 And aplngCurrentPage < xMaxPage Then
        xVisibleBtnNext = "visible"
    End If
%>
<div id="divCopyChoriKouteihyoAllLayer_PageButtons" style="padding-top: 10px;">
    <%'画面遷移ボタン部分'%>
    <table width="620px" id="tblCopyChoriKouteihyoAllLayer_PageButtons">
    <tr>
        <td colspan="8">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL_INPAGE) %>" id="imgCopyChoriKouteihyoAllLayer_SelectAll" class="img_button" alt="ページ内全選択" title="ページ内全選択" />
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL_INPAGE) %>" id="imgCopyChoriKouteihyoAllLayer_SelectAllCancel" class="img_button" alt="ページ内全選択解除" title="ページ内全選択解除" />
        </td>
    </tr>
    <tr>
        <td>
        </td>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgCopyChoriKouteihyoAllLayer_PagePrev2"
             class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る" />
        </td>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgCopyChoriKouteihyoAllLayer_PagePrev"
             class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る" />
        </td>
        <td width="140px" class="cell_right">
            <select id="lngCopyChoriKouteihyoAllLayer_CurrentPage" class="selNum4" onfocus="this.prevValue=this.value;">
                <% For xIdx = 1 To xMaxPage %>
                <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, aplngCurrentPage)) %>><% cwStr(xIdx) %></option>
                <% Next %>
            </select>
            /<% cwStr(xMaxPage) %>ページ
        </td>
        <td width="60px" class="cell_left">
            （<% cwStr(aplngDataCount) %>件）
        </td>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgCopyChoriKouteihyoAllLayer_PageNext"
             class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む" />
        </td>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgCopyChoriKouteihyoAllLayer_PageNext2"
             class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む" />
        </td>
        <td>
        </td>
    </tr>
    </table>
</div>
<div id="idCopyChoriKouteihyoAllLayer_MeisaiTable" style="margin-top: 5px;">
    <%'明細部分'%>
    <table width="620px" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header cell_center" colspan="5">
            ■複写先情報
        </td>
    </tr>
    <tr>
        <td class="cell_header cell_center" width="50px">
            コード
        </td>
        <td class="cell_header cell_center">
            名称
        </td>
        <td class="cell_header cell_center" width="80px">
            メニュー件数
        </td>
        <td class="cell_header cell_center" width="100px">
            調理工程表件数
        </td>
        <td class="cell_header cell_center" width="40px">
            複写
        </td>
    </tr>
    <%
    xGyotaiCode = 0
    xTenpoCode  = 0
    For xIdx = 0 To UBound(apLayerMeisaiDBResult.RecordTbl, 2)
        If xGyotaiCode = 0 And CLng(apLayerMeisaiDBResult.RecordTbl(IDX_GYOTAI_CODE, xIdx)) > 0 Then
    %>
    <tr>
        <td class="cell_header2" colspan="5">
            業態メニュー
        </td>
    </tr>
    <%
        End If
        If xTenpoCode = 0 And CLng(apLayerMeisaiDBResult.RecordTbl(IDX_TENPO_CODE, xIdx)) > 0 Then
    %>
    <tr>
        <td class="cell_header2" colspan="5">
            店舗メニュー
        </td>
    </tr>
    <%
        End If
        xGyotaiCode = CLng(apLayerMeisaiDBResult.RecordTbl(IDX_GYOTAI_CODE, xIdx))
        xTenpoCode  = CLng(apLayerMeisaiDBResult.RecordTbl(IDX_TENPO_CODE, xIdx))
    %>
    <tr>
        <td class="cell_field cell_right">
            <% cwStr(cfIIf(xGyotaiCode > 0, xGyotaiCode, xTenpoCode)) %>
        </td>
        <td class="cell_field cell_left">
            <% cwStr(apLayerMeisaiDBResult.RecordTbl(IDX_GYOTEN_NAME, xIdx)) %>
        </td>
        <td class="cell_field cell_right">
            <% cwStr(apLayerMeisaiDBResult.RecordTbl(IDX_MENU_COUNT, xIdx)) %>
        </td>
        <td class="cell_field cell_right">
            <% cwStr(apLayerMeisaiDBResult.RecordTbl(IDX_COUNT_BEFORE, xIdx)) %>
        </td>
        <td class="cell_field cell_center">
            <input type="hidden" id="hidCopyChoriKouteihyoAllLayer_lngGyotaiCode_<% cwStr(xIdx) %>" value="<% cwStr(xGyotaiCode) %>" />
            <input type="hidden" id="hidCopyChoriKouteihyoAllLayer_lngTenpoCode_<% cwStr(xIdx) %>"  value="<% cwStr(xTenpoCode) %>" />
            <input type="checkbox" class="CopyChoriKouteihyoAllLayer_blnCopy" id="idCopyChoriKouteihyoAllLayer_blnCopy_<% cwStr(xIdx) %>" value="1"
             <% cwStr(cfCompareToChecked(apLayerMeisaiDBResult.RecordTbl(IDX_COPY_FLAG, xIdx), 1)) %> <% cwStr(cfIIf(CLng(apLayerMeisaiDBResult.RecordTbl(IDX_MENU_COUNT, xIdx)) = 0, "disabled", "")) %> />
        </td>
    </tr>
    <% Next %>
    </table>
</div>
<div id="idCopyChoriKouteihyoAllLayer_Description" style="margin-top: 10px; width:620px; color: red;">
    ※新予約日が設定されているメニューの場合、１つのメニューに対して最大２件の調理工程表が作成可能です。
    新メニューの調理工程表を作成している場合、「メニュー件数 ＜ 調理工程表件数」となる場合もあります。
</div>
<input type="hidden" id="hidCopyChoriKouteihyoAllLayer_lngTargetKubun"    value="<% cwStr(aplngTargetKubun) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoAllLayer_strTargetName"     value="<% cwStr(apstrTargetName) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoAllLayer_strWorkCreateDate" value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoAllLayer_lngRecordCnt"      value="<% cwStr(apLayerMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoAllLayer_hidCurrentPage"    value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoAllLayer_hidMaxPage"        value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoAllLayer_lngDisplayCount"   value="<% cwStr(aplngDisplayCount) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoAllLayer_blnExistCopyOutofPage" value="<% cwStr(apblnExistCopyOutofPage) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoAllLayer_lngGyotai"         value="<% cwStr(apRequestDataMap.GetLng("idCopyChoriKouteihyoAllLayer_lngGyotai", 0)) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoAllLayer_lngTenpo"          value="<% cwStr(apRequestDataMap.GetLng("idCopyChoriKouteihyoAllLayer_lngTenpo", 0)) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoAllLayer_MeisaiResult"      value="<% cwStr(aplngResultCode) %>" />
<%
End Sub

Sub asCreateHtml_CopyFromInfo()
'************************************************************************
'*  関数名      : Sub asCreateHtml_CopyFromInfo()
'*  機能概要    : 複写元情報のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
<div id="divCopyChoriKouteihyoAllLayer_CopyFromInfo" style="padding-top: 5px;">
    <table width="620px" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header cell_center" colspan="4">
            ■複写元情報
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="80px">
            <%
            Select Case aplngTargetKubun
            Case P_CON_CHOURI_KBN_GYOTAI
                cwStr("業態名")
            Case P_CON_CHOURI_KBN_TENPO
                cwStr("店舗名")
            End Select
            %>
        </td>
        <td class="cell_field">
            <% cwStr(apstrTargetName) %>
        </td>
        <td class="cell_header" width="100px">
            調理工程表件数
        </td>
        <td class="cell_field cell_right" width="60px">
            <% cwStr(aplngCopyFromCount) %>件
        </td>
    </tr>
    </table>
</div>
<%
End Sub

Sub asCreateHtml_SearchAgain()
'************************************************************************
'*  関数名      : Sub asCreateHtml_SearchAgain()
'*  機能概要    : 検索系ボタン部分のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
<div id="divCopyChoriKouteihyoAllLayer_SearchAgain" style="padding-top: 5px;">
    <%'検索系ボタン部分'%>
    <table width="620px">
    <tr>
        <td>
        </td>
        <td width="100px">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_SEARCH_AGAIN) %>" id="imgCopyChoriKouteihyoAllLayer_SearchAgain" alt="再検索" title="再検索" class="img_right img_button" />
        </td>
    </tr>
    </table>
</div>
<%
End Sub

Sub asCreateHtml_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case P_CON_RESULT_CODE_NO_COPY_FROM
        '"複写元となる調理工程表が存在しません。複写元対象を再度選択してください。"
        xMessage = afGetMessage(P_CON_RESULT_CODE_NO_COPY_FROM)
    Case G_CON_RESULT_CODE_NO_DATA
        xMessage = "複写先データがありません。"
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE)
    Case Else
        '"サーバーエラーです。"
        xMessage = afGetMessage(G_CON_RESULT_CODE_NG)
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    
    If apstrSourceId = "" Then
        Select Case aplngResultCode
        Case P_CON_RESULT_CODE_NO_COPY_FROM, G_CON_RESULT_CODE_NO_DATA
            Call asCreateHtml_CopyFromInfo()
            Call asCreateHtml_SearchAgain()
        Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Call asCreateHtml_SearchAgain()
        End Select
    End If
%>
<div class="messageBlock" style="width:620px; padding: 20px 0px 0px 0px;">
    <div class="forMessage" style="text-align:center;"><% Response.Write xMessage %></div>
</div>
<%
%>
<input type="hidden" id="hidCopyChoriKouteihyoAllLayer_MeisaiResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>

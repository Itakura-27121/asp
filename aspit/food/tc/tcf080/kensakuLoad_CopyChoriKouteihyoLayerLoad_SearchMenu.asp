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
'*  ファイル名  : kensakuLoad_CopyChoriKouteihyoLayerLoad_SearchMenu.asp
'*  機能概要    : 調理工程表の複写レイヤのメニュー検索のajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim apstrTargetName     '複写先名称
    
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
    agstrLogName            = apRequestDataMap.GetStr("strLogName")
    apstrChouriKouteihyoId  = apRequestDataMap.GetStr("strChouriKouteihyoId")
    aplngChouriKouteiKubun  = apRequestDataMap.GetLng("idCopyChoriKouteihyoLayer_lngChouriKouteiKubun", P_CON_CHOURI_KBN_TENPO)
    apstrTargetName         = apRequestDataMap.GetStr("strTargetName")
    aplngPageHoukou         = apRequestDataMap.GetLng("idCopyChoriKouteihyoLayer_lngPageHoukou", 0)
    aplngDisplayCount       = apRequestDataMap.GetLng("idCopyChoriKouteihyoLayer_lngDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    aplngRcdNumber          = apRequestDataMap.GetLng("idCopyChoriKouteihyoLayer_lngRcdNumber", 0)
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    If aplngPageHoukou = 0 Then
        Call csCollectOperationLog("検索実行(複写レイヤ)")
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
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xlngTenpo
    Dim xstrBaseDate
    
    Select Case aplngChouriKouteiKubun
    Case P_CON_CHOURI_KBN_GYOTAI
        aplngTenpoCd = 0
    Case P_CON_CHOURI_KBN_TENPO
        xlngTenpo = apRequestDataMap.GetLng("idCopyChoriKouteihyoLayer_lngTenpo", 0)
        xstrBaseDate = apRequestDataMap.GetStr("idCopyChoriKouteihyoLayer_dateBaseDate")
        aplngTenpoCd = cfGetTenpoCd_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, xstrBaseDate, aplngLogonKigyoCd, xlngTenpo, agblnDebugMode)
    End Select
    
    If Not afGetDataList() Then
        Exit Sub
    End If
    
End Sub


Function afGetDataList()
'************************************************************************
'*  関数名      : Function afGetDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xlngGyotai
    Dim xlngGyotaiMenuBumon
    Dim xlngGyotaiMenuGroup
    Dim xlngTenpo
    Dim xlngTenpoMenuGroup
    Dim xlngTenpoMenuBumon
    Dim xlngMenuCodeShiteiMethod
    Dim xstrMenuCodeFrom
    Dim xstrMenuCodeTo
    Dim xstrMenuCode
    Dim xstrMenuName
    Dim xstrBaseDate
    Dim xblnMenuBefore
    Dim xblnMenuCurrent
    Dim xblnMenuEnded
    Dim xArray
    Dim xIdx
    Dim xSql
    Dim xParameterList
    
    afGetDataList = False
    
    xlngGyotai               = apRequestDataMap.GetLng("idCopyChoriKouteihyoLayer_lngGyotai", 0)
    xlngGyotaiMenuGroup      = apRequestDataMap.GetLng("idCopyChoriKouteihyoLayer_lngGyotaiMenuGroup", 0)
    xlngGyotaiMenuBumon      = apRequestDataMap.GetLng("idCopyChoriKouteihyoLayer_lngGyotaiMenuBumon", 0)
    xlngTenpo                = apRequestDataMap.GetLng("idCopyChoriKouteihyoLayer_lngTenpo", 0)
    xlngTenpoMenuGroup       = apRequestDataMap.GetLng("idCopyChoriKouteihyoLayer_lngTenpoMenuGroup", 0)
    xlngTenpoMenuBumon       = apRequestDataMap.GetLng("idCopyChoriKouteihyoLayer_lngTenpoMenuBumon", 0)
    xlngMenuCodeShiteiMethod = apRequestDataMap.GetLng("idCopyChoriKouteihyoLayer_lngMenuCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    xstrMenuCodeFrom         = apRequestDataMap.GetStr("idCopyChoriKouteihyoLayer_strMenuCodeFrom")
    xstrMenuCodeTo           = apRequestDataMap.GetStr("idCopyChoriKouteihyoLayer_strMenuCodeTo")
    xstrMenuCode             = apRequestDataMap.GetStr("idCopyChoriKouteihyoLayer_strMenuCode")
    xstrMenuName             = apRequestDataMap.GetStr("idCopyChoriKouteihyoLayer_strMenuName")
    xstrBaseDate             = apRequestDataMap.GetStr("idCopyChoriKouteihyoLayer_dateBaseDate")
    xblnMenuBefore           = apRequestDataMap.GetBool("idCopyChoriKouteihyoLayer_blnMenuBefore")
    xblnMenuCurrent          = apRequestDataMap.GetBool("idCopyChoriKouteihyoLayer_blnMenuCurrent")
    xblnMenuEnded            = apRequestDataMap.GetBool("idCopyChoriKouteihyoLayer_blnMenuEnded")
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & " メニュー.[企業CD]"          '0
    Select Case aplngChouriKouteiKubun
    Case P_CON_CHOURI_KBN_GYOTAI
        xSql = xSql & ",メニュー.[業態CD]"      '1
        xSql = xSql & ",[M_業態].[業態名称]"    '2
    Case P_CON_CHOURI_KBN_TENPO
        xSql = xSql & ",メニュー.[店舗CD]"      '1
        xSql = xSql & ",[M_店舗].[店舗名称]"    '2
    End Select
    xSql = xSql & ",メニュー.[ﾒﾆｭｰCD]"          '3
    xSql = xSql & ",メニュー.ﾒﾆｭｰ名称"          '4
    xSql = xSql & ",メニュー.新旧区分"          '5
    xSql = xSql & ",CASE WHEN メニュー.新旧区分 = 2 THEN '新' ELSE '' END AS 新区分"  '6
    xSql = xSql & ",CASE WHEN EXISTS "
    xSql = xSql & "(SELECT * FROM [C_調理工程表] WITH(NOLOCK)"
    xSql = xSql & " WHERE [C_調理工程表].[企業CD] = メニュー.[企業CD]"
    Select Case aplngChouriKouteiKubun
    Case P_CON_CHOURI_KBN_GYOTAI
        xSql = xSql & " AND [C_調理工程表].[業態CD] = メニュー.[業態CD]"
        xSql = xSql & " AND [C_調理工程表].[店舗CD] = 0"
    Case P_CON_CHOURI_KBN_TENPO
        xSql = xSql & " AND [C_調理工程表].[店舗CD] = メニュー.[店舗CD]"
    End Select
    xSql = xSql & " AND [C_調理工程表].[ﾒﾆｭｰ区分] = 0"
    xSql = xSql & " AND [C_調理工程表].[ﾒﾆｭｰCD] = メニュー.[ﾒﾆｭｰCD]"
    xSql = xSql & " AND [C_調理工程表].[新旧区分] = メニュー.[新旧区分]"
    xSql = xSql & ")"
    xSql = xSql & " THEN '有'"
    xSql = xSql & " ELSE ''"
    xSql = xSql & " END AS 調理工程表存在有無"  '7
    xSql = xSql & ",CASE WHEN EXISTS "
    xSql = xSql & "(SELECT * FROM [C_調理工程表] WITH(NOLOCK)"
    xSql = xSql & " WHERE [C_調理工程表].[企業CD] = メニュー.[企業CD]"
    Select Case aplngChouriKouteiKubun
    Case P_CON_CHOURI_KBN_GYOTAI
        xSql = xSql & " AND [C_調理工程表].[業態CD] = メニュー.[業態CD]"
        xSql = xSql & " AND [C_調理工程表].[店舗CD] = 0"
    Case P_CON_CHOURI_KBN_TENPO
        xSql = xSql & " AND [C_調理工程表].[店舗CD] = メニュー.[店舗CD]"
    End Select
    xSql = xSql & " AND [C_調理工程表].[ﾒﾆｭｰ区分] = 0"
    xSql = xSql & " AND [C_調理工程表].[ﾒﾆｭｰCD] = メニュー.[ﾒﾆｭｰCD]"
    xSql = xSql & " AND [C_調理工程表].[新旧区分] = メニュー.[新旧区分]"
    xSql = xSql & " AND [C_調理工程表].[調理工程表ID] = ?"
    Call xParameterList.AddNumeric(apstrChouriKouteihyoId, 32, 0)   '調理工程表ID, numeric(32, 0)
    xSql = xSql & ")"
    xSql = xSql & " THEN 0"
    xSql = xSql & " ELSE 1"
    xSql = xSql & " END AS 選択ボタン使用可否"  '8
    xSql = xSql & " FROM "
    Select Case aplngChouriKouteiKubun
    Case P_CON_CHOURI_KBN_GYOTAI
        xSql = xSql & "(SELECT"
        xSql = xSql & " [M_ﾒﾆｭｰ].[企業CD]"
        xSql = xSql & ",[M_ﾒﾆｭｰ].[業態CD]"
        xSql = xSql & ",[M_ﾒﾆｭｰ].[ﾒﾆｭｰ部門CD]"
        xSql = xSql & ",[M_ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
        xSql = xSql & ",[M_ﾒﾆｭｰ].[ﾒﾆｭｰ名称]"
        xSql = xSql & ",[M_ﾒﾆｭｰ].[予約日] AS 開始日"
        xSql = xSql & ",CASE WHEN ISDATE([M_ﾒﾆｭｰ].[新予約日]) = 1 THEN CONVERT(varchar, DATEADD(DAY, -1, [M_ﾒﾆｭｰ].[新予約日]), 111) ELSE [M_ﾒﾆｭｰ].[終了日] END AS 終了日"
        xSql = xSql & ",0 AS 新旧区分"
        xSql = xSql & " FROM [M_ﾒﾆｭｰ] WITH(NOLOCK)"
        xSql = xSql & " "
        xSql = xSql & "UNION ALL"
        xSql = xSql & " "
        xSql = xSql & "SELECT"
        xSql = xSql & " [M_ﾒﾆｭｰ].[企業CD]"
        xSql = xSql & ",[M_ﾒﾆｭｰ].[業態CD]"
        xSql = xSql & ",[M_ﾒﾆｭｰ].[新ﾒﾆｭｰ部門CD] AS ﾒﾆｭｰ部門CD"
        xSql = xSql & ",[M_ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
        xSql = xSql & ",[M_ﾒﾆｭｰ].[新ﾒﾆｭｰ名称] AS ﾒﾆｭｰ名称"
        xSql = xSql & ",[M_ﾒﾆｭｰ].[新予約日] AS 開始日"
        xSql = xSql & ",[M_ﾒﾆｭｰ].[終了日]"
        xSql = xSql & ",2 AS 新旧区分"
        xSql = xSql & " FROM [M_ﾒﾆｭｰ] WITH(NOLOCK)"
        xSql = xSql & " WHERE ISDATE([M_ﾒﾆｭｰ].[新予約日]) = 1"
        xSql = xSql & ") AS メニュー"
        xSql = xSql & " LEFT JOIN [M_業態] WITH(NOLOCK)"
        xSql = xSql & " ON [M_業態].[企業CD] = メニュー.[企業CD]"
        xSql = xSql & " AND [M_業態].[業態CD] = メニュー.[業態CD]"
    Case P_CON_CHOURI_KBN_TENPO
        xSql = xSql & "(SELECT"
        xSql = xSql & " [M_店舗ﾒﾆｭｰ].[企業CD]"
        xSql = xSql & ",[M_店舗ﾒﾆｭｰ].[店舗CD]"
        xSql = xSql & ",[M_店舗ﾒﾆｭｰ].[ﾒﾆｭｰ部門CD]"
        xSql = xSql & ",[M_店舗ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
        xSql = xSql & ",[M_店舗ﾒﾆｭｰ].[ﾒﾆｭｰ名称]"
        xSql = xSql & ",[M_店舗ﾒﾆｭｰ].[予約日] AS 開始日"
        xSql = xSql & ",CASE WHEN ISDATE([M_店舗ﾒﾆｭｰ].[新予約日]) = 1 THEN CONVERT(varchar, DATEADD(DAY, -1, [M_店舗ﾒﾆｭｰ].[新予約日]), 111) ELSE [M_店舗ﾒﾆｭｰ].[終了日] END AS 終了日"
        xSql = xSql & ",0 AS 新旧区分"
        xSql = xSql & " FROM [M_店舗ﾒﾆｭｰ] WITH(NOLOCK)"
        xSql = xSql & " "
        xSql = xSql & "UNION ALL"
        xSql = xSql & " "
        xSql = xSql & "SELECT"
        xSql = xSql & " [M_店舗ﾒﾆｭｰ].[企業CD]"
        xSql = xSql & ",[M_店舗ﾒﾆｭｰ].[店舗CD]"
        xSql = xSql & ",[M_店舗ﾒﾆｭｰ].[新ﾒﾆｭｰ部門CD] AS ﾒﾆｭｰ部門CD"
        xSql = xSql & ",[M_店舗ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
        xSql = xSql & ",[M_店舗ﾒﾆｭｰ].[新ﾒﾆｭｰ名称] AS ﾒﾆｭｰ名称"
        xSql = xSql & ",[M_店舗ﾒﾆｭｰ].[新予約日] AS 開始日"
        xSql = xSql & ",[M_店舗ﾒﾆｭｰ].[終了日]"
        xSql = xSql & ",2 AS 新旧区分"
        xSql = xSql & " FROM [M_店舗ﾒﾆｭｰ] WITH(NOLOCK)"
        xSql = xSql & " WHERE ISDATE([M_店舗ﾒﾆｭｰ].[新予約日]) = 1"
        xSql = xSql & ") AS メニュー"
        xSql = xSql & " LEFT JOIN [M_店舗] WITH(NOLOCK)"
        xSql = xSql & " ON [M_店舗].[企業CD] = メニュー.[企業CD]"
        xSql = xSql & " AND [M_店舗].[店舗CD] = メニュー.[店舗CD]"
    End Select
    'WHERE句
    xSql = xSql & " WHERE メニュー.[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD, numeric(8, 0)
    Select Case aplngChouriKouteiKubun
    Case P_CON_CHOURI_KBN_GYOTAI
        '・業態CD
        xSql = xSql & " AND メニュー.[業態CD] = ?"
        Call xParameterList.AddNumeric(xlngGyotai, 4, 0)                '業態CD, numeric(4, 0)
        '・ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
        If xlngGyotaiMenuGroup > 0 Then
            xSql = xSql & " AND EXISTS "
            xSql = xSql & "(SELECT * FROM [M_ﾒﾆｭｰ部門] WITH(NOLOCK)"
            xSql = xSql & " WHERE [M_ﾒﾆｭｰ部門].[企業CD] = メニュー.[企業CD]"
            xSql = xSql & " AND [M_ﾒﾆｭｰ部門].[業態CD] = メニュー.[業態CD]"
            xSql = xSql & " AND [M_ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD] = メニュー.ﾒﾆｭｰ部門CD"
            xSql = xSql & " AND [M_ﾒﾆｭｰ部門].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] = ?"
            xSql = xSql & ")"
            Call xParameterList.AddNumeric(xlngGyotaiMenuGroup, 4, 0)   'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, numeric(4, 0)
        End If
        '・ﾒﾆｭｰ部門CD
        If xlngGyotaiMenuBumon > 0 Then
            xSql = xSql & " AND メニュー.ﾒﾆｭｰ部門CD = ?"
            Call xParameterList.AddNumeric(xlngGyotaiMenuBumon, 4, 0)   'ﾒﾆｭｰ部門CD, numeric(4, 0)
        End If
    Case P_CON_CHOURI_KBN_TENPO
        '・店舗CD
        xSql = xSql & " AND メニュー.[店舗CD] = ?"
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)            '店舗CD, numeric(4, 0)
        '・ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
        If xlngTenpoMenuGroup > 0 Then
            xSql = xSql & " AND EXISTS "
            xSql = xSql & "(SELECT * FROM [M_店舗ﾒﾆｭｰ部門] WITH(NOLOCK)"
            xSql = xSql & " WHERE [M_店舗ﾒﾆｭｰ部門].[企業CD] = メニュー.[企業CD]"
            xSql = xSql & " AND [M_店舗ﾒﾆｭｰ部門].[店舗CD] = メニュー.[店舗CD]"
            xSql = xSql & " AND [M_店舗ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD] = メニュー.ﾒﾆｭｰ部門CD"
            xSql = xSql & " AND [M_店舗ﾒﾆｭｰ部門].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] = ?"
            xSql = xSql & ")"
            Call xParameterList.AddNumeric(xlngTenpoMenuGroup, 4, 0)    'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, numeric(4, 0)
        End If
        '・ﾒﾆｭｰ部門CD
        If xlngTenpoMenuBumon > 0 Then
            xSql = xSql & " AND メニュー.ﾒﾆｭｰ部門CD = ?"
            Call xParameterList.AddNumeric(xlngTenpoMenuBumon, 4, 0)    'ﾒﾆｭｰ部門CD, numeric(4, 0)
        End If
    End Select
    '・ﾒﾆｭｰCD
    Select Case xlngMenuCodeShiteiMethod
    Case G_CON_SHITEI_METHOD_VALUE
        If xstrMenuCodeFrom <> "" Then
            xSql = xSql & " AND メニュー.[ﾒﾆｭｰCD] = ?"
            Call xParameterList.AddVarchar(xstrMenuCodeFrom, 20)    'ﾒﾆｭｰCD, varchar(20)
        End If
    Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
        If xstrMenuCodeFrom <> "" Then
            xSql = xSql & " AND CONVERT(Varchar, メニュー.[ﾒﾆｭｰCD]) LIKE ?"
            Call xParameterList.AddVarchar(xstrMenuCodeFrom & "%", 20)  'ﾒﾆｭｰCD, varchar(20)
        End If
    Case G_CON_SHITEI_METHOD_RANGE
        If xstrMenuCodeFrom <> "" Then
            xSql = xSql & " AND メニュー.[ﾒﾆｭｰCD] >= ?"
            Call xParameterList.AddVarchar(xstrMenuCodeFrom, 20)    'ﾒﾆｭｰCD, varchar(20)
        End If
        If xstrMenuCodeTo <> "" Then
            xSql = xSql & " AND メニュー.[ﾒﾆｭｰCD] <= ?"
            Call xParameterList.AddVarchar(xstrMenuCodeTo, 20)      'ﾒﾆｭｰCD, varchar(20)
        End If
    Case G_CON_SHITEI_METHOD_MULTIPLE
        If xstrMenuCode <> "" Then
            xArray = Split(xstrMenuCode, vbLf)
            xSql = xSql & " AND メニュー.[ﾒﾆｭｰCD] IN ("
            For xIdx = 0 To UBound(xArray)
                If xIdx > 0 Then
                    xSql = xSql & ", ?"
                Else
                    xSql = xSql & "?"
                End If
                Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 20)  'ﾒﾆｭｰCD, varchar(20)
            Next
            xSql = xSql & ")"
        End If
    End Select
    '・ﾒﾆｭｰ名称
    If xstrMenuName <> "" Then
        xSql = xSql & " AND メニュー.ﾒﾆｭｰ名称 LIKE ?"
        Call xParameterList.AddVarchar("%" & xstrMenuName & "%", 52)    'ﾒﾆｭｰ名称, varchar(50)
    End If
    '・取扱前・取扱中・終了
    If xblnMenuBefore Then
        If xblnMenuCurrent Then
            If xblnMenuEnded Then
                'すべてチェック→条件指定なし
            Else
                '取扱前＆取扱中
                xSql = xSql & " AND メニュー.終了日 >= ?"
                Call xParameterList.AddVarchar(xstrBaseDate, 10)      '終了日, varchar(10)
            End If
        Else
            If xblnMenuEnded Then
                '取扱前＆終了
                xSql = xSql & " AND (メニュー.開始日 > ? OR メニュー.終了日 < ?)"
                Call xParameterList.AddVarchar(xstrBaseDate, 10)      '開始日, varchar(10)
                Call xParameterList.AddVarchar(xstrBaseDate, 10)      '終了日, varchar(10)
            Else
                '取扱前
                xSql = xSql & " AND メニュー.開始日 > ?"
                Call xParameterList.AddVarchar(xstrBaseDate, 10)      '開始日, varchar(10)
            End If
        End If
    Else
        If xblnMenuCurrent Then
            If xblnMenuEnded Then
                '取扱中＆終了
                xSql = xSql & " AND メニュー.開始日 <= ?"
                Call xParameterList.AddVarchar(xstrBaseDate, 10)      '開始日, varchar(10)
            Else
                '取扱中
                xSql = xSql & " AND (メニュー.開始日 <= ? AND メニュー.終了日 >= ?)"
                Call xParameterList.AddVarchar(xstrBaseDate, 10)      '開始日, varchar(10)
                Call xParameterList.AddVarchar(xstrBaseDate, 10)      '終了日, varchar(10)
            End If
        Else
            If xblnMenuEnded Then
                '終了
                xSql = xSql & " AND メニュー.終了日 < ?"
                Call xParameterList.AddVarchar(xstrBaseDate, 10)      '終了日, varchar(10)
            End If
        End If
    End If
    xSql = xSql & " ORDER BY"
    xSql = xSql & " メニュー.[ﾒﾆｭｰCD]"
    xSql = xSql & ",メニュー.[新旧区分]"
    
    Set apLayerMeisaiDBResult = cfSelectPageData(xSql, xParameterList, "afGetDataList(kensakuLoad_meisai.asp)", aplngPageHoukou, aplngDisplayCount, aplngRcdNumber)
    Select Case apLayerMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    Case SQL_DATA_DEL
        aplngResultCode = P_CON_RESULT_CODE_OTHER_DEL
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
    
    afGetDataList = True
    
End Function



Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Const IDX_GYOTAI_TENPO_CODE = 1
    Const IDX_GYOTAI_TENPO_NAME = 2
    Const IDX_MENU_CODE         = 3
    Const IDX_MENU_NAME         = 4
    Const IDX_NEW_OLD_KUBUN     = 5
    Const IDX_NEW_KUBUN_TEXT    = 6
    Const IDX_EXISTS_KOUTEI     = 7
    Const IDX_ENABLE_CHOOSE     = 8
    Dim xMaxPage            '総ページ数
    Dim xPage               'ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    
    xMaxPage = (apLayerMeisaiDBResult.RecordCnt + aplngDisplayCount - 1) \ aplngDisplayCount
    xPage = (apLayerMeisaiDBResult.RecordNumber/aplngDisplayCount) + 1
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If apLayerMeisaiDBResult.EnablePrevButton Then
        xVisibleBtnPrev = "visible"
    End If
    If apLayerMeisaiDBResult.EnableNextButton Then
        xVisibleBtnNext = "visible"
    End If
    
    '複写先情報
    Call asCreateHtml_CopyToInfo()
%>
<div style="padding-top: 5px;">
    <%'画面遷移ボタン部分'%>
    <table width="720px" id="tblCopyChoriKouteihyoLayer_PageButtons">
    <tr>
        <td>
        </td>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgCopyChoriKouteihyoLayer_PagePrev2"
             class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る" />
        </td>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgCopyChoriKouteihyoLayer_PagePrev"
             class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る" />
        </td>
        <td width="140px" class="cell_right">
            <select id="lngCopyChoriKouteihyoLayer_CurrentPage" class="selNum4" onfocus="this.prevValue=this.value;">
                <% For xIdx = 1 To xMaxPage %>
                <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, xPage)) %>><% cwStr(xIdx) %></option>
                <% Next %>
            </select>
            /<% cwStr(xMaxPage) %>ページ
        </td>
        <td width="60px" class="cell_left">
            （<% cwStr(apLayerMeisaiDBResult.RecordCnt) %>件）
        </td>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgCopyChoriKouteihyoLayer_PageNext"
             class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む" />
        </td>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgCopyChoriKouteihyoLayer_PageNext2"
             class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む" />
        </td>
        <td>
        </td>
    </tr>
    </table>
</div>
<div style="margin-top: 5px;">
    <%'明細部分'%>
    <table width="720px" id="tblCopyChoriKouteihyoLayer_Meisai" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header cell_center" width="40px">
            新区分
        </td>
        <td class="cell_header cell_center" width="170px">
            メニューコード
        </td>
        <td class="cell_header cell_center">
            メニュー名称
        </td>
        <td class="cell_header cell_center" width="120px">
            調理工程表存在有無
        </td>
        <td class="cell_header cell_center" width="69px">
            複写
        </td>
    </tr>
    <% For xIdx = 0 To UBound(apLayerMeisaiDBResult.RecordTbl, 2) %>
    <tr>
        <td class="cell_field cell_center">
            <% cwStr(apLayerMeisaiDBResult.RecordTbl(IDX_NEW_KUBUN_TEXT, xIdx)) %>
        </td>
        <td class="cell_field cell_left">
            <% cwStr(apLayerMeisaiDBResult.RecordTbl(IDX_MENU_CODE, xIdx)) %>
        </td>
        <td class="cell_field cell_left">
            <% cwStr(apLayerMeisaiDBResult.RecordTbl(IDX_MENU_NAME, xIdx)) %>
        </td>
        <td class="cell_field cell_center">
            <% cwStr(apLayerMeisaiDBResult.RecordTbl(IDX_EXISTS_KOUTEI, xIdx)) %>
        </td>
        <td class="cell_field cell_center">
            <% If CLng(apLayerMeisaiDBResult.RecordTbl(IDX_ENABLE_CHOOSE, xIdx)) = 1 Then %>
            <img src="<% cwStr(G_CON_IMG_BTN_COPY) %>" alt="複写" title="複写" class="img_button btnChoose" />
            <input type="hidden" class="strMenuCd" value="<% cwStr(apLayerMeisaiDBResult.RecordTbl(IDX_MENU_CODE, xIdx)) %>" />
            <input type="hidden" class="lngNewOldKubun" value="<% cwStr(apLayerMeisaiDBResult.RecordTbl(IDX_NEW_OLD_KUBUN, xIdx)) %>" />
            <% End If %>
        </td>
    </tr>
    <% Next %>
    </table>
</div>
<input type="hidden" id="hidCopyChoriKouteihyoLayer_MeisaiResult"            value="<% cwStr(aplngResultCode) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoLayer_lngChouriKouteiKubun"    value="<% cwStr(aplngChouriKouteiKubun) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoLayer_strTargetName"           value="<% cwStr(apstrTargetName) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoLayer_lngDisplayCount"         value="<% cwStr(aplngDisplayCount) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoLayer_lngRcdNumber"            value="<% cwStr(apLayerMeisaiDBResult.RecordNumber) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoLayer_MaxPage"                 value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoLayer_lngGyotai"               value="<% cwStr(apRequestDataMap.GetStr("idCopyChoriKouteihyoLayer_lngGyotai")) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoLayer_lngGyotaiMenuGroup"      value="<% cwStr(apRequestDataMap.GetStr("idCopyChoriKouteihyoLayer_lngGyotaiMenuGroup")) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoLayer_lngGyotaiMenuBumon"      value="<% cwStr(apRequestDataMap.GetStr("idCopyChoriKouteihyoLayer_lngGyotaiMenuBumon")) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoLayer_lngTenpo"                value="<% cwStr(apRequestDataMap.GetStr("idCopyChoriKouteihyoLayer_lngTenpo")) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoLayer_lngTenpoCode"            value="<% cwStr(aplngTenpoCd) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoLayer_lngTenpoMenuGroup"       value="<% cwStr(apRequestDataMap.GetStr("idCopyChoriKouteihyoLayer_lngTenpoMenuGroup")) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoLayer_lngTenpoMenuBumon"       value="<% cwStr(apRequestDataMap.GetStr("idCopyChoriKouteihyoLayer_lngTenpoMenuBumon")) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoLayer_lngMenuCodeShiteiMethod" value="<% cwStr(apRequestDataMap.GetStr("idCopyChoriKouteihyoLayer_lngMenuCodeShiteiMethod")) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoLayer_strMenuCodeFrom"         value="<% cwStr(apRequestDataMap.GetStr("idCopyChoriKouteihyoLayer_strMenuCodeFrom")) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoLayer_strMenuCodeTo"           value="<% cwStr(apRequestDataMap.GetStr("idCopyChoriKouteihyoLayer_strMenuCodeTo")) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoLayer_strMenuCode"             value="<% cwStr(apRequestDataMap.GetStr("idCopyChoriKouteihyoLayer_strMenuCode")) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoLayer_strMenuName"             value="<% cwStr(apRequestDataMap.GetStr("idCopyChoriKouteihyoLayer_strMenuName")) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoLayer_dateBaseDate"            value="<% cwStr(apRequestDataMap.GetStr("idCopyChoriKouteihyoLayer_dateBaseDate")) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoLayer_blnMenuBefore"           value="<% cwStr(apRequestDataMap.GetStr("idCopyChoriKouteihyoLayer_blnMenuBefore")) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoLayer_blnMenuCurrent"          value="<% cwStr(apRequestDataMap.GetStr("idCopyChoriKouteihyoLayer_blnMenuCurrent")) %>" />
<input type="hidden" id="hidCopyChoriKouteihyoLayer_blnMenuEnded"            value="<% cwStr(apRequestDataMap.GetStr("idCopyChoriKouteihyoLayer_blnMenuEnded")) %>" />
<%
End Sub

Sub asCreateHtml_CopyToInfo()
'************************************************************************
'*  関数名      : Sub asCreateHtml_CopyToInfo()
'*  機能概要    : 複写先情報のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
<div style="padding-top: 5px;">
    <%'複写先情報'%>
    <table width="720px">
    <tr>
        <td class="cell_header" width="100px">
            <% cwStr(cfIIf(aplngChouriKouteiKubun = P_CON_CHOURI_KBN_GYOTAI, "■複写先業態名", "■複写先店舗名")) %>
        </td>
        <td class="cell_field">
            <% cwStr(apstrTargetName) %>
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
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_NO_DATA
        '"検索データはありませんでした。"
        xMessage = MSG_INF007
    Case P_CON_RESULT_CODE_OTHER_DEL
        '"他ユーザによりデータが削除されています。調理工程表一覧画面から検索しなおしてください。"
        xMessage = afGetMessage(P_CON_RESULT_CODE_OTHER_DEL)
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
    
    '複写先情報
    Call asCreateHtml_CopyToInfo()
%>
<div class="messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
    <div class="forMessage" style="width:100%; text-align:center;"><% Response.Write xMessage %></div>
</div>
<input type="hidden" id="hidCopyChoriKouteihyoLayer_MeisaiResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>

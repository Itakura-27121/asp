<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk20/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : openPopupDetailLayer_ajax.asp
'*  機能概要    : 設定内容詳細確認レイヤの表示
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'*              : Rev 22.6.8   V2A9-488 トーホー様買掛システム（1次フェーズ）店舗毎単価対応 by 廣瀬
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
	apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId")
	apstrServerName             = cfGetServerName()
    aplngResultCode             = G_CON_RESULT_CODE_SUCCESSFUL

    '画面入力の読込
    Call asGetRequestParametersFromInput()

    Call csOutputLogDebug("MAIN(openPopupDetailLayer_ajax.asp)", "apstrKigyoShokuzaiCd=" & apstrKigyoShokuzaiCd, agblnDebugMode)
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase Then
        'メイン処理呼び出し
        Call asMain_MeisaiSearch()
        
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
    
    Call csOutputLogDebug("MAIN(openPopupDetailLayer_ajax.asp)", "設定内容詳細確認レイヤajax処理終了", agblnDebugMode)


Sub asGetRequestParametersFromInput()
'************************************************************************
'*  関数名      : Sub asGetRequestParametersFromInput()
'*  機能概要    : 画面からのパラメタ取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************

    aplngKensakuKijunKubun              = apRequestDataMap.GetLng("lngKensakuKijunKubun", P_CON_DISPLAY_SHOKUZAI_BASE)
	aplngKigyoCd						= apRequestDataMap.GetLng("lngKigyoCd", 0)
	apstrKigyoShokuzaiCd				= apRequestDataMap.GetStrNullToDefault("strKigyoShokuzaiCd", "")
    aplngShokuzaiID                     = apRequestDataMap.GetLng("lngShokuzaiID", 0)
    aplngGyotaiCd						= apRequestDataMap.GetLng("lngGyotaiCd", 0)
    aplngTenpoCd						= apRequestDataMap.GetLng("lngTenpoCd", 0)
	apdateKijunDate						= apRequestDataMap.GetStrNullToDefault("dateKijunDate", "9999/99/99")
    aplngZaikoExists                    = apRequestDataMap.GetLng("lngEnabledZaiko", 0)
    aplngRowIndex                       = apRequestDataMap.GetLng("lngRowIndex", 0)
    aplngApprovalStatus                 = apRequestDataMap.GetLng("lngApprovalStatus", 0)
    apblnIsPerTenpoTanka                = apRequestDataMap.GetBool("blnIsPerTenpoTanka")
End Sub


Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    
    If apblnIsError Then
        'エラー動作の確認
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If

    '--------------------------------------------------------
    'A.企業単位、店舗単位の設定情報の取得
    '--------------------------------------------------------
    If Not afGet_KigyoTenpoInformation() Then
        Exit Sub
    End If


    '--------------------------------------------------------
    ' B.食材個別情報の取得
    '--------------------------------------------------------
    If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then
        If Not afGet_ShokuzaiInformation_Tenpo() Then
            Exit Sub
        End If
    Else
        If Not afGet_ShokuzaiInformation_Gyotai() Then
            Exit Sub
        End If
    End If
    
End Sub


Function afGet_KigyoTenpoInformation()
'************************************************************************
'*  関数名      : afGet_KigyoTenpoInformation
'*  機能概要    : 企業、店舗単位の情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    afGet_KigyoTenpoInformation = False

    '--------------------------------------------------------
    '(1)使用食材設定区分
    '--------------------------------------------------------
    If Not afGet_ShokuzaiSetteiKubun() Then
        Exit Function
    End If

    '--------------------------------------------------------
    '(2)店舗単価使用設定
    '--------------------------------------------------------
    If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then
        '食材、店舗の場合
        If Not afGet_TenpoTankaUse_Tenpo() Then
            Exit Function
        End If
    Else
        '業態の場合
        If Not afGet_TenpoTankaUse_Gyotai() Then
            Exit Function
        End If
    End If

    afGet_KigyoTenpoInformation = True
End Function

Function afGet_ShokuzaiSetteiKubun()
'************************************************************************
'*  関数名      : afGet_ShokuzaiSetteiKubun
'*  機能概要    : 使用食材設定区分を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    afGet_ShokuzaiSetteiKubun = False
    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    If apstrWkComType = CON_SIIRE Then
        xSql = xSql & "  企業名称 "
    Else 
        xSql = xSql & "  '' AS 企業名称 "
    End If
    xSql = xSql & "  , 使用食材設定区分 "
    xSql = xSql & "FROM M_企業修正 WITH(NOLOCK) "
    If apstrWkComType = CON_SIIRE Then
        xSql = xSql & "  LEFT JOIN M_企業 WITH(NOLOCK) "
        xSql = xSql & "    ON  M_企業.企業CD = M_企業修正.企業CD "
    End If
    xSql = xSql & "WHERE "
    xSql = xSql & "  M_企業修正.企業CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)

    Set apShokuzaiSetteiKubun = cfSelectArrayData(xSql, xParameterList, "afGet_ShokuzaiSetteiKubun(openPopupDetailLayer_ajax.asp)")
    Select Case apShokuzaiSetteiKubun.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apShokuzaiSetteiKubun.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    afGet_ShokuzaiSetteiKubun = True
End Function


Function afGet_TenpoTankaUse_Tenpo()
'************************************************************************
'*  関数名      : afGet_TenpoTankaUse_Tenpo
'*  機能概要    : 店舗単価使用区分を取得（食材、店舗）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    afGet_TenpoTankaUse_Tenpo = False
    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  店舗名称 "
    If aplngShokuzaiID <> 0 Then
        xSql = xSql & "  , FC区分 "
        xSql = xSql & "  , 真FC区分 "
    Else
        xSql = xSql & "  , 0 AS FC区分 "
        xSql = xSql & "  , 0 AS 真FC区分 "
    End If
    xSql = xSql & "FROM M_店舗 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "      M_店舗.企業CD = ? "
    xSql = xSql & "  AND M_店舗.店舗CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)

    Set apTenpoTankaUse_Tenpo = cfSelectArrayData(xSql, xParameterList, "afGet_TenpoTankaUse_Tenpo(openPopupDetailLayer_ajax.asp)")
    Select Case apTenpoTankaUse_Tenpo.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apTenpoTankaUse_Tenpo.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    afGet_TenpoTankaUse_Tenpo = True
End Function


Function afGet_TenpoTankaUse_Gyotai()
'************************************************************************
'*  関数名      : afGet_TenpoTankaUse_Gyotai
'*  機能概要    : 店舗単価使用区分を取得（業態）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    afGet_TenpoTankaUse_Gyotai = False
    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  業態名称 "
    If aplngShokuzaiID <> 0 Then
        xSql = xSql & "  , ISNULL(店舗単価存在ﾌﾗｸﾞ, 0) AS 店舗単価存在ﾌﾗｸﾞ "
    Else
        xSql = xSql & "  , 0 AS 店舗単価存在ﾌﾗｸﾞ "
    End If
    xSql = xSql & "FROM M_業態 WITH(NOLOCK) "
    xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "    SELECT  "
    xSql = xSql & "      企業CD "
    xSql = xSql & "      , 業態CD "
    xSql = xSql & "      , MAX(FC区分) AS 店舗単価存在ﾌﾗｸﾞ "
    xSql = xSql & "  FROM M_店舗 WITH(NOLOCK) "
    xSql = xSql & "  GROUP BY "
    xSql = xSql & "    企業CD "
    xSql = xSql & "    , 業態CD "
    xSql = xSql & " ) AS TMP_店舗 "
    xSql = xSql & "   ON  TMP_店舗.企業CD = M_業態.企業CD "
    xSql = xSql & "   AND TMP_店舗.業態CD = M_業態.業態CD "
    xSql = xSql & "WHERE "
    xSql = xSql & "      M_業態.企業CD = ? "
    xSql = xSql & "  AND M_業態.業態CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)     '業態CD, numeric(4, 0)

    Set apTenpoTankaUse_Gyotai = cfSelectArrayData(xSql, xParameterList, "afGet_TenpoTankaUse_Gyotai(openPopupDetailLayer_ajax.asp)")
    Select Case apTenpoTankaUse_Gyotai.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apTenpoTankaUse_Gyotai.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    afGet_TenpoTankaUse_Gyotai = True
End Function


Function afGet_ShokuzaiInformation_Tenpo()
'************************************************************************
'*  関数名      : afGet_ShokuzaiInformation_Tenpo
'*  機能概要    : 食材情報取得（店舗／食材ベース）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    afGet_ShokuzaiInformation_Tenpo = False
    
    apblnKigyoShokuzaiMasterExist = False
    '--------------------------------------------------------
    '(1-1)企業食材マスタ関連項目の取得(半製品の場合)
    '--------------------------------------------------------
    If aplngShokuzaiID = 0 Then
        If Not afGet_KigyoShokuzaiMaster() Then
            Exit Function
        End If
        apblnKigyoShokuzaiMasterExist = True
    '--------------------------------------------------------
    '(1-2)食材マスタ関連項目の取得(食材の場合)
    '--------------------------------------------------------
    Else
        '①企業食材マスタに紐づく業者食材の件数を取得
        If Not afGet_GyoshaShokuzaiCount() Then
            Exit Function
        End If
        If apGyoshaShokuzaiCount.firstdata > 1 Then
            '②食材仕入先設定の設定情報を取得（企業の日付も取得するため実行はする）
            If Not afGet_ShokuzaiShiiresakiConfig_Tenpo() Then
                Exit Function
            End If
        End If
        '③食材マスタ情報を取得
        If Not afGet_GyoshaShokuzaiMaster() Then
            Exit Function
        End If

        '④店舗価格マスタ情報を取得　※企業食材マスタが存在する場合のみ
        If cLng(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_KIGYOMASTAREXISTFLAG, 0)) = 1 Then
            apblnKigyoShokuzaiMasterExist = True
            If Not afGet_TenpoShiireTanka_Tenpo() Then
                Exit Function
            End If
            If Not afGet_TenpoShiireTankaHasu_Tenpo() Then
                Exit Function
            End If
        End If
    End If

    '--------------------------------------------------------
    '(1-3)現在適用されている単価を取得
    '--------------------------------------------------------
    If Not afGet_UsingTanka_Tenpo() Then
        Exit Function
    End If

    '--------------------------------------------------------
    '(2)食材使用可否・取扱終了設定関連項目の取得　※M_企業食材が存在する場合のみ
    '--------------------------------------------------------
    If apblnKigyoShokuzaiMasterExist Then
        If Not afGet_ShokuzaiUseOnOff_Tenpo() Then
            Exit Function
        End If
    End If

    '--------------------------------------------------------
    '(3)ｵｰﾀﾞｰﾌﾞｯｸマスタ関連項目の取得　※企業ログイン時はM_企業食材が存在する場合のみ
    '--------------------------------------------------------
    If apstrWkComType = CON_HONBU And apblnKigyoShokuzaiMasterExist = False Then
        '本部ログインでM_企業マスタなしの場合はやらない
    Else
        If Not afGet_OrderBook_Tenpo() Then
            Exit Function
        End If
    End If

    afGet_ShokuzaiInformation_Tenpo = True
    
End Function

Function afGet_ShokuzaiInformation_Gyotai()
'************************************************************************
'*  関数名      : afGet_ShokuzaiInformation_Gyotai
'*  機能概要    : 食材情報取得（業態ベース）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    afGet_ShokuzaiInformation_Gyotai = False
    
    apblnKigyoShokuzaiMasterExist = False
    '--------------------------------------------------------
    '(1-1)企業食材マスタ関連項目の取得(半製品の場合)
    '--------------------------------------------------------
    If aplngShokuzaiID = 0 Then
        If Not afGet_KigyoShokuzaiMaster() Then
            Exit Function
        End If
        apblnKigyoShokuzaiMasterExist = True
    '--------------------------------------------------------
    '(1-2)食材マスタ関連項目の取得(食材の場合)
    '--------------------------------------------------------
    Else
        '①企業食材マスタに紐づく業者食材の件数を取得
        If Not afGet_GyoshaShokuzaiCount() Then
            Exit Function
        End If
        
        If apGyoshaShokuzaiCount.firstdata > 1 Then
            '②食材仕入先設定の設定情報を取得　※[①の結果] > 1の場合のみ
            If Not afGet_ShokuzaiShiiresakiConfig_Gyotai() Then
                Exit Function
            End If
        End If

        '③食材マスタ情報を取得
        If Not afGet_GyoshaShokuzaiMaster() Then
            Exit Function
        End If

        '④店舗価格マスタ情報を取得　※企業食材マスタが存在する場合のみ
        If cLng(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_KIGYOMASTAREXISTFLAG, 0)) = 1 Then
            apblnKigyoShokuzaiMasterExist = True
            If Not afGet_TenpoShiireTanka_Gyotai() Then
                Exit Function
            End If
            If Not afGet_TenpoShiireTankaHasu_Gyotai() Then
                Exit Function
            End If
        End If
    End If
    '--------------------------------------------------------
    '(1-3)現在適用されている単価を取得
    '--------------------------------------------------------
    If Not afGet_UsingTanka_Gyotai() Then
        Exit Function
    End If
    
    '--------------------------------------------------------
    '(2)食材使用可否・取扱終了設定関連項目の取得　※M_企業食材が存在する場合のみ
    '--------------------------------------------------------
    If apblnKigyoShokuzaiMasterExist Then
        If Not afGet_ShokuzaiUseOnOff_Gyotai() Then
            Exit Function
        End If
    End If
    '--------------------------------------------------------
    '(3)ｵｰﾀﾞｰﾌﾞｯｸマスタ関連項目の取得　※企業ログイン時はM_企業食材が存在する場合のみ
    '--------------------------------------------------------
    If apstrWkComType = CON_HONBU And apblnKigyoShokuzaiMasterExist = False Then
        '本部ログインでM_企業食材マスタなしの場合はやらない
    Else
        If Not afGet_OrderBook_Gyotai() Then
            Exit Function
        End If
    End If

    afGet_ShokuzaiInformation_Gyotai = True
    
End Function


Function afGet_KigyoShokuzaiMaster()
'************************************************************************
'*  関数名      : afGet_KigyoShokuzaiMaster
'*  機能概要    : 企業食材マスタ関連項目の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 関数内で業態／店舗の判断を実施
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    afGet_KigyoShokuzaiMaster = False
    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  M_企業食材.企業食材名称 "
    xSql = xSql & "  , M_企業食材.配送区分 "
    xSql = xSql & "  , ISNULL(WK_配送店舗.店舗CD, 0) AS 店舗CD "
    If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then
        xSql = xSql & "  , ISNULL(WK_配送店舗.店舗名称, '') AS 店舗名称 "
    Else
        xSql = xSql & "  , CASE WHEN M_企業食材.配送区分 = 0 "
        xSql = xSql & "         THEN ISNULL(WK_配送店舗.店舗名称, '') "
        xSql = xSql & "         ELSE '店舗設定' "
        xSql = xSql & "    END AS 店舗名称 "
    End If
    xSql = xSql & "  , M_企業食材.半製品取扱開始日 "
    xSql = xSql & "  , M_企業食材.半製品取扱終了日 "
    xSql = xSql & "  , M_企業食材.新半製品開始日 "
    xSql = xSql & "  , CASE WHEN M_企業食材.新半製品開始日 > ? THEN M_企業食材.半製品原価 "
    xSql = xSql & "                                            ELSE M_企業食材.新半製品原価 "
    xSql = xSql & "    END AS 半製品原価 "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    xSql = xSql & "  , M_企業食材.新振替単価開始日 "
    xSql = xSql & "  , M_企業食材.振替単価 "
    xSql = xSql & "  , M_企業食材.振替単価適用区分 "
    xSql = xSql & "  , M_企業食材.本部在庫単位 "
    xSql = xSql & "  , M_企業食材.本部発注単位 "
    xSql = xSql & "  , M_企業食材.本部入数 "
    xSql = xSql & "  , 1 AS 企業食材マスタ存在ﾌﾗｸﾞ "
    xSql = xSql & "  , WK_単価単位.単位名称 AS 単価単位名称 "
    xSql = xSql & "  , WK_発注単位.単位名称 AS 発注単位名称 "
    xSql = xSql & "FROM M_企業食材 "
    If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then
        xSql = xSql & "  LEFT JOIN M_配送店舗設定 "
        xSql = xSql & "    ON M_配送店舗設定.企業CD = M_企業食材.企業CD "
        xSql = xSql & "    AND M_配送店舗設定.店舗CD = ? "
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
        xSql = xSql & "  LEFT JOIN M_店舗 AS WK_配送店舗 "
        xSql = xSql & "    ON WK_配送店舗.企業CD = M_企業食材.企業CD "
        xSql = xSql & "    AND WK_配送店舗.店舗CD = CASE "
        xSql = xSql & "      WHEN M_企業食材.配送区分 = 0 "
        xSql = xSql & "      THEN M_企業食材.配送部門CD "
        xSql = xSql & "      ELSE ISNULL(M_配送店舗設定.配送部門CD, 0) "
        xSql = xSql & "      END "
    Else
        xSql = xSql & "  LEFT JOIN M_店舗 AS WK_配送店舗 "
        xSql = xSql & "    ON WK_配送店舗.企業CD = M_企業食材.企業CD "
        xSql = xSql & "    AND WK_配送店舗.店舗CD = M_企業食材.配送部門CD "
    End If
    xSql = xSql & "  LEFT JOIN M_単位 AS WK_単価単位 WITH (NOLOCK) "
    xSql = xSql & "    ON WK_単価単位.単位CD = M_企業食材.本部在庫単位 "
    xSql = xSql & "  LEFT JOIN M_単位 AS WK_発注単位 WITH (NOLOCK) "
    xSql = xSql & "    ON WK_発注単位.単位CD = M_企業食材.本部発注単位 "
    xSql = xSql & "WHERE "
    xSql = xSql & "      M_企業食材.企業CD = ? "
    xSql = xSql & "  AND M_企業食材.企業食材CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)    '企業食材CD, varchar(13)

    Set apKigyoShokuzaiMaster = cfSelectArrayData(xSql, xParameterList, "afGet_KigyoShokuzaiMaster(openPopupDetailLayer_ajax.asp)")
    Select Case apKigyoShokuzaiMaster.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apKigyoShokuzaiMaster.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    afGet_KigyoShokuzaiMaster = True

End Function
    

Function afGet_GyoshaShokuzaiCount()
'************************************************************************
'*  関数名      : afGet_GyoshaShokuzaiCount
'*  機能概要    : 企業食材に紐づく業者食材数取得（業態、店舗の使い分けは無し）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    afGet_GyoshaShokuzaiCount = False
    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  COUNT(*) "
    xSql = xSql & "FROM M_業者企業食材 "
    xSql = xSql & "  LEFT JOIN M_業者企業食材_単価 "
    xSql = xSql & "    ON  M_業者企業食材_単価.食材ID = M_業者企業食材.食材ID "
    xSql = xSql & "WHERE "
    xSql = xSql & "  EXISTS ( "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      * "
    xSql = xSql & "    FROM M_業者企業食材 AS TMP "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      TMP.食材ID = ? "
    Call xParameterList.AddNumeric(aplngShokuzaiID, 12, 0)          '食材ID, numeric(12, 0)
    xSql = xSql & "      AND TMP.企業CD = M_業者企業食材.企業CD "
    xSql = xSql & "      AND TMP.企業食材CD = M_業者企業食材.企業食材CD "
    xSql = xSql & "  ) "

    Set apGyoshaShokuzaiCount = cfSelectArrayData(xSql, xParameterList, "afGet_GyoshaShokuzaiCount(openPopupDetailLayer_ajax.asp)")
    Select Case apGyoshaShokuzaiCount.Code
    Case SQL_SUCCESS
        '正常、処理続行
    Case Else
        'SQL_DATA_NONE、SQL_NG
        If apGyoshaShokuzaiCount.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    afGet_GyoshaShokuzaiCount = True

End Function


Function afGet_ShokuzaiShiiresakiConfig_Tenpo()
'************************************************************************
'*  関数名      : afGet_ShokuzaiShiiresakiConfig_Tenpo
'*  機能概要    : 食材仕入先設定の設定情報を取得（店舗、食材）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    afGet_ShokuzaiShiiresakiConfig_Tenpo = False
    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    ISNULL(WK_新店舗食材.新仕入先開始日, "
    xSql = xSql & "      ISNULL(WK_旧店舗食材.新仕入先開始日, "
    xSql = xSql & "        ISNULL(WK_新地区食材.新仕入先開始日, "
    xSql = xSql & "          ISNULL(WK_旧地区食材.新仕入先開始日, "
    xSql = xSql & "            ISNULL(WK_新企業食材.新仕入先開始日, "
    xSql = xSql & "              ISNULL(WK_旧企業食材.新仕入先開始日, '9999/99/99' "
    xSql = xSql & "              ) "
    xSql = xSql & "            ) "
    xSql = xSql & "          ) "
    xSql = xSql & "        ) "
    xSql = xSql & "      ) "
    xSql = xSql & "    ) "
    xSql = xSql & "    AS 新仕入先開始日 "
    xSql = xSql & "  , ISNULL(WK_新店舗食材.食材ID, "
    xSql = xSql & "      ISNULL(WK_旧店舗食材.食材ID, "
    xSql = xSql & "        ISNULL(WK_新地区食材.食材ID, "
    xSql = xSql & "          ISNULL(WK_旧地区食材.食材ID, "
    xSql = xSql & "            ISNULL(WK_新企業食材.食材ID, "
    xSql = xSql & "              ISNULL(WK_旧企業食材.食材ID, 0 "
    xSql = xSql & "              ) "
    xSql = xSql & "            ) "
    xSql = xSql & "          ) "
    xSql = xSql & "        ) "
    xSql = xSql & "      ) "
    xSql = xSql & "    ) "
    xSql = xSql & "    AS 食材ID "
    xSql = xSql & "  , ISNULL(WK_新店舗食材.食材ID枝番, "
    xSql = xSql & "      ISNULL(WK_旧店舗食材.食材ID枝番, "
    xSql = xSql & "        ISNULL(WK_新地区食材.食材ID枝番, "
    xSql = xSql & "          ISNULL(WK_旧地区食材.食材ID枝番, "
    xSql = xSql & "            ISNULL(WK_新企業食材.食材ID枝番, "
    xSql = xSql & "              ISNULL(WK_旧企業食材.食材ID枝番, 0 "
    xSql = xSql & "              ) "
    xSql = xSql & "            ) "
    xSql = xSql & "          ) "
    xSql = xSql & "        ) "
    xSql = xSql & "      ) "
    xSql = xSql & "    ) "
    xSql = xSql & "    AS 食材ID枝番 "
    xSql = xSql & "FROM "
    xSql = xSql & "  M_業者企業食材 "
    xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      M_企業食材.企業CD "
    xSql = xSql & "      , M_企業食材.企業食材CD "
    xSql = xSql & "      , M_企業食材.旧食材ID AS 食材ID "
    xSql = xSql & "      , 1 AS 食材ID枝番 "
    xSql = xSql & "      , M_企業食材.新仕入先開始日 "
    xSql = xSql & "    FROM "
    xSql = xSql & "      M_企業食材 WITH (NOLOCK) "
    xSql = xSql & "  ) AS WK_旧企業食材 "
    xSql = xSql & "    ON WK_旧企業食材.企業CD = M_業者企業食材.企業CD "
    xSql = xSql & "    AND WK_旧企業食材.企業食材CD = M_業者企業食材.企業食材CD "
    xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      M_企業食材.企業CD "
    xSql = xSql & "      , M_企業食材.企業食材CD "
    xSql = xSql & "      , M_企業食材.新食材ID AS 食材ID "
    xSql = xSql & "      , 1 AS 食材ID枝番 "
    xSql = xSql & "      , M_企業食材.新仕入先開始日 "
    xSql = xSql & "    FROM "
    xSql = xSql & "      M_企業食材 WITH (NOLOCK) "
    xSql = xSql & "  ) AS WK_新企業食材 "
    xSql = xSql & "    ON WK_新企業食材.企業CD = M_業者企業食材.企業CD "
    xSql = xSql & "    AND WK_新企業食材.企業食材CD = M_業者企業食材.企業食材CD "
    xSql = xSql & "    AND WK_新企業食材.新仕入先開始日 <= ? "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      M_食材地区単価.企業CD "
    xSql = xSql & "      , M_食材地区単価.企業食材CD "
    xSql = xSql & "      , M_食材地区単価.旧食材ID AS 食材ID "
    xSql = xSql & "      , M_食材地区単価.旧食材ID枝番 AS 食材ID枝番 "
    xSql = xSql & "      , M_食材地区単価.新仕入先開始日 "
    xSql = xSql & "    FROM "
    xSql = xSql & "      M_食材地区単価 WITH (NOLOCK) "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      EXISTS ( "
    xSql = xSql & "        SELECT "
    xSql = xSql & "          * "
    xSql = xSql & "        FROM "
    xSql = xSql & "          M_店舗 "
    xSql = xSql & "        WHERE "
    xSql = xSql & "          M_店舗.企業CD = M_食材地区単価.企業CD "
    xSql = xSql & "          AND M_店舗.地区CD = M_食材地区単価.地区CD "
    xSql = xSql & "          AND M_店舗.店舗CD = ? "
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "      ) "
    xSql = xSql & "  ) AS WK_旧地区食材 "
    xSql = xSql & "    ON WK_旧地区食材.企業CD = M_業者企業食材.企業CD "
    xSql = xSql & "    AND WK_旧地区食材.企業食材CD = M_業者企業食材.企業食材CD "
    xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      M_食材地区単価.企業CD "
    xSql = xSql & "      , M_食材地区単価.企業食材CD "
    xSql = xSql & "      , M_食材地区単価.新食材ID AS 食材ID "
    xSql = xSql & "      , M_食材地区単価.新食材ID枝番 AS 食材ID枝番 "
    xSql = xSql & "      , M_食材地区単価.新仕入先開始日 "
    xSql = xSql & "    FROM "
    xSql = xSql & "      M_食材地区単価 WITH (NOLOCK) "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      EXISTS ( "
    xSql = xSql & "        SELECT "
    xSql = xSql & "          * "
    xSql = xSql & "        FROM "
    xSql = xSql & "          M_店舗 "
    xSql = xSql & "        WHERE "
    xSql = xSql & "          M_店舗.企業CD = M_食材地区単価.企業CD "
    xSql = xSql & "          AND M_店舗.地区CD = M_食材地区単価.地区CD "
    xSql = xSql & "          AND M_店舗.店舗CD = ? "
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "      ) "
    xSql = xSql & "  ) AS WK_新地区食材 "
    xSql = xSql & "    ON WK_新地区食材.企業CD = M_業者企業食材.企業CD "
    xSql = xSql & "    AND WK_新地区食材.企業食材CD = M_業者企業食材.企業食材CD "
    xSql = xSql & "    AND WK_新地区食材.新仕入先開始日 <= ? "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      M_食材店舗単価.企業CD "
    xSql = xSql & "      , M_食材店舗単価.企業食材CD "
    xSql = xSql & "      , M_食材店舗単価.旧食材ID AS 食材ID "
    xSql = xSql & "      , M_食材店舗単価.旧食材ID枝番 AS 食材ID枝番 "
    xSql = xSql & "      , M_食材店舗単価.新仕入先開始日 "
    xSql = xSql & "    FROM "
    xSql = xSql & "      M_食材店舗単価 WITH (NOLOCK) "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      EXISTS ( "
    xSql = xSql & "        SELECT "
    xSql = xSql & "          * "
    xSql = xSql & "        FROM "
    xSql = xSql & "          M_店舗 "
    xSql = xSql & "        WHERE "
    xSql = xSql & "          M_店舗.企業CD = M_食材店舗単価.企業CD "
    xSql = xSql & "          AND M_店舗.店舗CD = M_食材店舗単価.店舗CD "
    xSql = xSql & "          AND M_店舗.店舗CD = ? "
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "      ) "
    xSql = xSql & "  ) AS WK_旧店舗食材 "
    xSql = xSql & "    ON WK_旧店舗食材.企業CD = M_業者企業食材.企業CD "
    xSql = xSql & "    AND WK_旧店舗食材.企業食材CD = M_業者企業食材.企業食材CD "
    xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      M_食材店舗単価.企業CD "
    xSql = xSql & "      , M_食材店舗単価.企業食材CD "
    xSql = xSql & "      , M_食材店舗単価.新食材ID AS 食材ID "
    xSql = xSql & "      , M_食材店舗単価.新食材ID枝番 AS 食材ID枝番 "
    xSql = xSql & "      , M_食材店舗単価.新仕入先開始日 "
    xSql = xSql & "    FROM "
    xSql = xSql & "      M_食材店舗単価 WITH (NOLOCK) "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      EXISTS ( "
    xSql = xSql & "        SELECT "
    xSql = xSql & "          * "
    xSql = xSql & "        FROM "
    xSql = xSql & "          M_店舗 "
    xSql = xSql & "        WHERE "
    xSql = xSql & "          M_店舗.企業CD = M_食材店舗単価.企業CD "
    xSql = xSql & "          AND M_店舗.店舗CD = M_食材店舗単価.店舗CD "
    xSql = xSql & "          AND M_店舗.店舗CD = ? "
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "      ) "
    xSql = xSql & "  ) AS WK_新店舗食材 "
    xSql = xSql & "    ON WK_新店舗食材.企業CD = M_業者企業食材.企業CD "
    xSql = xSql & "    AND WK_新店舗食材.企業食材CD = M_業者企業食材.企業食材CD "
    xSql = xSql & "    AND WK_新店舗食材.新仕入先開始日 <= ? "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    xSql = xSql & "WHERE "
    xSql = xSql & "    M_業者企業食材.企業CD = ? "
    xSql = xSql & "    AND M_業者企業食材.企業食材CD = ? "
    xSql = xSql & "    AND M_業者企業食材.食材ID = ? "

    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)    '企業食材CD, varchar(13)
    Call xParameterList.AddNumeric(aplngShokuzaiID, 12, 0)      '食材ID, numeric(12, 0)


    Set apShokuzaiShiiresakiConfig_Tenpo = cfSelectArrayData(xSql, xParameterList, "afGet_ShokuzaiShiiresakiConfig_Tenpo(openPopupDetailLayer_ajax.asp)")
    Select Case apShokuzaiShiiresakiConfig_Tenpo.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apShokuzaiShiiresakiConfig_Tenpo.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    afGet_ShokuzaiShiiresakiConfig_Tenpo = True

End Function


Function afGet_ShokuzaiShiiresakiConfig_Gyotai()
'************************************************************************
'*  関数名      : afGet_ShokuzaiShiiresakiConfig_Gyotai
'*  機能概要    : 食材仕入先設定の設定情報を取得（業態）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    afGet_ShokuzaiShiiresakiConfig_Gyotai = False
    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  ISNULL(WK_新企業食材.新仕入先開始日, ISNULL(WK_旧企業食材.新仕入先開始日, '9999/99/99')) AS 新仕入先開始日 "
    xSql = xSql & "  , ISNULL(WK_新企業食材.食材ID, ISNULL(WK_旧企業食材.食材ID, 0)) AS 食材ID "
    xSql = xSql & "  , 1 AS 食材ID枝番 "
    xSql = xSql & "  , CASE WHEN WK_地区食材.食材ID IS NULL "
    xSql = xSql & "         THEN 0 "
    xSql = xSql & "         ELSE 1 "
    xSql = xSql & "    END AS 地区設定存在ﾌﾗｸﾞ "
    xSql = xSql & "  , CASE WHEN WK_店舗食材.食材ID IS NULL "
    xSql = xSql & "         THEN 0 "
    xSql = xSql & "         ELSE 1 "
    xSql = xSql & "    END AS 店舗設定存在ﾌﾗｸﾞ "
    xSql = xSql & "FROM M_業者企業食材 WITH (NOLOCK) "
    xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "    SELECT "
    xSql = xSql & "       M_企業食材.企業CD "
    xSql = xSql & "      , M_企業食材.企業食材CD "
    xSql = xSql & "      , M_企業食材.旧食材ID AS 食材ID "
    xSql = xSql & "      , M_企業食材.新仕入先開始日 "
    xSql = xSql & "    FROM M_企業食材 WITH (NOLOCK) "
    xSql = xSql & "  ) AS WK_旧企業食材 "
    xSql = xSql & "    ON WK_旧企業食材.企業CD = M_業者企業食材.企業CD "
    xSql = xSql & "    AND WK_旧企業食材.企業食材CD = M_業者企業食材.企業食材CD "
    xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "    SELECT "
    xSql = xSql & "       M_企業食材.企業CD "
    xSql = xSql & "      , M_企業食材.企業食材CD "
    xSql = xSql & "      , M_企業食材.新食材ID AS 食材ID "
    xSql = xSql & "      , M_企業食材.新仕入先開始日 "
    xSql = xSql & "    FROM M_企業食材 WITH (NOLOCK) "
    xSql = xSql & "  ) AS WK_新企業食材 "
    xSql = xSql & "    ON WK_新企業食材.企業CD = M_業者企業食材.企業CD "
    xSql = xSql & "    AND WK_新企業食材.企業食材CD = M_業者企業食材.企業食材CD "
    xSql = xSql & "    AND WK_新企業食材.新仕入先開始日 <= ? "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    xSql = xSql & "  LEFT JOIN M_食材地区単価一覧 AS WK_地区食材 WITH (NOLOCK) "
    xSql = xSql & "    ON WK_地区食材.企業CD = M_業者企業食材.企業CD "
    xSql = xSql & "    AND WK_地区食材.企業食材CD = M_業者企業食材.企業食材CD "
    xSql = xSql & "    AND EXISTS ( "
    xSql = xSql & "      SELECT "
    xSql = xSql & "        * "
    xSql = xSql & "      FROM M_店舗 WITH (NOLOCK) "
    xSql = xSql & "      WHERE "
    xSql = xSql & "        M_店舗.企業CD = WK_地区食材.企業CD "
    xSql = xSql & "        AND M_店舗.地区CD = WK_地区食材.地区CD "
    xSql = xSql & "        AND M_店舗.業態CD = ? "
    Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)     '業態CD, numeric(4, 0)
    xSql = xSql & "    ) "
    xSql = xSql & "  LEFT JOIN M_食材店舗単価一覧 AS WK_店舗食材 WITH (NOLOCK) "
    xSql = xSql & "    ON WK_店舗食材.企業CD = M_業者企業食材.企業CD "
    xSql = xSql & "    AND WK_店舗食材.企業食材CD = M_業者企業食材.企業食材CD "
    xSql = xSql & "    AND EXISTS ( "
    xSql = xSql & "      SELECT "
    xSql = xSql & "        * "
    xSql = xSql & "      FROM M_店舗 WITH (NOLOCK) "
    xSql = xSql & "      WHERE "
    xSql = xSql & "        M_店舗.企業CD = WK_店舗食材.企業CD "
    xSql = xSql & "        AND M_店舗.店舗CD = WK_店舗食材.店舗CD "
    xSql = xSql & "        AND M_店舗.業態CD = ? "
    Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)     '業態CD, numeric(4, 0)
    xSql = xSql & "    ) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  M_業者企業食材.企業CD = ? "
    xSql = xSql & "  AND M_業者企業食材.企業食材CD = ? "
    xSql = xSql & "  AND M_業者企業食材.食材ID = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)    '企業食材CD, varchar(13)
    Call xParameterList.AddNumeric(aplngShokuzaiID, 12, 0)      '食材ID, numeric(12, 0)

    Set apShokuzaiShiiresakiConfig_Gyotai = cfSelectArrayData(xSql, xParameterList, "afGet_ShokuzaiShiiresakiConfig_Gyotai(openPopupDetailLayer_ajax.asp)")
    Select Case apShokuzaiShiiresakiConfig_Gyotai.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apShokuzaiShiiresakiConfig_Gyotai.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    afGet_ShokuzaiShiiresakiConfig_Gyotai = True

End Function


Function afGet_GyoshaShokuzaiMaster()
'************************************************************************
'*  関数名      : afGet_GyoshaShokuzaiMaster
'*  機能概要    : 業者食材マスタを取得（店舗／業態）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    afGet_GyoshaShokuzaiMaster = False
    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  ISNULL(M_企業食材.企業食材CD, ISNULL(M_業者企業食材.企業食材CD, '未設定')) AS 企業食材CD "
    xSql = xSql & "  , ISNULL(M_企業食材.企業食材名称, M_業者企業食材.企業食材名称) AS 企業食材名称 "
    xSql = xSql & "  , M_業者企業食材.業者食材CD "
    xSql = xSql & "  , M_業者企業食材.業者CD AS 仕入先CD "
    xSql = xSql & "  , M_仕入先.仕入先名称 "
    xSql = xSql & "  , CASE WHEN WK_承認履歴.ステータス  IS NOT NULL THEN WK_承認履歴.ステータス "
    xSql = xSql & "         WHEN M_業者企業食材.企業反映日付 IS NULL THEN 0 "
    xSql = xSql & "         WHEN ISNULL(M_業者企業食材.企業反映日付, '9999/99/99') < ISNULL(M_業者企業食材.修正日付, M_業者企業食材.登録日付) THEN 1 "
    xSql = xSql & "         ELSE 2 "
    xSql = xSql & "    END AS 承認ステータス "
    xSql = xSql & "  , ISNULL(M_企業食材.配送区分, 0) AS 配送区分 "
    If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then
        xSql = xSql & "  ,CASE WHEN M_企業食材.配送区分 = 1  AND ISNULL(M_配送店舗設定.配送部門CD, 0) <> 0 "
        xSql = xSql & "        THEN M_配送店舗設定.配送部門CD "
        xSql = xSql & "        WHEN M_企業食材.配送区分 <> 1 AND M_企業食材.配送部門CD <> 0 "
        xSql = xSql & "        THEN M_企業食材.配送部門CD "
        xSql = xSql & "        ELSE 0 "
        xSql = xSql & "   END AS 配送部門CD "
    Else
        xSql = xSql & "  ,CASE WHEN M_企業食材.配送区分 <> 1 AND M_企業食材.配送部門CD <> 0 "
        xSql = xSql & "        THEN M_企業食材.配送部門CD "
        xSql = xSql & "        ELSE 0 "
        xSql = xSql & "   END AS 配送部門CD "
    End If
    xSql = xSql & "  , WK_配送店舗.店舗名称 AS 配送部門名 "
    xSql = xSql & "  , M_業者企業食材.取扱開始日 "
    xSql = xSql & "  , M_業者企業食材.取扱終了日 "
    xSql = xSql & "  , M_業者企業食材.新単価開始日 "
    If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then
        xSql = xSql & "  , CASE WHEN M_企業仕入先.店舗毎単価使用区分 = 1 "
        xSql = xSql & "    AND ISNULL(M_業者企業食材_店舗毎.適用開始日, '') <> '' "
        xSql = xSql & "    AND M_業者企業食材_店舗毎.適用開始日 <= ? "
        xSql = xSql & "    AND ? <= M_業者企業食材_店舗毎.適用終了日 "
        xSql = xSql & "      THEN CASE WHEN M_業者企業食材_店舗毎.新単価開始日 <= ? "
        xSql = xSql & "        THEN M_業者企業食材_店舗毎.本部新売価 "
        xSql = xSql & "        ELSE M_業者企業食材_店舗毎.本部旧売価 "
        xSql = xSql & "      END "
        xSql = xSql & "      ELSE CASE WHEN M_業者企業食材.新単価開始日 <= ? "
        xSql = xSql & "        THEN M_業者企業食材.本部新売価 "
        xSql = xSql & "        ELSE M_業者企業食材.本部旧売価 "
        xSql = xSql & "      END "
        xSql = xSql & "  END AS 本部売価 "
        Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
        Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
        Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
        Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
        xSql = xSql & "  , CASE WHEN M_企業仕入先.店舗毎単価使用区分 = 1 "
        xSql = xSql & "    AND ISNULL(M_業者企業食材_店舗毎.適用開始日, '') <> '' "
        xSql = xSql & "    AND M_業者企業食材_店舗毎.適用開始日 <= ? "
        xSql = xSql & "    AND ? <= M_業者企業食材_店舗毎.適用終了日 "
        xSql = xSql & "      THEN CASE WHEN M_業者企業食材_店舗毎.新単価開始日 <= ? "
        xSql = xSql & "        THEN M_業者企業食材_店舗毎.店舗新売価 "
        xSql = xSql & "        ELSE M_業者企業食材_店舗毎.店舗旧売価 "
        xSql = xSql & "      END "
        xSql = xSql & "      ELSE CASE WHEN M_業者企業食材.新単価開始日 <= ? "
        xSql = xSql & "        THEN M_業者企業食材.店舗新売価 "
        xSql = xSql & "        ELSE M_業者企業食材.店舗旧売価 "
        xSql = xSql & "      END "
        xSql = xSql & "  END AS 店舗売価 "
        Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
        Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
        Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
        Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
        xSql = xSql & "  , CASE WHEN M_企業仕入先.店舗毎単価使用区分 = 1 "
        xSql = xSql & "    AND ISNULL(M_業者企業食材_店舗毎.適用開始日, '') <> '' "
        xSql = xSql & "    AND M_業者企業食材_店舗毎.適用開始日 <= ? "
        xSql = xSql & "    AND ? <= M_業者企業食材_店舗毎.適用終了日 "
        xSql = xSql & "      THEN CASE WHEN M_業者企業食材_店舗毎.新単価開始日 <= ? "
        xSql = xSql & "        THEN M_業者企業食材_店舗毎.店舗新単価適用区分 "
        xSql = xSql & "        ELSE M_業者企業食材_店舗毎.店舗旧単価適用区分 "
        xSql = xSql & "      END "
        xSql = xSql & "      ELSE CASE WHEN M_業者企業食材.新単価開始日 <= ? "
        xSql = xSql & "        THEN M_業者企業食材.店舗新単価適用区分 "
        xSql = xSql & "        ELSE M_業者企業食材.店舗旧単価適用区分 "
        xSql = xSql & "      END "
        xSql = xSql & "  END AS 店舗単価適用区分 "
        Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
        Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
        Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
        Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    Else
        xSql = xSql & "  , CASE WHEN M_業者企業食材.新単価開始日 > ? THEN M_業者企業食材.本部旧売価 ELSE M_業者企業食材.本部新売価 END AS 本部売価 "
        Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
        xSql = xSql & "  , CASE WHEN M_業者企業食材.新単価開始日 > ? THEN M_業者企業食材.店舗旧売価 ELSE M_業者企業食材.店舗新売価 END AS 店舗売価 "
        Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
        xSql = xSql & "  , CASE WHEN M_業者企業食材.新単価開始日 > ? THEN M_業者企業食材.店舗旧単価適用区分 ELSE M_業者企業食材.店舗新単価適用区分 END AS 店舗単価適用区分"
        Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    End If
    xSql = xSql & "  , M_業者企業食材.単価単位 "
    xSql = xSql & "  , M_業者企業食材.発注入数 "
    xSql = xSql & "  , M_業者企業食材.発注単位 "
    xSql = xSql & "  , ISNULL(WK_単位1価.単位名称, '') AS 発注単位名称 "
    xSql = xSql & "  , ISNULL(WK_食材2価.食材ID, 0) AS 食材ID２価 "
    xSql = xSql & "  , ISNULL(CASE WHEN WK_食材2価.新単価開始日 > ? THEN WK_食材2価.本部旧売価 ELSE WK_食材2価.本部新売価 END, 0) AS 本部売価２価 "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    xSql = xSql & "  , ISNULL(CASE WHEN WK_食材2価.新単価開始日 > ? THEN WK_食材2価.店舗旧売価 ELSE WK_食材2価.店舗新売価 END, 0) AS 店舗売価２価 "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    xSql = xSql & "  , ISNULL(CASE WHEN WK_食材2価.新単価開始日 > ? THEN WK_食材2価.店舗旧単価適用区分 ELSE WK_食材2価.店舗新単価適用区分 END, 0) AS 店舗単価適用区分２価 "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    xSql = xSql & "  , ISNULL(WK_食材2価.発注入数, 0) AS 発注入数２価 "
    xSql = xSql & "  , ISNULL(WK_食材2価.発注単位, 0) AS 発注単位２価 "
    xSql = xSql & "  , ISNULL(WK_単位2価.単位名称, '') AS 発注単位名称２価 "
    xSql = xSql & "  , ISNULL(WK_食材3価.食材ID, 0) AS 食材ID３価 "
    xSql = xSql & "  , ISNULL(CASE WHEN WK_食材3価.新単価開始日 > ? THEN WK_食材3価.本部旧売価 ELSE WK_食材3価.本部新売価 END, 0) AS 本部売価３価 "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    xSql = xSql & "  , ISNULL(CASE WHEN WK_食材3価.新単価開始日 > ? THEN WK_食材3価.店舗旧売価 ELSE WK_食材3価.店舗新売価 END, 0) AS 店舗売価３価 "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    xSql = xSql & "  , ISNULL(CASE WHEN WK_食材3価.新単価開始日 > ? THEN WK_食材3価.店舗旧単価適用区分 ELSE WK_食材3価.店舗新単価適用区分 END, 0) AS 店舗単価適用区分３価 "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    xSql = xSql & "  , ISNULL(WK_食材3価.発注入数, 0) AS 発注入数３価 "
    xSql = xSql & "  , ISNULL(WK_食材3価.発注単位, 0) AS 発注単位３価 "
    xSql = xSql & "  , ISNULL(WK_単位3価.単位名称, '') AS 発注単位名称３価 "
    xSql = xSql & "  , M_企業食材.新振替単価開始日 "
    xSql = xSql & "  , M_企業食材.振替単価 "
    xSql = xSql & "  , ISNULL(M_企業食材.振替単価適用区分, 0) AS 振替単価適用区分 "
    xSql = xSql & "  , M_企業食材.本部在庫単位 "
    xSql = xSql & "  , M_企業食材.本部発注単位 "
    xSql = xSql & "  , ISNULL(WK_企業単位.単位名称, '') AS 本部発注単位名称 "
    xSql = xSql & "  , M_企業食材.本部入数 "
    xSql = xSql & "  , CASE  "
    xSql = xSql & "    WHEN M_企業食材.企業CD IS NULL  "
    xSql = xSql & "    THEN 0  "
    xSql = xSql & "    ELSE 1  "
    xSql = xSql & "    END AS 企業食材マスタ存在ﾌﾗｸﾞ  "
    '仕入先関連項目
    xSql = xSql & "  , ISNULL(M_企業仕入先.店舗仕入単価設定区分, 0) AS 店舗仕入単価設定区分 "
    If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then
        xSql = xSql & "  , ISNULL(M_店舗仕入先選択.企業CD, 0) AS 店舗仕入先選択 "
        xSql = xSql & "  , ISNULL(M_店舗仕入先選択.取引終了日, '9999/99/99') AS 店舗取引終了日 "
    Else
        xSql = xSql & "  , 0 AS 店舗仕入先選択 "
        xSql = xSql & "  , '9999/99/99' AS 店舗取引終了日 "
    End If
    xSql = xSql & "FROM "
    xSql = xSql & "  M_業者企業食材  "
    xSql = xSql & "  LEFT JOIN (  "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      *  "
    xSql = xSql & "    FROM "
    xSql = xSql & "      M_業者企業食材_承認履歴  "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      NOT EXISTS (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "          *  "
    xSql = xSql & "        FROM "
    xSql = xSql & "          M_業者企業食材_承認履歴 AS TMP  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "          TMP.食材ID = M_業者企業食材_承認履歴.食材ID  "
    xSql = xSql & "          AND TMP.更新日時 > M_業者企業食材_承認履歴.更新日時 "
    xSql = xSql & "      ) "
    xSql = xSql & "  ) AS WK_承認履歴  "
    xSql = xSql & "    ON WK_承認履歴.食材ID = M_業者企業食材.食材ID  "
    xSql = xSql & "  LEFT JOIN M_単位 AS WK_単位1価 "
    xSql = xSql & "    ON WK_単位1価.単位CD = M_業者企業食材.発注単位 "
    xSql = xSql & "  LEFT JOIN M_業者企業食材_単価 AS WK_食材2価  "
    xSql = xSql & "    ON WK_食材2価.食材ID = M_業者企業食材.食材ID  "
    xSql = xSql & "    AND WK_食材2価.食材ID枝番 = 2  "
    xSql = xSql & "  LEFT JOIN M_単位 AS WK_単位2価 "
    xSql = xSql & "    ON WK_単位2価.単位CD = WK_食材2価.発注単位 "
    xSql = xSql & "  LEFT JOIN M_業者企業食材_単価 AS WK_食材3価  "
    xSql = xSql & "    ON WK_食材3価.食材ID = M_業者企業食材.食材ID  "
    xSql = xSql & "    AND WK_食材3価.食材ID枝番 = 3  "
    xSql = xSql & "  LEFT JOIN M_単位 AS WK_単位3価 "
    xSql = xSql & "    ON WK_単位3価.単位CD = WK_食材3価.発注単位 "
    xSql = xSql & "  LEFT JOIN M_企業食材  "
    xSql = xSql & "    ON M_企業食材.企業CD = M_業者企業食材.企業CD  "
    xSql = xSql & "    AND M_企業食材.企業食材CD = M_業者企業食材.企業食材CD  "
    xSql = xSql & "  LEFT JOIN M_単位 AS WK_企業単位 "
    xSql = xSql & "    ON WK_企業単位.単位CD = M_企業食材.本部発注単位 "
    xSql = xSql & "  LEFT JOIN M_企業仕入先  "
    xSql = xSql & "    ON M_企業仕入先.企業CD = M_業者企業食材.企業CD  "
    xSql = xSql & "    AND M_企業仕入先.仕入先CD = M_業者企業食材.業者CD  "
    If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then
        xSql = xSql & "  LEFT JOIN M_配送店舗設定  "
        xSql = xSql & "    ON M_配送店舗設定.企業CD = M_業者企業食材.企業CD  "
        xSql = xSql & "    AND M_配送店舗設定.店舗CD = ?  "
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
        xSql = xSql & "  LEFT JOIN M_店舗仕入先選択  "
        xSql = xSql & "    ON M_店舗仕入先選択.企業CD = M_業者企業食材.企業CD  "
        xSql = xSql & "    AND M_店舗仕入先選択.店舗CD = CASE  "
        xSql = xSql & "      WHEN M_企業食材.配送区分 = 1  "
        xSql = xSql & "      AND ISNULL(M_配送店舗設定.配送部門CD, 0) <> 0  "
        xSql = xSql & "      THEN M_配送店舗設定.配送部門CD  "
        xSql = xSql & "      WHEN M_企業食材.配送区分 <> 1  "
        xSql = xSql & "      AND ISNULL(M_企業食材.配送部門CD, 0) <> 0  "
        xSql = xSql & "      THEN M_企業食材.配送部門CD  "
        xSql = xSql & "      ELSE ?  "
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
        xSql = xSql & "      END  "
        xSql = xSql & "    AND M_店舗仕入先選択.仕入先CD = M_業者企業食材.業者CD  "
    End If
    xSql = xSql & "  LEFT JOIN M_仕入先  "
    xSql = xSql & "    ON M_仕入先.仕入先CD = M_業者企業食材.業者CD  "
    If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then
        xSql = xSql & "  LEFT JOIN M_店舗 AS WK_配送店舗  "
        xSql = xSql & "    ON WK_配送店舗.企業CD = M_企業食材.企業CD  "
        xSql = xSql & "    AND WK_配送店舗.店舗CD = CASE  "
        xSql = xSql & "      WHEN M_企業食材.配送区分 = 0  "
        xSql = xSql & "      THEN M_企業食材.配送部門CD  "
        xSql = xSql & "      ELSE ISNULL(M_配送店舗設定.配送部門CD, 0)  "
        xSql = xSql & "      END  "
        xSql = xSql & "  LEFT JOIN M_業者企業食材_店舗毎 "
        xSql = xSql & "    ON M_業者企業食材_店舗毎.食材ID = M_業者企業食材.食材ID "
        xSql = xSql & "    AND M_業者企業食材_店舗毎.店舗CD = ? "
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Else
        xSql = xSql & "  LEFT JOIN M_店舗 WK_配送店舗  "
        xSql = xSql & "    ON WK_配送店舗.企業CD = M_企業食材.企業CD  "
        xSql = xSql & "    AND WK_配送店舗.店舗CD = M_企業食材.配送部門CD  "
    End If
    xSql = xSql & "WHERE "
    xSql = xSql & "  M_業者企業食材.企業CD = ? "
    xSql = xSql & "  AND M_業者企業食材.食材ID = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngShokuzaiID, 12, 0)      '食材ID, numeric(12, 0)

    Set apGyoshaShokuzaiMaster = cfSelectArrayData(xSql, xParameterList, "afGet_GyoshaShokuzaiMaster(openPopupDetailLayer_ajax.asp)")
    Select Case apGyoshaShokuzaiMaster.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apGyoshaShokuzaiMaster.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    afGet_GyoshaShokuzaiMaster = True

End Function


Function afGet_TenpoShiireTanka_Tenpo()
'************************************************************************
'*  関数名      : afGet_TenpoShiireTanka_Tenpo
'*  機能概要    : 店舗仕入単価設定を取得（店舗）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    afGet_TenpoShiireTanka_Tenpo = False
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_店舗_仕入先_食材.開始日,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_FC_仕入先_食材.開始日,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_店舗_仕入先_大分類.開始日,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_FC_仕入先_大分類.開始日,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_店舗_食材.開始日,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_FC_食材.開始日,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_店舗_大分類.開始日,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_FC_大分類.開始日,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_店舗_仕入先.開始日,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_FC_仕入先.開始日,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_店舗.開始日, WK_店舗仕入単価設定_FC.開始日)))))))))))  "
    xSql = xSql & "    AS 開始日 "
    xSql = xSql & "  , IsNull(WK_店舗仕入単価設定_店舗_仕入先_食材.終了日,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_FC_仕入先_食材.終了日,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_店舗_仕入先_大分類.終了日,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_FC_仕入先_大分類.終了日,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_店舗_食材.終了日,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_FC_食材.終了日,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_店舗_大分類.終了日,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_FC_大分類.終了日,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_店舗_仕入先.終了日,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_FC_仕入先.終了日,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_店舗.終了日, WK_店舗仕入単価設定_FC.終了日)))))))))))  "
    xSql = xSql & "    AS 終了日 "
    xSql = xSql & "  , IsNull(WK_店舗仕入単価設定_店舗_仕入先_食材.UP率  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_FC_仕入先_食材.UP率  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_店舗_仕入先_大分類.UP率  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_FC_仕入先_大分類.UP率  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_店舗_食材.UP率  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_FC_食材.UP率  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_店舗_大分類.UP率  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_FC_大分類.UP率  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_店舗_仕入先.UP率  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_FC_仕入先.UP率  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_店舗.UP率  , WK_店舗仕入単価設定_FC.UP率  )))))))))))  "
    xSql = xSql & "    AS UP率 "
    xSql = xSql & "  , IsNull(WK_店舗仕入単価設定_店舗_仕入先_食材.UP額  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_FC_仕入先_食材.UP額  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_店舗_仕入先_大分類.UP額  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_FC_仕入先_大分類.UP額  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_店舗_食材.UP額  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_FC_食材.UP額  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_店舗_大分類.UP額  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_FC_大分類.UP額  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_店舗_仕入先.UP額  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_FC_仕入先.UP額  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_店舗.UP額  , WK_店舗仕入単価設定_FC.UP額  )))))))))))  "
    xSql = xSql & "    AS UP額 "
    xSql = xSql & "  , IsNull(WK_店舗仕入単価設定_店舗_仕入先_食材.設定区分  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_FC_仕入先_食材.設定区分  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_店舗_仕入先_大分類.設定区分  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_FC_仕入先_大分類.設定区分  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_店舗_食材.設定区分  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_FC_食材.設定区分  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_店舗_大分類.設定区分  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_FC_大分類.設定区分  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_店舗_仕入先.設定区分  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_FC_仕入先.設定区分  ,  "
    xSql = xSql & "    IsNull(WK_店舗仕入単価設定_店舗.設定区分  , ISNULL(WK_店舗仕入単価設定_FC.設定区分, ''))))))))))))  "
    xSql = xSql & "    AS 設定区分 "
    xSql = xSql & "FROM "
    xSql = xSql & "  M_企業仕入先  "
    xSql = xSql & "  INNER JOIN M_店舗  "
    xSql = xSql & "    ON M_店舗.企業CD = M_企業仕入先.企業CD  "
    xSql = xSql & "  INNER JOIN M_企業食材  "
    xSql = xSql & "    ON M_企業食材.企業CD = M_企業仕入先.企業CD "
    xSql = xSql & "  LEFT JOIN (  "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      M_店舗仕入単価設定.* "
    xSql = xSql & "      , 'ＦＣ' AS 設定区分  "
    xSql = xSql & "    FROM "
    xSql = xSql & "      M_店舗仕入単価設定 WITH (NOLOCK)  "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      M_店舗仕入単価設定.FCｵｰﾅｰ企業CD <> 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.店舗CD = 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.仕入先CD = 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.大分類CD = 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.企業食材CD = ''  "
    xSql = xSql & "      AND M_店舗仕入単価設定.開始日 <= ?  "
    xSql = xSql & "      AND M_店舗仕入単価設定.終了日 > ? "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    xSql = xSql & "  ) AS WK_店舗仕入単価設定_FC  "
    xSql = xSql & "    ON M_店舗.企業CD = WK_店舗仕入単価設定_FC.企業CD  "
    xSql = xSql & "    AND M_店舗.FCｵｰﾅｰ企業CD = WK_店舗仕入単価設定_FC.FCｵｰﾅｰ企業CD "
    xSql = xSql & "  LEFT JOIN (  "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      M_店舗仕入単価設定.* "
    xSql = xSql & "      , '店舗' AS 設定区分  "
    xSql = xSql & "    FROM "
    xSql = xSql & "      M_店舗仕入単価設定 WITH (NOLOCK)  "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      M_店舗仕入単価設定.FCｵｰﾅｰ企業CD = 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.店舗CD <> 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.仕入先CD = 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.大分類CD = 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.企業食材CD = ''  "
    xSql = xSql & "      AND M_店舗仕入単価設定.開始日 <= ?  "
    xSql = xSql & "      AND M_店舗仕入単価設定.終了日 > ? "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    xSql = xSql & "  ) AS WK_店舗仕入単価設定_店舗  "
    xSql = xSql & "    ON M_店舗.企業CD = WK_店舗仕入単価設定_店舗.企業CD  "
    xSql = xSql & "    AND M_店舗.店舗CD = WK_店舗仕入単価設定_店舗.店舗CD "
    xSql = xSql & "  LEFT JOIN (  "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      M_店舗仕入単価設定.* "
    xSql = xSql & "      , 'ＦＣ／仕入先' AS 設定区分  "
    xSql = xSql & "    FROM "
    xSql = xSql & "      M_店舗仕入単価設定 WITH (NOLOCK)  "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      M_店舗仕入単価設定.FCｵｰﾅｰ企業CD <> 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.店舗CD = 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.仕入先CD <> 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.大分類CD = 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.企業食材CD = ''  "
    xSql = xSql & "      AND M_店舗仕入単価設定.開始日 <= ?  "
    xSql = xSql & "      AND M_店舗仕入単価設定.終了日 > ? "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    xSql = xSql & "  ) AS WK_店舗仕入単価設定_FC_仕入先  "
    xSql = xSql & "    ON M_店舗.企業CD = WK_店舗仕入単価設定_FC_仕入先.企業CD  "
    xSql = xSql & "    AND M_店舗.FCｵｰﾅｰ企業CD = WK_店舗仕入単価設定_FC_仕入先.FCｵｰﾅｰ企業CD  "
    xSql = xSql & "    AND M_企業仕入先.仕入先CD = WK_店舗仕入単価設定_FC_仕入先.仕入先CD "
    xSql = xSql & "  LEFT JOIN (  "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      M_店舗仕入単価設定.* "
    xSql = xSql & "      , '店舗／仕入先' AS 設定区分  "
    xSql = xSql & "    FROM "
    xSql = xSql & "      M_店舗仕入単価設定 WITH (NOLOCK)  "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      M_店舗仕入単価設定.FCｵｰﾅｰ企業CD = 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.店舗CD <> 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.仕入先CD <> 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.大分類CD = 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.企業食材CD = ''  "
    xSql = xSql & "      AND M_店舗仕入単価設定.開始日 <= ?  "
    xSql = xSql & "      AND M_店舗仕入単価設定.終了日 > ? "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    xSql = xSql & "  ) AS WK_店舗仕入単価設定_店舗_仕入先  "
    xSql = xSql & "    ON M_店舗.企業CD = WK_店舗仕入単価設定_店舗_仕入先.企業CD  "
    xSql = xSql & "    AND M_店舗.店舗CD = WK_店舗仕入単価設定_店舗_仕入先.店舗CD  "
    xSql = xSql & "    AND M_企業仕入先.仕入先CD = WK_店舗仕入単価設定_店舗_仕入先.仕入先CD "
    xSql = xSql & "  LEFT JOIN (  "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      M_店舗仕入単価設定.* "
    xSql = xSql & "      , 'ＦＣ／大分類' AS 設定区分  "
    xSql = xSql & "    FROM "
    xSql = xSql & "      M_店舗仕入単価設定 WITH (NOLOCK)  "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      M_店舗仕入単価設定.FCｵｰﾅｰ企業CD <> 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.店舗CD = 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.仕入先CD = 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.大分類CD <> 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.企業食材CD = ''  "
    xSql = xSql & "      AND M_店舗仕入単価設定.開始日 <= ?  "
    xSql = xSql & "      AND M_店舗仕入単価設定.終了日 > ? "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    xSql = xSql & "  ) AS WK_店舗仕入単価設定_FC_大分類  "
    xSql = xSql & "    ON M_店舗.企業CD = WK_店舗仕入単価設定_FC_大分類.企業CD  "
    xSql = xSql & "    AND M_店舗.FCｵｰﾅｰ企業CD = WK_店舗仕入単価設定_FC_大分類.FCｵｰﾅｰ企業CD  "
    xSql = xSql & "    AND M_企業食材.大分類CD = WK_店舗仕入単価設定_FC_大分類.大分類CD "
    xSql = xSql & "  LEFT JOIN (  "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      M_店舗仕入単価設定.* "
    xSql = xSql & "      , '店舗／大分類' AS 設定区分  "
    xSql = xSql & "    FROM "
    xSql = xSql & "      M_店舗仕入単価設定 WITH (NOLOCK)  "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      M_店舗仕入単価設定.FCｵｰﾅｰ企業CD = 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.店舗CD <> 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.仕入先CD = 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.大分類CD <> 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.企業食材CD = ''  "
    xSql = xSql & "      AND M_店舗仕入単価設定.開始日 <= ?  "
    xSql = xSql & "      AND M_店舗仕入単価設定.終了日 > ? "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    xSql = xSql & "  ) AS WK_店舗仕入単価設定_店舗_大分類  "
    xSql = xSql & "    ON M_店舗.企業CD = WK_店舗仕入単価設定_店舗_大分類.企業CD  "
    xSql = xSql & "    AND M_店舗.店舗CD = WK_店舗仕入単価設定_店舗_大分類.店舗CD  "
    xSql = xSql & "    AND M_企業食材.大分類CD = WK_店舗仕入単価設定_店舗_大分類.大分類CD "
    xSql = xSql & "  LEFT JOIN (  "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      M_店舗仕入単価設定.* "
    xSql = xSql & "      , 'ＦＣ／食材' AS 設定区分  "
    xSql = xSql & "    FROM "
    xSql = xSql & "      M_店舗仕入単価設定 WITH (NOLOCK)  "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      M_店舗仕入単価設定.FCｵｰﾅｰ企業CD <> 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.店舗CD = 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.仕入先CD = 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.大分類CD = 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.企業食材CD <> ''  "
    xSql = xSql & "      AND M_店舗仕入単価設定.開始日 <= ?  "
    xSql = xSql & "      AND M_店舗仕入単価設定.終了日 > ? "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    xSql = xSql & "  ) AS WK_店舗仕入単価設定_FC_食材  "
    xSql = xSql & "    ON M_店舗.企業CD = WK_店舗仕入単価設定_FC_食材.企業CD  "
    xSql = xSql & "    AND M_店舗.FCｵｰﾅｰ企業CD = WK_店舗仕入単価設定_FC_食材.FCｵｰﾅｰ企業CD  "
    xSql = xSql & "    AND M_企業食材.企業食材CD = WK_店舗仕入単価設定_FC_食材.企業食材CD "
    xSql = xSql & "  LEFT JOIN (  "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      M_店舗仕入単価設定.* "
    xSql = xSql & "      , '店舗／食材' AS 設定区分  "
    xSql = xSql & "    FROM "
    xSql = xSql & "      M_店舗仕入単価設定 WITH (NOLOCK)  "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      M_店舗仕入単価設定.FCｵｰﾅｰ企業CD = 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.店舗CD <> 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.仕入先CD = 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.大分類CD = 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.企業食材CD <> ''  "
    xSql = xSql & "      AND M_店舗仕入単価設定.開始日 <= ?  "
    xSql = xSql & "      AND M_店舗仕入単価設定.終了日 > ? "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    xSql = xSql & "  ) AS WK_店舗仕入単価設定_店舗_食材  "
    xSql = xSql & "    ON M_店舗.企業CD = WK_店舗仕入単価設定_店舗_食材.企業CD  "
    xSql = xSql & "    AND M_店舗.店舗CD = WK_店舗仕入単価設定_店舗_食材.店舗CD  "
    xSql = xSql & "    AND M_企業食材.企業食材CD = WK_店舗仕入単価設定_店舗_食材.企業食材CD "
    xSql = xSql & "  LEFT JOIN (  "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      M_店舗仕入単価設定.* "
    xSql = xSql & "      , 'ＦＣ／仕入先／大分類' AS 設定区分  "
    xSql = xSql & "    FROM "
    xSql = xSql & "      M_店舗仕入単価設定 WITH (NOLOCK)  "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      M_店舗仕入単価設定.FCｵｰﾅｰ企業CD <> 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.店舗CD = 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.仕入先CD <> 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.大分類CD <> 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.企業食材CD = ''  "
    xSql = xSql & "      AND M_店舗仕入単価設定.開始日 <= ?  "
    xSql = xSql & "      AND M_店舗仕入単価設定.終了日 > ? "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    xSql = xSql & "  ) AS WK_店舗仕入単価設定_FC_仕入先_大分類  "
    xSql = xSql & "    ON M_店舗.企業CD = WK_店舗仕入単価設定_FC_仕入先_大分類.企業CD  "
    xSql = xSql & "    AND M_店舗.FCｵｰﾅｰ企業CD = WK_店舗仕入単価設定_FC_仕入先_大分類.FCｵｰﾅｰ企業CD  "
    xSql = xSql & "    AND M_企業仕入先.仕入先CD = WK_店舗仕入単価設定_FC_仕入先_大分類.仕入先CD  "
    xSql = xSql & "    AND M_企業食材.大分類CD = WK_店舗仕入単価設定_FC_仕入先_大分類.大分類CD "
    xSql = xSql & "  LEFT JOIN (  "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      M_店舗仕入単価設定.* "
    xSql = xSql & "      , '店舗／仕入先／大分類' AS 設定区分  "
    xSql = xSql & "    FROM "
    xSql = xSql & "      M_店舗仕入単価設定 WITH (NOLOCK)  "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      M_店舗仕入単価設定.FCｵｰﾅｰ企業CD = 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.店舗CD <> 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.仕入先CD <> 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.大分類CD <> 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.企業食材CD = ''  "
    xSql = xSql & "      AND M_店舗仕入単価設定.開始日 <= ?  "
    xSql = xSql & "      AND M_店舗仕入単価設定.終了日 > ? "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    xSql = xSql & "  ) AS WK_店舗仕入単価設定_店舗_仕入先_大分類  "
    xSql = xSql & "    ON M_店舗.企業CD = WK_店舗仕入単価設定_店舗_仕入先_大分類.企業CD  "
    xSql = xSql & "    AND M_店舗.店舗CD = WK_店舗仕入単価設定_店舗_仕入先_大分類.店舗CD  "
    xSql = xSql & "    AND M_企業仕入先.仕入先CD = WK_店舗仕入単価設定_店舗_仕入先_大分類.仕入先CD  "
    xSql = xSql & "    AND M_企業食材.大分類CD = WK_店舗仕入単価設定_店舗_仕入先_大分類.大分類CD "
    xSql = xSql & "  LEFT JOIN (  "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      M_店舗仕入単価設定.* "
    xSql = xSql & "      , 'ＦＣ／仕入先／食材' AS 設定区分  "
    xSql = xSql & "    FROM "
    xSql = xSql & "      M_店舗仕入単価設定 WITH (NOLOCK)  "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      M_店舗仕入単価設定.FCｵｰﾅｰ企業CD <> 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.店舗CD = 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.仕入先CD <> 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.大分類CD = 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.企業食材CD <> ''  "
    xSql = xSql & "      AND M_店舗仕入単価設定.開始日 <= ?  "
    xSql = xSql & "      AND M_店舗仕入単価設定.終了日 > ? "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    xSql = xSql & "  ) AS WK_店舗仕入単価設定_FC_仕入先_食材  "
    xSql = xSql & "    ON M_店舗.企業CD = WK_店舗仕入単価設定_FC_仕入先_食材.企業CD  "
    xSql = xSql & "    AND M_店舗.FCｵｰﾅｰ企業CD = WK_店舗仕入単価設定_FC_仕入先_食材.FCｵｰﾅｰ企業CD  "
    xSql = xSql & "    AND M_企業仕入先.仕入先CD = WK_店舗仕入単価設定_FC_仕入先_食材.仕入先CD  "
    xSql = xSql & "    AND M_企業食材.企業食材CD = WK_店舗仕入単価設定_FC_仕入先_食材.企業食材CD "
    xSql = xSql & "  LEFT JOIN (  "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      M_店舗仕入単価設定.* "
    xSql = xSql & "      , '店舗／仕入先／食材' AS 設定区分  "
    xSql = xSql & "    FROM "
    xSql = xSql & "      M_店舗仕入単価設定 WITH (NOLOCK)  "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      M_店舗仕入単価設定.FCｵｰﾅｰ企業CD = 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.店舗CD <> 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.仕入先CD <> 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.大分類CD = 0  "
    xSql = xSql & "      AND M_店舗仕入単価設定.企業食材CD <> ''  "
    xSql = xSql & "      AND M_店舗仕入単価設定.開始日 <= ?  "
    xSql = xSql & "      AND M_店舗仕入単価設定.終了日 > ? "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)      '基準日, varchar(10)
    xSql = xSql & "  ) AS WK_店舗仕入単価設定_店舗_仕入先_食材  "
    xSql = xSql & "    ON M_店舗.企業CD = WK_店舗仕入単価設定_店舗_仕入先_食材.企業CD  "
    xSql = xSql & "    AND M_店舗.店舗CD = WK_店舗仕入単価設定_店舗_仕入先_食材.店舗CD  "
    xSql = xSql & "    AND M_企業仕入先.仕入先CD = WK_店舗仕入単価設定_店舗_仕入先_食材.仕入先CD  "
    xSql = xSql & "    AND M_企業食材.企業食材CD = WK_店舗仕入単価設定_店舗_仕入先_食材.企業食材CD  "
    xSql = xSql & "WHERE "
    xSql = xSql & "  M_企業仕入先.企業CD = ? "
    xSql = xSql & "  AND M_企業仕入先.仕入先CD = ? "
    xSql = xSql & "  AND M_店舗.店舗CD = ? "
    xSql = xSql & "  AND M_企業食材.企業食材CD = ? "

    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_SHIIRESAKICD, 0), 8, 0) '仕入先CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)    '企業食材CD, varchar(13)

    Set apTenpoShiireTanka_Tenpo = cfSelectArrayData(xSql, xParameterList, "afGet_TenpoShiireTanka_Tenpo(openPopupDetailLayer_ajax.asp)")
    Select Case apTenpoShiireTanka_Tenpo.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apTenpoShiireTanka_Tenpo.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    afGet_TenpoShiireTanka_Tenpo = True
End Function


Function afGet_TenpoShiireTankaHasu_Tenpo()
'************************************************************************
'*  関数名      : afGet_TenpoShiireTankaHasu_Tenpo
'*  機能概要    : 店舗仕入単価端数設定を取得（店舗）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    afGet_TenpoShiireTankaHasu_Tenpo = False
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    IsNull(WK_端数設定_FC.設定区分    , WK_端数設定_企業.設定区分    ) AS 設定区分 "
    xSql = xSql & "  , IsNull(WK_端数設定_FC.端数桁数    , WK_端数設定_企業.端数桁数    ) AS 端数桁数 "
    xSql = xSql & "  , IsNull(WK_端数設定_FC.端数処理区分, WK_端数設定_企業.端数処理区分) AS 端数処理区分 "
    xSql = xSql & "  , IsNull(WK_端数設定_FC.企業CD, ISNULL(WK_端数設定_企業.企業CD,  0)) AS 対象企業CD "
    xSql = xSql & "FROM "
    xSql = xSql & "  M_店舗  "
    xSql = xSql & "  LEFT JOIN (  "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      M_店舗仕入単価端数設定.* "
    xSql = xSql & "      , '企業設定' AS 設定区分  "
    xSql = xSql & "    FROM "
    xSql = xSql & "      M_店舗仕入単価端数設定  "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      M_店舗仕入単価端数設定.FCｵｰﾅｰ企業CD = 0 "
    xSql = xSql & "  ) AS WK_端数設定_企業  "
    xSql = xSql & "    ON WK_端数設定_企業.企業CD = M_店舗.企業CD  "
    xSql = xSql & "  LEFT JOIN (  "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      M_店舗仕入単価端数設定.* "
    xSql = xSql & "      , 'ＦＣ設定' AS 設定区分  "
    xSql = xSql & "    FROM "
    xSql = xSql & "      M_店舗仕入単価端数設定  "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      M_店舗仕入単価端数設定.FCｵｰﾅｰ企業CD <> 0 "
    xSql = xSql & "  ) AS WK_端数設定_FC  "
    xSql = xSql & "    ON WK_端数設定_FC.企業CD = M_店舗.企業CD  "
    xSql = xSql & "    AND WK_端数設定_FC.FCｵｰﾅｰ企業CD = M_店舗.FCｵｰﾅｰ企業CD  "
    xSql = xSql & "WHERE "
    xSql = xSql & "  M_店舗.企業CD = ? "
    xSql = xSql & "  AND M_店舗.店舗CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          '店舗CD, numeric(4, 0)

    Set apTenpoShiireTankaHasu_Tenpo = cfSelectArrayData(xSql, xParameterList, "afGet_TenpoShiireTankaHasu_Tenpo(openPopupDetailLayer_ajax.asp)")
    Select Case apTenpoShiireTankaHasu_Tenpo.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apTenpoShiireTankaHasu_Tenpo.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    afGet_TenpoShiireTankaHasu_Tenpo = True
End Function


Function afGet_UsingTanka_Tenpo()
'************************************************************************
'*  関数名      : afGet_UsingTanka_Tenpo
'*  機能概要    : 使用中の単価を取得（店舗）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim xObjArgument
    afGet_UsingTanka_Tenpo = False
    Set xParameterList = New ParameterList
    Set xObjArgument = New Argument_TenpoShiyoShokuzai
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
    xObjArgument.Select_BaikaItem = True

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  CASE WHEN M_企業仕入先.店舗毎単価使用区分 = 1 "
    xSql = xSql & "  AND ISNULL(M_業者企業食材_店舗毎.適用開始日, '') <> '' "
    xSql = xSql & "  AND M_業者企業食材_店舗毎.適用開始日 <= ? "
    xSql = xSql & "  AND ? <= M_業者企業食材_店舗毎.適用終了日 "
    xSql = xSql & "    THEN CASE WHEN M_業者企業食材_店舗毎.新単価開始日 <= ? "
    xSql = xSql & "      THEN M_業者企業食材_店舗毎.本部新売価 "
    xSql = xSql & "      ELSE M_業者企業食材_店舗毎.本部旧売価 "
    xSql = xSql & "    END "
    xSql = xSql & "    ELSE TEMP_マスタ単価.本部売価 "
    xSql = xSql & "  END AS 本部売価 "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)         '基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)         '基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)         '基準日, varchar(10)
    xSql = xSql & " ,CASE WHEN M_企業仕入先.店舗毎単価使用区分 = 1 "
    xSql = xSql & "  AND ISNULL(M_業者企業食材_店舗毎.適用開始日, '') <> '' "
    xSql = xSql & "  AND M_業者企業食材_店舗毎.適用開始日 <= ? "
    xSql = xSql & "  AND ? <= M_業者企業食材_店舗毎.適用終了日 "
    xSql = xSql & "    THEN CASE WHEN M_業者企業食材_店舗毎.新単価開始日 <= ? "
    ' 店舗毎単価使用あり・新単価開始日後
    xSql = xSql & "      THEN CASE WHEN (TEMP_マスタ単価.FC区分 = 1 AND TEMP_マスタ単価.配送部門CD = 0) OR (M_店舗.FC区分 = 1 AND TEMP_マスタ単価.配送部門CD <> 0) "
    If apTenpoShiireTanka_Tenpo.RecordTbl(P_CON_TENPOTANKA_IDX_SETTEI_KUBUN, 0) <> "" Then
        ' 店舗仕入単価設定ありの場合
        xSql = xSql & "        THEN CASE ISNULL(VM_店舗仕入単価端数設定.端数処理区分, 2) "
        xSql = xSql & "          WHEN 1 THEN CASE VM_店舗仕入単価端数設定.端数桁数 "
        xSql = xSql & "            WHEN 1 THEN FLOOR((M_業者企業食材_店舗毎.本部新売価 * VM_店舗仕入単価設定.UP率) + VM_店舗仕入単価設定.UP額) "
        xSql = xSql & "            WHEN 2 THEN FLOOR(((M_業者企業食材_店舗毎.本部新売価 * VM_店舗仕入単価設定.UP率) + VM_店舗仕入単価設定.UP額) * 10) / 10 "
        xSql = xSql & "            ELSE FLOOR(((M_業者企業食材_店舗毎.本部新売価 * VM_店舗仕入単価設定.UP率) + VM_店舗仕入単価設定.UP額) * 100) / 100 "
        xSql = xSql & "          END "
        xSql = xSql & "          WHEN 2 THEN CASE VM_店舗仕入単価端数設定.端数桁数 "
        xSql = xSql & "            WHEN 1 THEN ROUND((M_業者企業食材_店舗毎.本部新売価 * VM_店舗仕入単価設定.UP率) + VM_店舗仕入単価設定.UP額, 0) "
        xSql = xSql & "            WHEN 2 THEN ROUND(((M_業者企業食材_店舗毎.本部新売価 * VM_店舗仕入単価設定.UP率) + VM_店舗仕入単価設定.UP額) * 10, 0) / 10 "
        xSql = xSql & "            ELSE ROUND(((M_業者企業食材_店舗毎.本部新売価 * VM_店舗仕入単価設定.UP率) + VM_店舗仕入単価設定.UP額) * 100, 0) / 100 "
        xSql = xSql & "          END "
        xSql = xSql & "          ELSE CASE VM_店舗仕入単価端数設定.端数桁数 "
        xSql = xSql & "            WHEN 1 THEN CEILING((M_業者企業食材_店舗毎.本部新売価 * VM_店舗仕入単価設定.UP率) + VM_店舗仕入単価設定.UP額) "
        xSql = xSql & "            WHEN 2 THEN CEILING(((M_業者企業食材_店舗毎.本部新売価 * VM_店舗仕入単価設定.UP率) + VM_店舗仕入単価設定.UP額) * 10) / 10 "
        xSql = xSql & "            ELSE CEILING(((M_業者企業食材_店舗毎.本部新売価 * VM_店舗仕入単価設定.UP率) + VM_店舗仕入単価設定.UP額) * 100) / 100 "
        xSql = xSql & "          END "
        xSql = xSql & "        END "
    ELSE
        xSql = xSql & "        THEN CASE M_業者企業食材_店舗毎.店舗新単価適用区分 "
        xSql = xSql & "          WHEN 0 THEN ROUND(M_業者企業食材_店舗毎.本部新売価 * (1 + M_業者企業食材_店舗毎.店舗新売価 / 100) * 100, 0) / 100 "
        xSql = xSql & "          WHEN 1 THEN M_業者企業食材_店舗毎.店舗新売価 + M_業者企業食材_店舗毎.本部新売価 "
        xSql = xSql & "          ELSE M_業者企業食材_店舗毎.店舗新売価 "
        xSql = xSql & "        END "
    End If
    xSql = xSql & "        ELSE M_業者企業食材_店舗毎.本部新売価 "
    xSql = xSql & "      END "
    ' 店舗毎単価使用あり・新単価開始日前
    xSql = xSql & "      ELSE CASE WHEN (TEMP_マスタ単価.FC区分 = 1 AND TEMP_マスタ単価.配送部門CD = 0) OR (M_店舗.FC区分 = 1 AND TEMP_マスタ単価.配送部門CD <> 0) "
    If apTenpoShiireTanka_Tenpo.RecordTbl(P_CON_TENPOTANKA_IDX_SETTEI_KUBUN, 0) <> "" Then
        ' 店舗仕入単価設定ありの場合
        xSql = xSql & "        THEN CASE ISNULL(VM_店舗仕入単価端数設定.端数処理区分, 2) "
        xSql = xSql & "          WHEN 1 THEN CASE VM_店舗仕入単価端数設定.端数桁数 "
        xSql = xSql & "            WHEN 1 THEN FLOOR((M_業者企業食材_店舗毎.本部旧売価 * VM_店舗仕入単価設定.UP率) + VM_店舗仕入単価設定.UP額) "
        xSql = xSql & "            WHEN 2 THEN FLOOR(((M_業者企業食材_店舗毎.本部旧売価 * VM_店舗仕入単価設定.UP率) + VM_店舗仕入単価設定.UP額) * 10) / 10 "
        xSql = xSql & "            ELSE FLOOR(((M_業者企業食材_店舗毎.本部旧売価 * VM_店舗仕入単価設定.UP率) + VM_店舗仕入単価設定.UP額) * 100) / 100 "
        xSql = xSql & "          END "
        xSql = xSql & "          WHEN 2 THEN CASE VM_店舗仕入単価端数設定.端数桁数 "
        xSql = xSql & "            WHEN 1 THEN ROUND((M_業者企業食材_店舗毎.本部旧売価 * VM_店舗仕入単価設定.UP率) + VM_店舗仕入単価設定.UP額, 0) "
        xSql = xSql & "            WHEN 2 THEN ROUND(((M_業者企業食材_店舗毎.本部旧売価 * VM_店舗仕入単価設定.UP率) + VM_店舗仕入単価設定.UP額) * 10, 0) / 10 "
        xSql = xSql & "            ELSE ROUND(((M_業者企業食材_店舗毎.本部旧売価 * VM_店舗仕入単価設定.UP率) + VM_店舗仕入単価設定.UP額) * 100, 0) / 100 "
        xSql = xSql & "          END "
        xSql = xSql & "          ELSE CASE VM_店舗仕入単価端数設定.端数桁数 "
        xSql = xSql & "            WHEN 1 THEN CEILING((M_業者企業食材_店舗毎.本部旧売価 * VM_店舗仕入単価設定.UP率) + VM_店舗仕入単価設定.UP額) "
        xSql = xSql & "            WHEN 2 THEN CEILING(((M_業者企業食材_店舗毎.本部旧売価 * VM_店舗仕入単価設定.UP率) + VM_店舗仕入単価設定.UP額) * 10) / 10 "
        xSql = xSql & "            ELSE CEILING(((M_業者企業食材_店舗毎.本部旧売価 * VM_店舗仕入単価設定.UP率) + VM_店舗仕入単価設定.UP額) * 100) / 100 "
        xSql = xSql & "          END "
        xSql = xSql & "        END "
    ELSE
        xSql = xSql & "        THEN CASE M_業者企業食材_店舗毎.店舗旧単価適用区分 "
        xSql = xSql & "          WHEN 0 THEN ROUND(M_業者企業食材_店舗毎.本部旧売価 * (1 + M_業者企業食材_店舗毎.店舗旧売価 / 100) * 100, 0) / 100 "
        xSql = xSql & "          WHEN 1 THEN M_業者企業食材_店舗毎.店舗旧売価 + M_業者企業食材_店舗毎.本部旧売価 "
        xSql = xSql & "          ELSE M_業者企業食材_店舗毎.店舗旧売価 "
        xSql = xSql & "        END "
    End If
    xSql = xSql & "        ELSE M_業者企業食材_店舗毎.本部旧売価 "
    xSql = xSql & "      END "
    xSql = xSql & "    END "
    ' 店舗毎単価使用なしの場合
    xSql = xSql & "    ELSE TEMP_マスタ単価.店舗売価 "
    xSql = xSql & "  END AS 店舗売価 "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)         '基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)         '基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)         '基準日, varchar(10)
    xSql = xSql & "FROM (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS TEMP_マスタ単価 "
    xSql = xSql & "LEFT JOIN M_企業仕入先 "
    xSql = xSql & "  ON M_企業仕入先.企業CD = TEMP_マスタ単価.企業CD "
    xSql = xSql & "  AND M_企業仕入先.仕入先CD = TEMP_マスタ単価.仕入先CD "
    xSql = xSql & "LEFT JOIN M_業者企業食材_店舗毎 "
    xSql = xSql & "  ON M_業者企業食材_店舗毎.食材ID = TEMP_マスタ単価.食材ID "
    xSql = xSql & "  AND M_業者企業食材_店舗毎.店舗CD = TEMP_マスタ単価.店舗CD "
    xSql = xSql & "LEFT JOIN M_店舗 "
    xSql = xSql & "  ON M_店舗.企業CD = TEMP_マスタ単価.企業CD "
    xSql = xSql & "  AND M_店舗.店舗CD = TEMP_マスタ単価.配送部門CD "
    xSql = xSql & "  AND M_店舗.店舗区分 = 2 "
    If apTenpoShiireTanka_Tenpo.RecordTbl(P_CON_TENPOTANKA_IDX_SETTEI_KUBUN, 0) <> "" Then
        xSql = xSql & "LEFT LOOP JOIN VM_店舗仕入単価設定 WITH(NOLOCK) "
        xSql = xSql & "  ON VM_店舗仕入単価設定.企業CD = TEMP_マスタ単価.企業CD "
        xSql = xSql & "  AND VM_店舗仕入単価設定.店舗CD = TEMP_マスタ単価.店舗CD "
        xSql = xSql & "  AND VM_店舗仕入単価設定.仕入先CD = TEMP_マスタ単価.仕入先CD "
        xSql = xSql & "  AND VM_店舗仕入単価設定.企業食材CD = TEMP_マスタ単価.企業食材CD "
        xSql = xSql & "  AND VM_店舗仕入単価設定.開始日 < TEMP_マスタ単価.終了日 "
        xSql = xSql & "  AND VM_店舗仕入単価設定.終了日 > TEMP_マスタ単価.開始日 "
        xSql = xSql & "LEFT LOOP JOIN VM_店舗仕入単価端数設定 WITH(NOLOCK) "
        xSql = xSql & "  ON VM_店舗仕入単価端数設定.企業CD = TEMP_マスタ単価.企業CD "
        xSql = xSql & "  AND VM_店舗仕入単価端数設定.店舗CD = TEMP_マスタ単価.店舗CD "
    End If
    xSql = xSql & "WHERE "
    xSql = xSql & "  TEMP_マスタ単価.企業CD = ? "
    xSql = xSql & "  AND TEMP_マスタ単価.店舗CD = ? "
    xSql = xSql & "  AND TEMP_マスタ単価.企業食材CD = ? "
    xSql = xSql & "  AND TEMP_マスタ単価.開始日 <= ? "
    xSql = xSql & "  AND TEMP_マスタ単価.終了日 > ? "

    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)    '企業食材CD, varchar(13)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)         '基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)         '基準日, varchar(10)

    Set apUsingTanka_Tenpo = cfSelectArrayData(xSql, xParameterList, "afGet_UsingTanka_Tenpo(openPopupDetailLayer_ajax.asp)")
    Select Case apUsingTanka_Tenpo.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apUsingTanka_Tenpo.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    afGet_UsingTanka_Tenpo = True
End Function


Function afGet_TenpoShiireTanka_Gyotai()
'************************************************************************
'*  関数名      : afGet_TenpoShiireTanka_Gyotai
'*  機能概要    : 店舗仕入単価設定を取得（業態）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    afGet_TenpoShiireTanka_Gyotai = False
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  COUNT(VM_店舗仕入単価設定.企業CD) AS 店舗単価設定存在ﾌﾗｸﾞ  "
    xSql = xSql & "FROM "
    xSql = xSql & "  M_業者企業食材  "
    xSql = xSql & "  LEFT JOIN M_店舗  "
    xSql = xSql & "    ON M_店舗.企業CD = M_業者企業食材.企業CD  "
    xSql = xSql & "  LEFT JOIN VM_店舗仕入単価設定  "
    xSql = xSql & "    ON VM_店舗仕入単価設定.企業CD = M_業者企業食材.企業CD  "
    xSql = xSql & "    AND VM_店舗仕入単価設定.店舗CD = M_店舗.店舗CD  "
    xSql = xSql & "    AND VM_店舗仕入単価設定.企業食材CD = M_業者企業食材.企業食材CD  "
    xSql = xSql & "    AND VM_店舗仕入単価設定.仕入先CD = M_業者企業食材.業者CD  "
    xSql = xSql & "WHERE "
    xSql = xSql & "  M_業者企業食材.食材ID = ? "
    xSql = xSql & "  AND M_店舗.業態CD = ? "
    Call xParameterList.AddNumeric(aplngShokuzaiID, 12, 0)      '食材ID, numeric(12, 0)
    Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)         '業態CD, numeric(4, 0)
    xSql = xSql & "GROUP BY "
    xSql = xSql & "  M_業者企業食材.企業CD "
    xSql = xSql & "  , M_店舗.業態CD "

    Set apTenpoShiireTanka_Gyotai = cfSelectArrayData(xSql, xParameterList, "afGet_TenpoShiireTanka_Gyotai(openPopupDetailLayer_ajax.asp)")
    Select Case apTenpoShiireTanka_Gyotai.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apTenpoShiireTanka_Gyotai.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    afGet_TenpoShiireTanka_Gyotai = True
End Function


Function afGet_TenpoShiireTankaHasu_Gyotai()
'************************************************************************
'*  関数名      : afGet_TenpoShiireTankaHasu_Gyotai
'*  機能概要    : 店舗仕入単価端数設定を取得（業態）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    afGet_TenpoShiireTankaHasu_Gyotai = False
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  MIN(WK_端数設定_企業.端数桁数) AS 端数桁数 "
    xSql = xSql & "  , MIN(WK_端数設定_企業.端数処理区分) AS 端数処理区分 "
    xSql = xSql & "  , MAX(ISNULL(WK_端数設定_FC.企業CD, 0)) AS 存在ﾌﾗｸﾞ  "
    xSql = xSql & "FROM "
    xSql = xSql & "  M_店舗  "
    xSql = xSql & "  LEFT JOIN M_店舗仕入単価端数設定 AS WK_端数設定_企業  "
    xSql = xSql & "    ON WK_端数設定_企業.企業CD = M_店舗.企業CD  "
    xSql = xSql & "    AND WK_端数設定_企業.FCｵｰﾅｰ企業CD = 0  "
    xSql = xSql & "  LEFT JOIN M_店舗仕入単価端数設定 AS WK_端数設定_FC  "
    xSql = xSql & "    ON WK_端数設定_FC.企業CD = M_店舗.企業CD  "
    xSql = xSql & "    AND WK_端数設定_FC.FCｵｰﾅｰ企業CD = M_店舗.FCｵｰﾅｰ企業CD  "
    xSql = xSql & "    AND WK_端数設定_FC.FCｵｰﾅｰ企業CD <> 0  "
    xSql = xSql & "WHERE "
    xSql = xSql & "  M_店舗.企業CD = ? "
    xSql = xSql & "  AND M_店舗.業態CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)         '業態CD, numeric(4, 0)
    xSql = xSql & "GROUP BY "
    xSql = xSql & "  M_店舗.企業CD  "
    xSql = xSql & "  , M_店舗.業態CD "

    Set apTenpoShiireTankaHasu_Gyotai = cfSelectArrayData(xSql, xParameterList, "afGet_TenpoShiireTankaHasu_Gyotai(openPopupDetailLayer_ajax.asp)")
    Select Case apTenpoShiireTankaHasu_Gyotai.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apTenpoShiireTankaHasu_Gyotai.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    afGet_TenpoShiireTankaHasu_Gyotai = True
End Function


Function afGet_UsingTanka_Gyotai()
'************************************************************************
'*  関数名      : afGet_UsingTanka_Gyotai
'*  機能概要    : 使用中の単価を取得（店舗）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************

    Dim xSql
    Dim xParameterList
    afGet_UsingTanka_Gyotai = False
    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  CASE WHEN M_業者企業食材.新単価開始日 >= ? "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)         '基準日, varchar(10)
    xSql = xSql & "    THEN 本部旧売価  "
    xSql = xSql & "    ELSE 本部新売価  "
    xSql = xSql & "    END AS 本部売価 "
    xSql = xSql & "  , CASE WHEN M_業者企業食材.新単価開始日 >= ? "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)         '基準日, varchar(10)
    xSql = xSql & "    THEN 店舗旧売価  "
    xSql = xSql & "    ELSE 店舗新売価  "
    xSql = xSql & "    END AS 店舗売価 "
    xSql = xSql & "  , CASE WHEN M_業者企業食材.新単価開始日 >= ? "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)         '基準日, varchar(10)
    xSql = xSql & "    THEN 店舗旧単価適用区分  "
    xSql = xSql & "    ELSE 店舗新単価適用区分  "
    xSql = xSql & "    END AS 店舗単価適用区分  "
    xSql = xSql & "FROM M_食材企業単価一覧 WITH(NOLOCK)  "
    xSql = xSql & "  INNER JOIN M_業者企業食材 WITH(NOLOCK) "
    xSql = xSql & "    ON M_業者企業食材.食材ID = M_食材企業単価一覧.食材ID  "
    xSql = xSql & "WHERE "
    xSql = xSql & "  M_食材企業単価一覧.企業CD = ?  "
    xSql = xSql & "  AND M_食材企業単価一覧.企業食材CD = ?  "
    xSql = xSql & "  AND M_食材企業単価一覧.開始日 <= ? "
    xSql = xSql & "  AND M_食材企業単価一覧.終了日 > ? "

    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)    '企業食材CD, varchar(13)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)         '基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)         '基準日, varchar(10)

    Set apUsingTanka_Gyotai = cfSelectArrayData(xSql, xParameterList, "afGet_UsingTanka_Gyotai(openPopupDetailLayer_ajax.asp)")
    Select Case apUsingTanka_Gyotai.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apUsingTanka_Gyotai.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    afGet_UsingTanka_Gyotai = True


End Function


Function afGet_ShokuzaiUseOnOff_Tenpo()
'************************************************************************
'*  関数名      : afGet_ShokuzaiUseOnOff_Tenpo
'*  機能概要    : 使用食材可否・取扱終了設定を取得（店舗）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    afGet_ShokuzaiUseOnOff_Tenpo = False
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    ISNULL(WK_業態不使用食材.企業CD, 0) AS 業態使用不可ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(WK_店舗不使用食材.企業CD, 0) AS 店舗使用不可ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(M_業態別食材終了日設定.取扱終了日_発注仕入, '9999/99/99') AS 業態取扱終了日_発注仕入 "
    xSql = xSql & "  , ISNULL(M_店舗別食材終了日設定.取扱終了日_発注仕入, '9999/99/99') AS 店舗取扱終了日_発注仕入 "
    xSql = xSql & "  , ISNULL(M_業態別食材終了日設定.取扱終了日_在庫, '9999/99/99') AS 業態取扱終了日_在庫 "
    xSql = xSql & "  , ISNULL(M_店舗別食材終了日設定.取扱終了日_在庫, '9999/99/99') AS 店舗取扱終了日_在庫 "
    xSql = xSql & "FROM "
    xSql = xSql & "  M_店舗 "
    xSql = xSql & "  LEFT JOIN M_使用食材選択 AS WK_業態不使用食材 WITH (NOLOCK) "
    xSql = xSql & "    ON WK_業態不使用食材.企業CD = M_店舗.企業CD "
    xSql = xSql & "    AND WK_業態不使用食材.KeyCD = M_店舗.業態CD "
    xSql = xSql & "    AND WK_業態不使用食材.企業食材CD = ? "
    Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)    '企業食材CD, varchar(13)
    xSql = xSql & "    AND WK_業態不使用食材.区分 = 0 "
    xSql = xSql & "  LEFT JOIN M_使用食材選択 AS WK_店舗不使用食材 WITH (NOLOCK) "
    xSql = xSql & "    ON WK_店舗不使用食材.企業CD = M_店舗.企業CD "
    xSql = xSql & "    AND WK_店舗不使用食材.KeyCD = M_店舗.店舗CD "
    xSql = xSql & "    AND WK_店舗不使用食材.企業食材CD = ? "
    Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)    '企業食材CD, varchar(13)
    xSql = xSql & "    AND WK_店舗不使用食材.区分 = 1 "
    xSql = xSql & "  LEFT JOIN M_業態別食材終了日設定 WITH (NOLOCK) "
    xSql = xSql & "    ON M_業態別食材終了日設定.企業CD = M_店舗.企業CD "
    xSql = xSql & "    AND M_業態別食材終了日設定.業態CD = M_店舗.業態CD "
    xSql = xSql & "    AND M_業態別食材終了日設定.企業食材CD = ? "
    Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)    '企業食材CD, varchar(13)
    xSql = xSql & "  LEFT JOIN M_店舗別食材終了日設定 WITH (NOLOCK) "
    xSql = xSql & "    ON M_店舗別食材終了日設定.企業CD = M_店舗.企業CD "
    xSql = xSql & "    AND M_店舗別食材終了日設定.店舗CD = M_店舗.店舗CD "
    xSql = xSql & "    AND M_店舗別食材終了日設定.企業食材CD = ? "
    Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)    '企業食材CD, varchar(13)
    xSql = xSql & "WHERE "
    xSql = xSql & "  M_店舗.企業CD = ? "
    xSql = xSql & "  AND M_店舗.店舗CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          '店舗CD, numeric(4, 0)

    Set apShokuzaiUseOnOff_Tenpo = cfSelectArrayData(xSql, xParameterList, "afGet_ShokuzaiUseOnOff_Tenpo(openPopupDetailLayer_ajax.asp)")
    Select Case apShokuzaiUseOnOff_Tenpo.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apShokuzaiUseOnOff_Tenpo.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    afGet_ShokuzaiUseOnOff_Tenpo = True
End Function


Function afGet_ShokuzaiUseOnOff_Gyotai()
'************************************************************************
'*  関数名      : afGet_ShokuzaiUseOnOff_Gyotai
'*  機能概要    : 使用食材可否・取扱終了設定を取得（業態）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    afGet_ShokuzaiUseOnOff_Gyotai = False
    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  ISNULL(WK_業態不使用食材.企業CD, 0) AS 業態使用不可ﾌﾗｸﾞ "
    xSql = xSql & "  , 0 AS 店舗使用不可ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(M_業態別食材終了日設定.取扱終了日_発注仕入, '9999/99/99') AS 業態取扱終了日_発注仕入 "
    xSql = xSql & "  , '9999/99/99' AS 店舗取扱終了日_発注仕入 "
    xSql = xSql & "  , ISNULL(M_業態別食材終了日設定.取扱終了日_在庫, '9999/99/99') AS 業態取扱終了日_在庫 "
    xSql = xSql & "  , '9999/99/99' AS 店舗取扱終了日_在庫 "
    xSql = xSql & "FROM "
    xSql = xSql & "  M_業態 "
    xSql = xSql & "  LEFT JOIN M_使用食材選択 AS WK_業態不使用食材 WITH (NOLOCK) "
    xSql = xSql & "    ON WK_業態不使用食材.企業CD = M_業態.企業CD "
    xSql = xSql & "    AND WK_業態不使用食材.KeyCD = M_業態.業態CD "
    xSql = xSql & "    AND WK_業態不使用食材.企業食材CD = ? "
    Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)    '企業食材CD, varchar(13)
    xSql = xSql & "    AND WK_業態不使用食材.区分 = 0 "
    xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "    SELECT DISTINCT "
    xSql = xSql & "      M_使用食材選択.企業CD "
    xSql = xSql & "      , M_店舗.業態CD "
    xSql = xSql & "      , M_使用食材選択.企業食材CD "
    xSql = xSql & "    FROM "
    xSql = xSql & "      M_使用食材選択 WITH (NOLOCK) "
    xSql = xSql & "      LEFT JOIN M_店舗 "
    xSql = xSql & "        ON M_店舗.企業CD = M_使用食材選択.企業CD "
    xSql = xSql & "        AND M_店舗.店舗CD = M_使用食材選択.KeyCD "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      M_使用食材選択.区分 = 1 "
    xSql = xSql & "  ) AS WK_店舗不使用食材_業態単位 "
    xSql = xSql & "    ON WK_店舗不使用食材_業態単位.企業CD = M_業態.企業CD "
    xSql = xSql & "    AND WK_店舗不使用食材_業態単位.業態CD = M_業態.業態CD "
    xSql = xSql & "    AND WK_店舗不使用食材_業態単位.企業食材CD = ? "
    Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)    '企業食材CD, varchar(13)
    xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "    SELECT DISTINCT "
    xSql = xSql & "      M_店舗別食材終了日設定.企業CD "
    xSql = xSql & "      , M_店舗.業態CD "
    xSql = xSql & "      , M_店舗別食材終了日設定.企業食材CD "
    xSql = xSql & "    FROM "
    xSql = xSql & "      M_店舗別食材終了日設定 WITH (NOLOCK) "
    xSql = xSql & "      LEFT JOIN M_店舗 "
    xSql = xSql & "        ON M_店舗.企業CD = M_店舗別食材終了日設定.企業CD "
    xSql = xSql & "        AND M_店舗.店舗CD = M_店舗別食材終了日設定.店舗CD "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      M_店舗別食材終了日設定.取扱終了日_発注仕入 <> '9999/99/99' "
    xSql = xSql & "  ) AS WK_店舗別発注終了日_業態単位 "
    xSql = xSql & "    ON WK_店舗別発注終了日_業態単位.企業CD = M_業態.企業CD "
    xSql = xSql & "    AND WK_店舗別発注終了日_業態単位.業態CD = M_業態.業態CD "
    xSql = xSql & "    AND WK_店舗別発注終了日_業態単位.企業食材CD = ? "
    Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)    '企業食材CD, varchar(13)
    xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "    SELECT DISTINCT "
    xSql = xSql & "      M_店舗別食材終了日設定.企業CD "
    xSql = xSql & "      , M_店舗.業態CD "
    xSql = xSql & "      , M_店舗別食材終了日設定.企業食材CD "
    xSql = xSql & "    FROM "
    xSql = xSql & "      M_店舗別食材終了日設定 WITH (NOLOCK) "
    xSql = xSql & "      LEFT JOIN M_店舗 "
    xSql = xSql & "        ON M_店舗.企業CD = M_店舗別食材終了日設定.企業CD "
    xSql = xSql & "        AND M_店舗.店舗CD = M_店舗別食材終了日設定.店舗CD "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      M_店舗別食材終了日設定.取扱終了日_在庫 <> '9999/99/99' "
    xSql = xSql & "  ) AS WK_店舗別在庫終了日_業態単位 "
    xSql = xSql & "    ON WK_店舗別在庫終了日_業態単位.企業CD = M_業態.企業CD "
    xSql = xSql & "    AND WK_店舗別在庫終了日_業態単位.業態CD = M_業態.業態CD "
    xSql = xSql & "    AND WK_店舗別在庫終了日_業態単位.企業食材CD = ? "
    Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)    '企業食材CD, varchar(13)
    xSql = xSql & "  LEFT JOIN M_業態別食材終了日設定 WITH (NOLOCK) "
    xSql = xSql & "    ON M_業態別食材終了日設定.企業CD = M_業態.企業CD "
    xSql = xSql & "    AND M_業態別食材終了日設定.業態CD = M_業態.業態CD "
    xSql = xSql & "    AND M_業態別食材終了日設定.企業食材CD = ? "
    Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)    '企業食材CD, varchar(13)
    xSql = xSql & "WHERE "
    xSql = xSql & "  M_業態.企業CD = ? "
    xSql = xSql & "  AND M_業態.業態CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)         '業態CD, numeric(4, 0)

    Set apShokuzaiUseOnOff_Gyotai = cfSelectArrayData(xSql, xParameterList, "afGet_ShokuzaiUseOnOff_Gyotai(openPopupDetailLayer_ajax.asp)")
    Select Case apShokuzaiUseOnOff_Gyotai.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apShokuzaiUseOnOff_Gyotai.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    afGet_ShokuzaiUseOnOff_Gyotai = True
End Function


Function afGet_OrderBook_Tenpo()
'************************************************************************
'*  関数名      : afGet_OrderBook_Tenpo
'*  機能概要    : オーダーブックの設定を取得（店舗）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    afGet_OrderBook_Tenpo = False
    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    ISNULL(WK_発注用OB.企業CD     , 0) AS 発注用OB登録有無_店舗 "
    xSql = xSql & "  , ISNULL(WK_発注用OB_業態.企業CD, 0) AS 発注用OB登録有無_業態 "
    If aplngZaikoExists = 1 Then
        xSql = xSql & "  , ISNULL(WK_在庫用OB.企業CD     , 0) AS 棚卸用OB登録有無_店舗 "
        xSql = xSql & "  , ISNULL(WK_在庫用OB_業態.企業CD, 0) AS 棚卸用OB登録有無_業態 "
    Else
        xSql = xSql & "  , 0 AS 棚卸用OB登録有無_店舗 "
        xSql = xSql & "  , 0 AS 棚卸用OB登録有無_業態 "
    End If
    xSql = xSql & "FROM "
    xSql = xSql & "  M_店舗 "
    xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "    SELECT DISTINCT "
    xSql = xSql & "      企業CD "
    xSql = xSql & "      , 店舗CD "
    xSql = xSql & "    FROM "
    xSql = xSql & "      M_発注分類 WITH (NOLOCK) "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      M_発注分類.使用区分 in (0, 1) "
    xSql = xSql & "      AND EXISTS ( "
    xSql = xSql & "        SELECT "
    xSql = xSql & "          * "
    xSql = xSql & "        FROM "
    xSql = xSql & "          M_ｵｰﾀﾞﾌﾞｯｸ "
    xSql = xSql & "        WHERE "
    xSql = xSql & "          M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_発注分類.企業CD "
    xSql = xSql & "          AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = M_発注分類.店舗CD "
    xSql = xSql & "          AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_発注分類.発注分類CD "
    xSql = xSql & "          AND M_ｵｰﾀﾞﾌﾞｯｸ.食材CD = ? "
    Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)    '企業食材CD, varchar(13)
    xSql = xSql & "      ) "
    xSql = xSql & "  ) AS WK_発注用OB "
    xSql = xSql & "    ON WK_発注用OB.企業CD = M_店舗.企業CD "
    xSql = xSql & "    AND WK_発注用OB.店舗CD = M_店舗.店舗CD "
    xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "    SELECT DISTINCT "
    xSql = xSql & "      企業CD "
    xSql = xSql & "      , 業態CD "
    xSql = xSql & "    FROM "
    xSql = xSql & "      M_業態発注分類 WITH (NOLOCK) "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      M_業態発注分類.使用区分 in (0, 1) "
    xSql = xSql & "      AND EXISTS ( "
    xSql = xSql & "        SELECT "
    xSql = xSql & "          * "
    xSql = xSql & "        FROM "
    xSql = xSql & "          M_業態ｵｰﾀﾞﾌﾞｯｸ "
    xSql = xSql & "        WHERE "
    xSql = xSql & "          M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_業態発注分類.企業CD "
    xSql = xSql & "          AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = M_業態発注分類.業態CD "
    xSql = xSql & "          AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_業態発注分類.発注分類CD "
    xSql = xSql & "          AND M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD = ? "
    Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)    '企業食材CD, varchar(13)
    xSql = xSql & "      ) "
    xSql = xSql & "  ) AS WK_発注用OB_業態 "
    xSql = xSql & "    ON WK_発注用OB_業態.企業CD = M_店舗.企業CD "
    xSql = xSql & "    AND WK_発注用OB_業態.業態CD = M_店舗.業態CD "
    If aplngZaikoExists = 1 Then
        xSql = xSql & "  LEFT JOIN ( "
        xSql = xSql & "    SELECT DISTINCT "
        xSql = xSql & "      企業CD "
        xSql = xSql & "      , 店舗CD "
        xSql = xSql & "    FROM "
        xSql = xSql & "      M_発注分類 WITH (NOLOCK) "
        xSql = xSql & "    WHERE "
        xSql = xSql & "      M_発注分類.使用区分 in (0, 2) "
        xSql = xSql & "      AND EXISTS ( "
        xSql = xSql & "        SELECT "
        xSql = xSql & "          * "
        xSql = xSql & "        FROM "
        xSql = xSql & "          M_ｵｰﾀﾞﾌﾞｯｸ "
        xSql = xSql & "        WHERE "
        xSql = xSql & "          M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_発注分類.企業CD "
        xSql = xSql & "          AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = M_発注分類.店舗CD "
        xSql = xSql & "          AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_発注分類.発注分類CD "
        xSql = xSql & "          AND M_ｵｰﾀﾞﾌﾞｯｸ.食材CD = ? "
        Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)    '企業食材CD, varchar(13)
        xSql = xSql & "      ) "
        xSql = xSql & "  ) AS WK_在庫用OB "
        xSql = xSql & "    ON WK_在庫用OB.企業CD = M_店舗.企業CD "
        xSql = xSql & "    AND WK_在庫用OB.店舗CD = M_店舗.店舗CD "
        xSql = xSql & "  LEFT JOIN ( "
        xSql = xSql & "    SELECT DISTINCT "
        xSql = xSql & "      企業CD "
        xSql = xSql & "      , 業態CD "
        xSql = xSql & "    FROM "
        xSql = xSql & "      M_業態発注分類 WITH (NOLOCK) "
        xSql = xSql & "    WHERE "
        xSql = xSql & "      M_業態発注分類.使用区分 in (0, 2) "
        xSql = xSql & "      AND EXISTS ( "
        xSql = xSql & "        SELECT "
        xSql = xSql & "          * "
        xSql = xSql & "        FROM "
        xSql = xSql & "          M_業態ｵｰﾀﾞﾌﾞｯｸ "
        xSql = xSql & "        WHERE "
        xSql = xSql & "          M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_業態発注分類.企業CD "
        xSql = xSql & "          AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = M_業態発注分類.業態CD "
        xSql = xSql & "          AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_業態発注分類.発注分類CD "
        xSql = xSql & "          AND M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD = ? "
        Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)    '企業食材CD, varchar(13)
        xSql = xSql & "      ) "
        xSql = xSql & "  ) AS WK_在庫用OB_業態 "
        xSql = xSql & "    ON WK_在庫用OB_業態.企業CD = M_店舗.企業CD "
        xSql = xSql & "    AND WK_在庫用OB_業態.業態CD = M_店舗.業態CD "
    End If
    xSql = xSql & "WHERE "
    xSql = xSql & "  M_店舗.企業CD = ? "
    xSql = xSql & "  AND M_店舗.店舗CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          '店舗CD, numeric(4, 0)

    Set apOrderBook_Tenpo = cfSelectArrayData(xSql, xParameterList, "afGet_OrderBook_Tenpo(openPopupDetailLayer_ajax.asp)")
    Select Case apOrderBook_Tenpo.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apOrderBook_Tenpo.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    afGet_OrderBook_Tenpo = True

End Function

Function afGet_OrderBook_Gyotai()
'************************************************************************
'*  関数名      : afGet_OrderBook_Gyotai
'*  機能概要    : オーダーブックの設定を取得（業態）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    afGet_OrderBook_Gyotai = False
    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    0 AS 発注用OB登録有無_店舗 "
    xSql = xSql & "  , ISNULL(WK_発注用OB_業態.企業CD, 0) AS 発注用OB登録有無_業態 "
    xSql = xSql & "  , 0 AS 棚卸用OB登録有無_店舗 "
    If aplngZaikoExists = 1 Then
        xSql = xSql & "  , ISNULL(WK_在庫用OB_業態.企業CD, 0) AS 棚卸用OB登録有無_業態 "
    Else
        xSql = xSql & "  , 0 AS 棚卸用OB登録有無_業態 "
    End If
    xSql = xSql & "FROM "
    xSql = xSql & "  M_業態 "
    xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "    SELECT DISTINCT "
    xSql = xSql & "      企業CD "
    xSql = xSql & "      , 業態CD "
    xSql = xSql & "    FROM "
    xSql = xSql & "      M_業態発注分類 WITH (NOLOCK) "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      M_業態発注分類.使用区分 in (0, 1) "
    xSql = xSql & "      AND EXISTS ( "
    xSql = xSql & "        SELECT "
    xSql = xSql & "          * "
    xSql = xSql & "        FROM "
    xSql = xSql & "          M_業態ｵｰﾀﾞﾌﾞｯｸ "
    xSql = xSql & "        WHERE "
    xSql = xSql & "          M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_業態発注分類.企業CD "
    xSql = xSql & "          AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = M_業態発注分類.業態CD "
    xSql = xSql & "          AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_業態発注分類.発注分類CD "
    xSql = xSql & "          AND M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD = ? "
    Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)    '企業食材CD, varchar(13)
    xSql = xSql & "      ) "
    xSql = xSql & "  ) AS WK_発注用OB_業態 "
    xSql = xSql & "    ON WK_発注用OB_業態.企業CD = M_業態.企業CD "
    xSql = xSql & "    AND WK_発注用OB_業態.業態CD = M_業態.業態CD "
    If aplngZaikoExists = 1 Then
        xSql = xSql & "  LEFT JOIN ( "
        xSql = xSql & "    SELECT DISTINCT "
        xSql = xSql & "      企業CD "
        xSql = xSql & "      , 業態CD "
        xSql = xSql & "    FROM "
        xSql = xSql & "      M_業態発注分類 WITH (NOLOCK) "
        xSql = xSql & "    WHERE "
        xSql = xSql & "      M_業態発注分類.使用区分 in (0, 2) "
        xSql = xSql & "      AND EXISTS ( "
        xSql = xSql & "        SELECT "
        xSql = xSql & "          * "
        xSql = xSql & "        FROM "
        xSql = xSql & "          M_業態ｵｰﾀﾞﾌﾞｯｸ "
        xSql = xSql & "        WHERE "
        xSql = xSql & "          M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_業態発注分類.企業CD "
        xSql = xSql & "          AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = M_業態発注分類.業態CD "
    xSql = xSql & "          AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_業態発注分類.発注分類CD "
        xSql = xSql & "          AND M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD = ? "
        Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)    '企業食材CD, varchar(13)
        xSql = xSql & "      ) "
        xSql = xSql & "  ) AS WK_在庫用OB_業態 "
        xSql = xSql & "    ON WK_在庫用OB_業態.企業CD = M_業態.企業CD "
        xSql = xSql & "    AND WK_在庫用OB_業態.業態CD = M_業態.業態CD "
    End If
    xSql = xSql & "WHERE "
    xSql = xSql & "  M_業態.企業CD = ? "
    xSql = xSql & "  AND M_業態.業態CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)         '業態CD, numeric(4, 0)

    Set apOrderBook_Gyotai = cfSelectArrayData(xSql, xParameterList, "afGet_OrderBook_Gyotai(openPopupDetailLayer_ajax.asp)")
    Select Case apOrderBook_Gyotai.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apOrderBook_Gyotai.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    afGet_OrderBook_Gyotai = True

End Function

Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する（親処理）
'*  引数        : 無し
'*  備考            : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************

    Call asCreateHtml_Header_Root()

    Call asCreateHtml_Contents_Root()

End Sub

Sub asCreateHtml_Header_Root()
'************************************************************************
'*  関数名      : asCreateHtml_Header_Root()
'*  機能概要    : 検索処理結果HTMLを出力する（ヘッダ部分親処理）
'*  引数        : 無し
'*  備考            : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************

%>
<div class="clearfix">
    <div id="divDetailHeader" style="width:800px;margin : 5px;">
        <table class="tbl_radius tbl_shadow" style="width:100%">
        <tr>
            <td style="width:50%">
                <% Call asCreateHtml_HeaderLeft() %>
            </td>
            <td style="width:50%;">
                <% Call asCreateHtml_HeaderRight() %>
            </td>
        </tr>
        </table>
    </div>
</div>
<%
End Sub
%>


<%
Sub asCreateHtml_HeaderLeft()
'************************************************************************
'*  関数名      : asCreateHtml_HeaderLeft()
'*  機能概要    : 検索処理結果HTMLを出力する（ヘッダ部分左側テーブル）
'*  引数        : 無し
'*  備考            : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************    

    Dim xstrShokuzaiCdAndName
    Dim xstrTenpoCdAndName
    Dim xstrKigyoCdAndName
    Dim xstrGyotaiOrTenpo_Title
    Dim xstrGyotaiOrTenpo
    Dim xstrGyoshaShokuzaiCd
    Dim xstrKigyoShokuzaiCd

    Dim xstrShiiresakiCd
    Dim xstrShiiresakiName
    Dim xstrKirikaeDay
    Dim xlngShokuzaiID_Living
    Dim xstrShiiresakiNewOrOld
    Dim xstrHaisoTenpoCd
    Dim xstrHaisoTenpoName
    Dim xstrShiiresakiCdAndName

    '半製品か否かで取得先が変わる
    '企業食材CD、業者食材CD、食材名称

    '食材
    If aplngShokuzaiID <> 0 Then
        '半製品でない場合
        xstrKigyoShokuzaiCd         = cStr(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_KIGYOSHOKUZAICD, 0))
        If xstrKigyoShokuzaiCd = "" Then
            xstrKigyoShokuzaiCd = "（未設定）"
        Else
            xstrKigyoShokuzaiCd = "（" & xstrKigyoShokuzaiCd & "）"
        End If
        xstrShokuzaiCdAndName       = xstrKigyoShokuzaiCd  & apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_KIGYOSHOKUZAINAME, 0)
        xstrGyoshaShokuzaiCd        = apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_GYOSHASHOKUZAICD, 0)

    Else
        '半製品の場合
        xstrShokuzaiCdAndName   = "（" & cStr(apstrKigyoShokuzaiCd) & "）" & apKigyoShokuzaiMaster.RecordTbl(P_CON_KIGYO_SHOKUZAI_IDX_SHOKUZAI_NAME, 0) & "　　半製品"
    End If

    '店舗、業態
    If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then
        xstrGyotaiOrTenpo_Title = "店舗"
        xstrGyotaiOrTenpo       = "（" & cStr(aplngTenpoCd) & "）" & apTenpoTankaUse_Tenpo.RecordTbl(P_CON_TENPO_TANAKA_TENPO_IDX_TENPO_NAME, 0)
    Else
        xstrGyotaiOrTenpo_Title = "業態"
        xstrGyotaiOrTenpo       = "（" & cStr(aplngGyotaiCd) & "）" & apTenpoTankaUse_Gyotai.RecordTbl(P_CON_TENPO_TANAKA_GYOTAI_IDX_GYOTAI_NAME, 0)
    End If

    '企業、仕入先
    If apstrWkComType = CON_HONBU  Then
        xstrKigyoCdAndName = ""
        '仕入先
        If aplngShokuzaiID <> 0 Then
            xstrShiiresakiCd        = cLng(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_SHIIRESAKICD, 0))
            xstrShiiresakiName      = apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_SHIIRESAKINAME, 0)
            xstrHaisoTenpoCd        = cLng(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_HAISOBUMONCD, 0))
            xstrHaisoTenpoName      = apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_HAISOBUMONNAME, 0)
        
        Else
            xstrShiiresakiCd        = 0
            xstrShiiresakiName      = ""
            xstrHaisoTenpoCd        = cLng(apKigyoShokuzaiMaster.RecordTbl(P_CON_KIGYO_SHOKUZAI_IDX_TENPO_CD, 0))
            xstrHaisoTenpoName      = apKigyoShokuzaiMaster.RecordTbl(P_CON_KIGYO_SHOKUZAI_IDX_TENPO_NAME, 0)
        End If    
        xstrShiiresakiNewOrOld = ""
        If aplngShokuzaiID <> 0 Then
            xstrKirikaeDay = "9999/99/99"
            xlngShokuzaiID_Living = aplngShokuzaiID
            If apGyoshaShokuzaiCount.firstdata > 1 Then
                If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then
                    xstrKirikaeDay = apShokuzaiShiiresakiConfig_Tenpo.RecordTbl(P_CON_SHOKUZAI_SIIRE_IDX_SIIRESAKI_STARTDAY, 0)
                    xlngShokuzaiID_Living = cLng(apShokuzaiShiiresakiConfig_Tenpo.RecordTbl(P_CON_SHOKUZAI_SIIRE_IDX_SHOKUZAI_ID, 0))
                Else
                    xstrKirikaeDay = apShokuzaiShiiresakiConfig_Gyotai.RecordTbl(P_CON_SHOKUZAI_SIIRE_IDX_SIIRESAKI_STARTDAY, 0)
                    xlngShokuzaiID_Living = cLng(apShokuzaiShiiresakiConfig_Gyotai.RecordTbl(P_CON_SHOKUZAI_SIIRE_IDX_SHOKUZAI_ID, 0))
                End If

            End If
            If xstrKirikaeDay <> "9999/99/99" Then
                If xlngShokuzaiID_Living <> aplngShokuzaiID Then
                    xstrShiiresakiNewOrOld = "（旧）"
                Else
                    xstrShiiresakiNewOrOld = "（新）"
                End If
            Else
            End If
        Else
            '半製品の場合は新旧とも付加なし
        End If
        If xstrHaisoTenpoCd <> 0 Then 
            '配送
            xstrShiiresakiCdAndName = "（配送）" & xstrHaisoTenpoName & "　" & xstrShiiresakiNewOrOld & afFormat_Date(xstrKirikaeDay)
        Else   
            '仕入先
            xstrShiiresakiCdAndName = xstrShiiresakiName & xstrShiiresakiNewOrOld & afFormat_Date(xstrKirikaeDay)
        End If
    Else
        xstrKigyoCdAndName = "（" & cStr(aplngKigyoCd) & "）" & apShokuzaiSetteiKubun.RecordTbl(P_CON_KIGYO_SHUSEI_KIGYONAME, 0)
        xstrShiiresakiCdAndName = ""
    End If


%>
    <table class="tbl_radius tbl_shadow tbl_border" style="width:100%;">
        <tr>
            <td class="cell_header2 cell_left" style="width:100px;">
                食材
            </td>
            <td class="cell_field cell_left" style="width:auto;">
                <% cwStr(xstrShokuzaiCdAndName) %>
            </td>
        </tr>
        <% If apstrWkComType = CON_SIIRE Then %>
        <tr>
            <td class="cell_header2 cell_left">
                企業
            </td>
            <td class="cell_field cell_left">
                <% cwStr(xstrKigyoCdAndName) %>
            </td>
        </tr>
        <% End If %>                    
        <tr>
            <td class="cell_header2 cell_left">
                <% cwStr(xstrGyotaiOrTenpo_Title) %>
            </td>
            <td class="cell_field cell_left">
                <% cwStr(xstrGyotaiOrTenpo) %>
            </td>
        </tr>
        <% If apstrWkComType = CON_HONBU Then %>
            <tr>
                <td class="cell_header2 cell_left">
                    仕入先
                </td>
                <td class="cell_field cell_left">
                    <% cwStr(xstrShiiresakiCdAndName) %>
                </td>
            </tr>
        <% End If %>
        <% If aplngShokuzaiID <> 0 Then %>
        <tr>
            <td class="cell_header2 cell_left">
                業者食材CD
            </td>
            <td class="cell_field cell_left">
                <% cwStr(xstrGyoshaShokuzaiCd) %>
            </td>
        </tr>
        <% End If %>
    </table>
<%
End Sub     
%>


<%
Sub asCreateHtml_HeaderRight()
'************************************************************************
'*  関数名      : asCreateHtml_HeaderRight()
'*  機能概要    : 検索処理結果HTMLを出力する（ヘッダ部分右側テーブル）
'*  引数        : 無し
'*  備考            : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************    
%>
    <table class="tbl_radius tbl_shadow" style="width:100%;margin-left:10px;bottom:0px">
        <tr>
            <td class="cell_size" colspan="4" style="text-align:left">
                基準日：<% cwStr(apdateKijunDate) %>
            </td>
        </tr>
        <tr>
            <td class="cell_size cell_highlight_red" style="width:20px;">
                
            </td>
            <td class="cell_size cell_left" style="width:200px;">
                ：利用できない原因となる設定
            </td>
            <td class="cell_size cell_highlight_yellow" style="width:20px">
                
            </td>
            <td class="cell_size cell_left" style="width:auto;">
                ：現在利用中の食材
            </td>
        </tr>
    </table>
<%
End Sub
%>


<%
Sub asCreateHtml_Contents_Root()
'************************************************************************
'*  関数名      : asCreateHtml_Contents_Root()
'*  機能概要    : 検索処理結果HTMLを出力する（リスト（テーブル）部分親処理）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************

    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    Call csOutputLogDebug("asCreateHtml_Contents_Root(openPopupDetailLayer_ajax.asp)", "asCreateHtml_Contents_Root START", agblnDebugMode)

    %>
    <table class="tbl_radius tbl_shadow tbl_border" style="width:1000px">

    <% If apstrWkComType = CON_HONBU And aplngShokuzaiID <> 0 Then %>

        <% '本部ログイン、通常食材
        Call asCreateHtml_ContentsSub_Title()
        Call asCreateHtml_ContentsSub_TenpoShiire()
        Call asCreateHtml_ContentsSub_Shokuzai()
        Call asCreateHtml_ContentsSub_GyotaiTenpo()
        Call asCreateHtml_ContentsSub_OrderBook()
        Call asCreateHtml_ContentsSub_ShokuzaiDetail()
        Call asCreateHtml_ContentsSub_TenpoTanka()
        %>
    <% ElseIf apstrWkComType = CON_HONBU And aplngShokuzaiID = 0 Then %>
        <% '本部ログイン、半製品
        Call asCreateHtml_ContentsSub_Title()
        Call asCreateHtml_ContentsSub_Shokuzai()
        Call asCreateHtml_ContentsSub_GyotaiTenpo()
        Call asCreateHtml_ContentsSub_OrderBook()
        Call asCreateHtml_ContentsSub_ShokuzaiDetail()
        %>
    <% ElseIf apstrWkComType = CON_SIIRE Then %>
        <% '仕入先ログイン
        Call asCreateHtml_ContentsSub_Title()
        If aplngShokuzaiID <> 0 Then
            Call asCreateHtml_ContentsSub_TenpoShiire()
        End If
        Call asCreateHtml_ContentsSub_Shokuzai()
        Call asCreateHtml_ContentsSub_GyotaiTenpo()
        Call asCreateHtml_ContentsSub_OrderBook()
        Call asCreateHtml_ContentsSub_ShokuzaiDetail()
        If aplngShokuzaiID <> 0 Then
            Call asCreateHtml_ContentsSub_TenpoTanka()
        End If
        %>
    <% End If %>
    </table>
    <input type="hidden" id="hidOpenPopupResult"    value="0" />
    <input type="hidden" id="strSourceId" />
    <%

End Sub
%>

<%
Sub asCreateHtml_ContentsSub_Title()
'************************************************************************
'*  関数名      : asCreateHtml_ContentsSub_Title()
'*  機能概要    : 検索処理結果HTMLを出力する（リスト（テーブル）部分タイトル）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
%>
    <tr>
        <td class="cell_header cell_center" colspan="2" style="width:auto;border-bottom:hidden">
            設定項目
        </td>
        <td class="cell_header cell_center" style="width:180px">
            設定状況
        </td>
        <td class="cell_header cell_center" style="width:190px;vertical-align:central">
            <table class="tbl_radius tbl_shadow" style="width:100%">
                <tr>
                    <td style="width:20%">

                    </td>
                    <td style="width:auto;text-align:center;color:white">
                        設定変更先
                    </td>
                    <td style="width:20%">
                        <img src="<% cwStr(P_CON_IMG_GOTO_EVERY_FUNCTION) %>" style="float:right">
                    </td>
                </tr>
            </table>
        </td>
        <td class="cell_header cell_center" style="width:auto">
            備考
        </td>
    </tr>
    <%
End Sub
%>

<% 
Sub asCreateHtml_ContentsSub_TenpoShiire()
'************************************************************************
'*  関数名      : asCreateHtml_ContentsSub_TenpoShiire()
'*  機能概要    : 検索処理結果HTMLを出力する（リスト（テーブル）部分店舗、仕入先）
'*  引数        : 無し
'*  備考        : 半製品ではこのメソッドは呼ばない前提
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    
    If aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
        '業態基準検索時は対応なし
        Exit Sub
    End If
    '●「設定状況」の設定
    '店舗仕入先選択
    Dim xstrExist
    Dim xstrHighlightExist
    If cLng(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_TENPOSIIRESAKI_SENTAKU, 0)) <> 0 Then
        xstrExist = P_CON_TENPO_SIIRESAKI_EXIST
        xstrHighlightExist = ""
    Else
        xstrExist = P_CON_TENPO_SIIRESAKI_NOTEXIST
        xstrHighlightExist = " cell_highlight_red "
    End If

    '●店舗取引終了日
    Dim xstrTorihikiEndDay
    Dim xstrHighlightEndDay
    xstrTorihikiEndDay = afFormat_Date(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_END_DATE_TENPO_TORIHIKI, 0))
    xstrHighlightEndDay = ""
    If apdateKijunDate > xstrTorihikiEndDay And xstrTorihikiEndDay <> "" Then
        xstrHighlightEndDay = " cell_highlight_red " 
    End If

    '「備考」欄のコメント設定
    Dim xstrComment_0
    Dim xstrComment_1
    If apstrWkComType = CON_HONBU Then
        xstrComment_0 = P_CON_HONBU_SHOKUZAI_TENPO_SIIRESAKI_LINK_0_0
        xstrComment_1 = P_CON_HONBU_SHOKUZAI_TENPO_SIIRESAKI_LINK_0_1
    Else
        xstrComment_0 = P_CON_SIIRE_SHOKUZAI_TENPO_SIIRESAKI_LINK_0_0
        xstrComment_1 = P_CON_SIIRE_SHOKUZAI_TENPO_SIIRESAKI_LINK_0_1
    End If

%>
    <tr>
        <td class="cell_size cell_highlight_orange cell_left cell_border_top" colspan="5">
            店舗と仕入先の紐付けに関する項目
        </td>
    </tr>
    <tr>
        <td class="cell_size cell_highlight_orange" style="width:20px">
            
        </td>
        <td class="cell_header2 cell_left cell_border" style="width:170px">
            店舗仕入先選択
        </td>
        <td class="cell_field cell_border cell_center <% cwStr(xstrHighlightExist) %>" style="width:auto">
            <% cwStr(xstrExist) %>
        </td>
        <td class="cell_field cell_border cell_center" rowspan="2" style="width:auto">
            <% If apstrWkComType = CON_HONBU Then %>
            <a href="#" onclick="asOpenNewWindowTMF350(<% cwStr(aplngRowIndex) %>)">
            店舗仕入先選択
            </a>
            <% End If %>
        </td>
        <td class="cell_field cell_left cell_border" rowspan="2" >
            <p>
                <% cwStr(xstrComment_0) %>
                <br />
                <% cwStr(xstrComment_1) %>
            </p>
        </td>
    </tr>
    <tr>
        <td class="cell_size cell_highlight_orange" style="width:auto">
            
        </td>
        <td class="cell_header2 cell_left cell_border" style="width:auto">
            店舗取引終了日
        </td>
        <td class="cell_field cell_border cell_center <% cwStr(xstrHighlightEndDay) %>" style="width:auto">
            <% cwStr(xstrTorihikiEndDay) %>
        </td>
    </tr>
<%
End Sub
%>


<%
Sub asCreateHtml_ContentsSub_Shokuzai()
'************************************************************************
'*  関数名      : asCreateHtml_ContentsSub_Shokuzai()
'*  機能概要    : 検索処理結果HTMLを出力する（リスト（テーブル）部分食材）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************

    '●承認ステータス
    Dim xlngApprovalStatus
    Dim xstrApprovalStatus
    Dim xstrHighlightStatus
    Dim xstrApprovalStatus_Memo_0
    Dim xstrApprovalStatus_Memo_1
    
    '半製品でない場合のみ取得
    If aplngShokuzaiID <> 0 Then
        xlngApprovalStatus = cLng(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_STATUS, 0))
        xstrApprovalStatus = aparrApproveStatusNameJyoken(xlngApprovalStatus)
        If xlngApprovalStatus = P_CON_APPROVAL_STATUS_NEW Or xlngApprovalStatus = P_CON_APPROVAL_STATUS_REJECT_NEW Then
            xstrHighlightStatus = " cell_highlight_red "
        End If
        xstrApprovalStatus_Memo_0 = ""
        xstrApprovalStatus_Memo_1 = ""
        If apstrWkComType = CON_HONBU Then
            xstrApprovalStatus_Memo_0 = P_CON_HONBU_SHOKUZAI_SHOKUZAI_CONFIG_0
            xstrApprovalStatus_Memo_1 = ""
        Else
            xstrApprovalStatus_Memo_0 = P_CON_SIIRE_SHOKUZAI_SHOKUZAI_CONFIG_0_0
            xstrApprovalStatus_Memo_1 = P_CON_SIIRE_SHOKUZAI_SHOKUZAI_CONFIG_0_1
        End If
    End If

    '●使用食材設定単位
    Dim xstrUseShokuzaiTani
    xstrUseShokuzaiTani = aparrUseShokuzaiName(cLng(apShokuzaiSetteiKubun.RecordTbl(P_CON_KIGYO_SHUSEI_SETTEIKUBUN, 0)))

    '●使用食材選択
    Dim xlngGyotaiNoUseFlag
    Dim xlngTenpoNoUseFlag
    Dim xstrUseShokuzaiSentaku
    Dim xstrHighlightSentaku
    Dim xstrUseShokuzaiSentaku_Memo_0
    Dim xstrUseShokuzaiSentaku_Memo_1

    If apblnKigyoShokuzaiMasterExist Then
        '企業食材があれば、各個設定
        If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then
            xlngGyotaiNoUseFlag = cLng(apShokuzaiUseOnOff_Tenpo.RecordTbl(P_CON_SHOKUZAI_USE_ONOFF_GYOTAI_FLAG, 0))
            xlngTenpoNoUseFlag  = cLng(apShokuzaiUseOnOff_Tenpo.RecordTbl(P_CON_SHOKUZAI_USE_ONOFF_TENPO_FLAG, 0))
        Else
            xlngGyotaiNoUseFlag = cLng(apShokuzaiUseOnOff_Gyotai.RecordTbl(P_CON_SHOKUZAI_USE_ONOFF_GYOTAI_FLAG, 0))
            xlngTenpoNoUseFlag  = cLng(apShokuzaiUseOnOff_Gyotai.RecordTbl(P_CON_SHOKUZAI_USE_ONOFF_TENPO_FLAG, 0))
        End If
        If (xlngGyotaiNoUseFlag <> 0) Then
            xstrUseShokuzaiSentaku = "業態使用不可"
            xstrHighlightSentaku   = " cell_highlight_red "
        ElseIf (xlngTenpoNoUseFlag <> 0) Then
            xstrUseShokuzaiSentaku = "店舗使用不可"
            xstrHighlightSentaku   = " cell_highlight_red "
        Else
            xstrUseShokuzaiSentaku = "使用可"
            xstrHighlightSentaku   = ""
        End If
    Else
        '企業食材が無い場合は空白設定
        xstrUseShokuzaiSentaku = ""
        xstrHighlightSentaku   = ""
    End If


    If apstrWkComType = CON_HONBU Then
        If aplngShokuzaiID <> 0 Then
            xstrUseShokuzaiSentaku_Memo_0 = P_CON_HONBU_SHOKUZAI_SHOKUZAI_CONFIG_2_0
            xstrUseShokuzaiSentaku_Memo_1 = P_CON_HONBU_SHOKUZAI_SHOKUZAI_CONFIG_2_1
        Else
            xstrUseShokuzaiSentaku_Memo_0 = P_CON_HONBU_HANSEIHIN_SHOKUZAI_CONFIG_1_0
            xstrUseShokuzaiSentaku_Memo_1 = P_CON_HONBU_HANSEIHIN_SHOKUZAI_CONFIG_1_1
        End If
    Else
        xstrUseShokuzaiSentaku_Memo_0 = P_CON_SIIRE_SHOKUZAI_SHOKUZAI_CONFIG_2_0
        xstrUseShokuzaiSentaku_Memo_1 = P_CON_SIIRE_SHOKUZAI_SHOKUZAI_CONFIG_2_1
    End If

    '●食材取扱開始日、終了日
    Dim xstrShokuzaiStartDay
    Dim xstrShokuzaiEndDay
    Dim xstrLabelStartDay
    Dim xstrLabelEndDay
    Dim xstrHighlightStartDay
    Dim xstrHighlightEndDay
    Dim xstrUseShokuzaiDay_Memo_0
    Dim xstrUseShokuzaiDay_Memo_1
    
    If aplngShokuzaiID <> 0 Then
        '半製品でない場合
        xstrLabelStartDay = "食材取扱開始日"
        xstrLabelEndDay   = "食材取扱終了日"
        xstrShokuzaiStartDay = afFormat_Date(cStr(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_STARTDAY, 0)))
        xstrShokuzaiEndDay   = afFormat_Date(cStr(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_ENDDAY, 0)))
    Else
        '半製品の場合
        xstrLabelStartDay = "半製品取扱開始日"
        xstrLabelEndDay   = "半製品取扱終了日"
        xstrShokuzaiStartDay = afFormat_Date(cStr(apKigyoShokuzaiMaster.RecordTbl(P_CON_KIGYO_SHOKUZAI_IDX_START_DATE_HANSEIHIN, 0)))
        xstrShokuzaiEndDay   = afFormat_Date(cStr(apKigyoShokuzaiMaster.RecordTbl(P_CON_KIGYO_SHOKUZAI_IDX_END_DATE_HANSEIHIN, 0)))
    End If
    If apdateKijunDate < xstrShokuzaiStartDay Then
        xstrHighlightStartDay = " cell_highlight_red "
    End If    
    If apdateKijunDate > xstrShokuzaiEndDay And xstrShokuzaiEndDay <> "" Then
        xstrHighlightEndDay = " cell_highlight_red "
    End If    
    If apstrWkComType = CON_HONBU Then
        If aplngShokuzaiID <> 0 Then
            xstrUseShokuzaiDay_Memo_0 = P_CON_HONBU_SHOKUZAI_SHOKUZAI_CONFIG_3_0
            xstrUseShokuzaiDay_Memo_1 = P_CON_HONBU_SHOKUZAI_SHOKUZAI_CONFIG_3_1
        Else
            xstrUseShokuzaiDay_Memo_0 = ""
            xstrUseShokuzaiDay_Memo_1 = ""
        End If
    Else
        xstrUseShokuzaiDay_Memo_0 = P_CON_SIIRE_SHOKUZAI_SHOKUZAI_CONFIG_3_0
        xstrUseShokuzaiDay_Memo_1 = P_CON_SIIRE_SHOKUZAI_SHOKUZAI_CONFIG_3_1
    End If

%>
    <tr>
        <td class="cell_size cell_highlight_orange cell_left cell_border_top" colspan="5">
            食材設定に関する項目
        </td>
    </tr>
    <% '承認ステータスは半製品では不要' %>
    <% If aplngShokuzaiID <> 0 Then %>
    <tr>
        <td class="cell_size cell_highlight_orange" style="width:20px">
            
        </td>
        <td class="cell_header2 cell_border cell_left" style="width:170px">
            承認ステータス
        </td>
        <td class="cell_field cell_border cell_center <% cwStr(xstrHighlightStatus) %>" style="width:auto">
            <% cwStr(xstrApprovalStatus) %>
        </td>
        <td class="cell_field cell_border cell_center" style="width:auto">
            <% If apstrWkComType = CON_HONBU Then %>
                <%' 未承認(1次承認・差戻しも含む)データの場合は承認一覧画面のポップアップリンクを表示する'%>
                <% If   aplngApprovalStatus = P_CON_APPROVAL_STATUS_NEW _ %>
                <%   Or aplngApprovalStatus = P_CON_APPROVAL_STATUS_UPDATE _ %>
                <%   Or aplngApprovalStatus = P_CON_APPROVAL_STATUS_1ST_APPROVE_NEW _ %>
                <%   Or aplngApprovalStatus = P_CON_APPROVAL_STATUS_1ST_APPROVE_UPD _ %>
                <%   Or aplngApprovalStatus = P_CON_APPROVAL_STATUS_REJECT_1ST_APPROVE_NEW _ %>
                <%   Or aplngApprovalStatus = P_CON_APPROVAL_STATUS_REJECT_1ST_APPROVE_UPD Then %>
                    <a href="#" onclick="asOpenNewWindowTMF430(<% cwStr(aplngRowIndex) %>)">
                    食材承認
                    </a>
                <% Else %>
                    食材承認
                <% End If %>
            <% End If %>
        </td>
        <td class="cell_field cell_border cell_left" >
            <p>
                <% cwStr(xstrApprovalStatus_Memo_0) %>
                <% If xstrApprovalStatus_Memo_0 <> "" Then %>
                    <br />
                    <% cwStr(xstrApprovalStatus_Memo_1) %>
                <% End If %>
            </p>
        </td>
    </tr>
    <% End If %>

    <tr>
        <td class="cell_size cell_highlight_orange" style="width:20px">
            
        </td>
        <td class="cell_header2 cell_border cell_left" style="width:170px">
            使用食材選択設定単位
        </td>
        <td class="cell_field cell_border cell_center" style="width:auto">
            <% cwStr(xstrUseShokuzaiTani) %>
        </td>
        <td class="cell_field cell_border cell_center" style="width:auto">
            
        </td>
        <td class="cell_field cell_border cell_left" >
            <p>
                <% cwStr(P_CON_HONBU_SHOKUZAI_SHOKUZAI_CONFIG_1) %>
            </p>
        </td>
    </tr>
    <tr>
        <td class="cell_size cell_highlight_orange" style="width:20px">
            
        </td>
        <td class="cell_header2 cell_border cell_left" style="width:170px">
            使用食材選択
        </td>
        <td class="cell_field cell_border cell_center <% cwStr(xstrHighlightSentaku) %>" style="width:auto">
            <% cwStr(xstrUseShokuzaiSentaku) %>
        </td>
        <td class="cell_field cell_border cell_center" style="width:auto">
            <a href="#" onclick="asOpenNewWindowTMFK00(<% cwStr(aplngRowIndex) %>)">
            食材使用可否・取扱終了設定
            </a>
        </td>
        <td class="cell_field cell_border cell_left" >
            <p>
                <% cwStr(xstrUseShokuzaiSentaku_Memo_0) %>
                <br />
                <% cwStr(xstrUseShokuzaiSentaku_Memo_1) %>
            </p>
        </td>
    </tr>

    <tr>
        <td class="cell_size cell_highlight_orange" style="width:20px">
            
        </td>
        <td class="cell_header2 cell_border cell_left" style="width:170px">
            <% cwStr(xstrLabelStartDay) %>
        </td>
        <td class="cell_field cell_border cell_center <% cwStr(xstrHighlightStartDay) %>" style="width:auto">
            <% cwStr(xstrShokuzaiStartDay) %>
        </td>
        <td class="cell_field cell_border cell_center" style="width:auto" rowspan="2">
            <% If apstrWkComType = CON_HONBU Then %>
                <% If aplngApprovalStatus = P_CON_APPROVAL_STATUS_APPROVE Then %>
                    <a href="#" onclick="asOpenNewWindowTMF430(<% cwStr(aplngRowIndex) %>)">
                    企業食材マスタ
                    </a>
                <% End If %>
            <% Else %>
                <a href="#" onclick="asOpenNewWindowTMF210(<% cwStr(aplngRowIndex) %>)">
                業者食材マスタ
                </a>
            <% End If %>
        </td>
        <td class="cell_field cell_border cell_left" rowspan="2">
            <p>
                <% cwStr(xstrUseShokuzaiDay_Memo_0) %>
                <br />
                <% cwStr(xstrUseShokuzaiDay_Memo_1) %>
            </p>
        </td>
    </tr>
    <tr>
        <td class="cell_size cell_highlight_orange" style="width:auto">
            
        </td>
        <td class="cell_header2 cell_border cell_left" style="width:auto">
            <% cwStr(xstrLabelEndDay) %>
        </td>
        <td class="cell_field cell_border cell_center <% cwStr(xstrHighlightEndDay) %>" style="width:auto">
            <% cwStr(xstrShokuzaiEndDay) %>
        </td>
    </tr>
<%
End Sub
%>

<%
Sub asCreateHtml_ContentsSub_GyotaiTenpo()
'************************************************************************
'*  関数名      : asCreateHtml_ContentsSub_GyotaiTenpo()
'*  機能概要    : 検索処理結果HTMLを出力する（リスト（テーブル）部分業態、店舗）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    '●業態【発注仕入】取扱終了日
    Dim xstrEndDay_Hacchu_Gyotai
    Dim xstrHighlight_Hacchu_Gyotai
    '●業態【在庫】取扱終了日
    Dim xstrEndDay_Zaiko_Gyotai
    Dim xstrHighlight_Zaiko_Gyotai
    '●店舗【発注仕入】取扱終了日
    Dim xstrEndDay_Hacchu_Tenpo
    Dim xstrHighlight_Hacchu_Tenpo
    '●店舗【在庫】取扱終了日
    Dim xstrEndDay_Zaiko_Tenpo
    Dim xstrHighlight_Zaiko_Tenpo

    If apblnKigyoShokuzaiMasterExist Then
        '企業食材がある場合は、各個設定
        If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then
            xstrEndDay_Hacchu_Gyotai = afFormat_Date(cStr(apShokuzaiUseOnOff_Tenpo.RecordTbl(P_CON_SHOKUZAI_USE_ONOFF_GYOTAI_END_DAY_HACCHU, 0)))
            xstrEndDay_Zaiko_Gyotai  = afFormat_Date(cStr(apShokuzaiUseOnOff_Tenpo.RecordTbl(P_CON_SHOKUZAI_USE_ONOFF_GYOTAI_END_DAY_ZAIKO , 0)))
            xstrEndDay_Hacchu_Tenpo  = afFormat_Date(cStr(apShokuzaiUseOnOff_Tenpo.RecordTbl(P_CON_SHOKUZAI_USE_ONOFF_TENPO_END_DAY_HACCHU , 0)))
            xstrEndDay_Zaiko_Tenpo   = afFormat_Date(cStr(apShokuzaiUseOnOff_Tenpo.RecordTbl(P_CON_SHOKUZAI_USE_ONOFF_TENPO_END_DAY_ZAIKO  , 0)))
        Else
            xstrEndDay_Hacchu_Gyotai = afFormat_Date(cStr(apShokuzaiUseOnOff_Gyotai.RecordTbl(P_CON_SHOKUZAI_USE_ONOFF_GYOTAI_END_DAY_HACCHU, 0)))
            xstrEndDay_Zaiko_Gyotai  = afFormat_Date(cStr(apShokuzaiUseOnOff_Gyotai.RecordTbl(P_CON_SHOKUZAI_USE_ONOFF_GYOTAI_END_DAY_ZAIKO , 0)))
            xstrEndDay_Hacchu_Tenpo  = P_CON_END_A_PORTION_OF_TENPO
            xstrEndDay_Zaiko_Tenpo   = P_CON_END_A_PORTION_OF_TENPO
        End If

        xstrHighlight_Hacchu_Gyotai = ""
        If apdateKijunDate > xstrEndDay_Hacchu_Gyotai And xstrEndDay_Hacchu_Gyotai <> "" Then
            xstrHighlight_Hacchu_Gyotai = " cell_highlight_red "
        End If
        xstrHighlight_Zaiko_Gyotai = ""
        If apdateKijunDate > xstrEndDay_Zaiko_Gyotai And xstrEndDay_Zaiko_Gyotai <> "" Then
            xstrHighlight_Zaiko_Gyotai = " cell_highlight_red "
        End If
        xstrHighlight_Hacchu_Tenpo = ""
        If apdateKijunDate > xstrEndDay_Hacchu_Tenpo And xstrEndDay_Hacchu_Tenpo <> "" And xstrEndDay_Hacchu_Tenpo <> P_CON_END_A_PORTION_OF_TENPO Then
            xstrHighlight_Hacchu_Tenpo = " cell_highlight_red "
        End If
        xstrHighlight_Zaiko_Tenpo = ""
        If apdateKijunDate > xstrEndDay_Zaiko_Tenpo And xstrEndDay_Zaiko_Tenpo <> "" And xstrEndDay_Zaiko_Tenpo <> P_CON_END_A_PORTION_OF_TENPO Then
            xstrHighlight_Zaiko_Tenpo = " cell_highlight_red "
        End If
    Else
        '企業食材が無い場合は空白設定
            xstrEndDay_Hacchu_Gyotai = ""
            xstrEndDay_Zaiko_Gyotai  = ""
            xstrEndDay_Hacchu_Tenpo  = ""
            xstrEndDay_Zaiko_Tenpo   = ""
            xstrHighlight_Hacchu_Gyotai = ""
            xstrHighlight_Hacchu_Tenpo  = ""
            xstrHighlight_Zaiko_Gyotai  = ""
            xstrHighlight_Zaiko_Tenpo   = ""
    End If

    '●備考
    Dim xstrGyotaiTenpo_Memo_0
    Dim xstrGyotaiTenpo_Memo_1
    If apstrWkComType = CON_HONBU Then
        If aplngShokuzaiID <> 0 Then
            xstrGyotaiTenpo_Memo_0 = P_CON_HONBU_SHOKUZAI_GYOTAI_TENPO_SHOKUZAI_END_0_0
            xstrGyotaiTenpo_Memo_1 = P_CON_HONBU_SHOKUZAI_GYOTAI_TENPO_SHOKUZAI_END_0_1
        Else
            xstrGyotaiTenpo_Memo_0 = P_CON_HONBU_HANSEIHIN_GYOTAI_TENPO_SHOKUZAI_END_0_0
            xstrGyotaiTenpo_Memo_1 = P_CON_HONBU_HANSEIHIN_GYOTAI_TENPO_SHOKUZAI_END_0_1
        End If
    Else
        xstrGyotaiTenpo_Memo_0 = P_CON_SIIRE_SHOKUZAI_GYOTAI_TENPO_SHOKUZAI_END_0_0
        xstrGyotaiTenpo_Memo_1 = P_CON_SIIRE_SHOKUZAI_GYOTAI_TENPO_SHOKUZAI_END_0_1
    End If

    '●縦の項目数（在庫無しか否か）
    Dim xlngRowspanSize
    Dim xlngRowspanAllSize
    If aplngZaikoExists = 1 Then
        xlngRowspanSize = 2
        xlngRowspanAllSize = 4
    Else
        xlngRowspanSize = 1
        xlngRowspanAllSize = 2
    End If

%>
    <tr>
        <td class="cell_size cell_highlight_orange cell_left cell_border_top" colspan="5">
            業態・店舗と食材の終了に関する項目
        </td>
    </tr>
    <tr>
        <td class="cell_size cell_highlight_orange cell_center cell_border_top" style="width:20px" rowspan="<% cwStr(xlngRowspanSize) %>">
            業<br />
            態    
        </td>
        <td class="cell_header2 cell_border " style="width:170px">
            <table class="tbl_radius tbl_shadow">
                <tr>
                    <td class="cell_left" style="color:white;width:53%">【発注・仕入】</td>
                    <td class="cell_left" style="color:white;width:43%">取扱終了日</td>
                </tr>
            </table>
        </td>
        <td class="cell_field cell_border cell_center <% cwStr(xstrHighlight_Hacchu_Gyotai) %>" style="width:auto">
            <% cwStr(xstrEndDay_Hacchu_Gyotai) %>
        </td>
        <td class="cell_field cell_border cell_center" style="width:auto" rowspan="<% cwStr(xlngRowspanAllSize) %>">
            <a href="#" onclick="asOpenNewWindowTMFK00(<% cwStr(aplngRowIndex) %>)">
            食材使用可否・取扱終了設定
            </a>
        </td>
        <td class="cell_field cell_border cell_left" rowspan="<% cwStr(xlngRowspanAllSize) %>">
            <p>
                <% cwStr(xstrGyotaiTenpo_Memo_0) %>
                <br />
                <% cwStr(xstrGyotaiTenpo_Memo_1) %>
            </p>
        </td>
    </tr>

    <% If aplngZaikoExists = 1 Then %>
    <tr>
        <td class="cell_header2 cell_border" style="width:170px">
            <table class="tbl_radius tbl_shadow">
                <tr>
                    <td class="cell_left" style="color:white;width:53%">【在庫】</td>
                    <td class="cell_left" style="color:white;width:43%">取扱終了日</td>
                </tr>
            </table>
        </td>
        <td class="cell_field cell_border cell_center <% cwStr(xstrHighlight_Zaiko_Gyotai) %>" style="width:auto">
            <% cwStr(xstrEndDay_Zaiko_Gyotai) %>
        </td>
    </tr>
    <% End If %>
    <tr>
        <td class="cell_size cell_highlight_orange cell_center cell_border_top" style="width:20px" rowspan="<% cwStr(xlngRowspanSize) %>">
            店<br />
            舗
        </td>
        <td class="cell_header2 cell_border" style="width:170px">
            <table class="tbl_radius tbl_shadow">
                <tr>
                    <td class="cell_left" style="color:white;width:53%">【発注・仕入】</td>
                    <td class="cell_left" style="color:white;width:43%">取扱終了日</td>
                </tr>
            </table>
        </td>
        <td class="cell_field cell_border cell_center <% cwStr(xstrHighlight_Hacchu_Tenpo) %>" style="width:auto">
            <% cwStr(xstrEndDay_Hacchu_Tenpo) %>
        </td>
    </tr>
    <% If aplngZaikoExists = 1 Then %>
    <tr>
        <td class="cell_header2 cell_border" style="width:170px">
            <table class="tbl_radius tbl_shadow">
                <tr>
                    <td class="cell_left" style="color:white;width:53%">【在庫】</td>
                    <td class="cell_left" style="color:white;width:43%">取扱終了日</td>
                </tr>
            </table>
        </td>
        <td class="cell_field cell_border cell_center <% cwStr(xstrHighlight_Zaiko_Tenpo) %>" style="width:auto">
            <% cwStr(xstrEndDay_Zaiko_Tenpo) %>
        </td>
    </tr>
    <% End If %>
<%
End Sub
%>

<%
Sub asCreateHtml_ContentsSub_OrderBook()
'************************************************************************
'*  関数名      : asCreateHtml_ContentsSub_OrderBook()
'*  機能概要    : 検索処理結果HTMLを出力する（リスト（テーブル）部分OB）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    '●発注OB
    Dim xstrOB_Hacchu
    Dim xlngOB_HacchuValue_Gyotai
    Dim xlngOB_HacchuValue_Tenpo
    '●棚卸OB
    Dim xstrOB_Tanaoroshi
    Dim xlngOB_TanaoroshiValue_Gyotai
    Dim xlngOB_TanaoroshiValue_Tenpo

    If apblnKigyoShokuzaiMasterExist Then
        If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then
            xlngOB_HacchuValue_Gyotai       = cLng(apOrderBook_Tenpo.RecordTbl(P_CON_OB_IDX_HACCHU_GYOTAI, 0))
            xlngOB_HacchuValue_Tenpo        = cLng(apOrderBook_Tenpo.RecordTbl(P_CON_OB_IDX_HACCHU_TENPO, 0))
            xlngOB_TanaoroshiValue_Gyotai   = cLng(apOrderBook_Tenpo.RecordTbl(P_CON_OB_IDX_TANAOROSHI_GYOTAI, 0))
            xlngOB_TanaoroshiValue_Tenpo    = cLng(apOrderBook_Tenpo.RecordTbl(P_CON_OB_IDX_TANAOROSHI_TENPO, 0))
        Else
            xlngOB_HacchuValue_Gyotai       = cLng(apOrderBook_Gyotai.RecordTbl(P_CON_OB_IDX_HACCHU_GYOTAI, 0))
            xlngOB_HacchuValue_Tenpo        = cLng(apOrderBook_Gyotai.RecordTbl(P_CON_OB_IDX_HACCHU_TENPO, 0))
            xlngOB_TanaoroshiValue_Gyotai   = cLng(apOrderBook_Gyotai.RecordTbl(P_CON_OB_IDX_TANAOROSHI_GYOTAI, 0))
            xlngOB_TanaoroshiValue_Tenpo    = cLng(apOrderBook_Gyotai.RecordTbl(P_CON_OB_IDX_TANAOROSHI_TENPO, 0))
        End If
        If xlngOB_HacchuValue_Gyotai <> 0 Or xlngOB_HacchuValue_Tenpo <> 0 Then
            xstrOB_Hacchu = P_CON_OB_DETAIL_OK_MARK
        Else
            xstrOB_Hacchu = P_CON_OB_DETAIL_X_MARK
        End If
        If xlngOB_TanaoroshiValue_Gyotai <> 0 Or xlngOB_TanaoroshiValue_Tenpo <> 0 Then
            xstrOB_Tanaoroshi = P_CON_OB_DETAIL_OK_MARK
        Else
            xstrOB_Tanaoroshi = P_CON_OB_DETAIL_X_MARK
        End If
    Else
        xstrOB_Hacchu       = ""
        xstrOB_Tanaoroshi   = ""
    End If

    'Rowspan調整
    Dim xlngRowspan
    xlngRowspan = 2
    If aplngZaikoExists <> 1 Then
        xlngRowspan = 1
    End If


%>
    <tr>
        <td class="cell_size cell_highlight_orange cell_left cell_border_top" colspan="5">
            オーダーブック登録
        </td>
    </tr>
    <tr>
        <td class="cell_size cell_highlight_orange cell_center" style="width:20px" >

        </td>
        <td class="cell_header2 cell_border cell_left" style="width:170px">
            発注用オーダーブック
        </td>
        <td class="cell_field cell_border cell_center" style="width:auto">
            <% cwStr(xstrOB_Hacchu) %>
        </td>
        <td class="cell_field cell_border cell_center" style="width:auto" rowspan="<% cwStr(xlngRowspan) %>">
            <a href="#" onclick="asOpenNewWindowTMFA20(<% cwStr(aplngRowIndex) %>)">
            オーダーブックマスタ
            </a>
        </td>
        <td class="cell_field cell_border cell_left" rowspan="<% cwStr(xlngRowspan) %>">
            <p>
            
            </p>
        </td>
    </tr>
    
    <% If aplngZaikoExists = 1 Then %>
    <tr>
        <td class="cell_size cell_highlight_orange cell_center" style="width:20px" >

        </td>
        <td class="cell_header2 cell_border cell_left" style="width:170px">
            棚卸用オーダーブック
        </td>
        <td class="cell_field cell_border cell_center" style="width:auto">
            <% cwStr(xstrOB_Tanaoroshi) %>
        </td>
    </tr>
    <% End If %>
<%
End Sub
%>

<%
Sub asCreateHtml_ContentsSub_ShokuzaiDetail()
'************************************************************************
'*  関数名      : asCreateHtml_ContentsSub_ShokuzaiDetail()
'*  機能概要    : 検索処理結果HTMLを出力する（リスト（テーブル）部分食材詳細情報）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    '●食材仕入先設定
    Dim xstrShokuzaiSiiresakiSettei
    Dim xstrHighlightShokuzaiSiiresakiSettei
    Dim xlngShokuzaiID_Living
    '●食材新単価開始日
    Dim xstrShokuzaiNewTankaStartDay
    Dim xstrHighlightShokuzaiNewTankaStartDay
    '●発注単位名称
    Dim xstrTankaTaniName
    '●単価単位名称
    Dim xstrHacchuTaniName

    '●単価枝番
    Dim xlngTankaEda

    '●１価
    Dim xstrHonbuBaika_1
    Dim xstrTenpoBaika_1
    Dim xlngTenpoTankaTekiyo_1
    Dim xstrHacchuTani_1
    Dim xstrHacchuIrisu_1
    Dim xstrHacchuTaniAndIrisu_1

    '●２価
    Dim xlngShokuzaiID_2
    Dim xstrHonbuBaika_2
    Dim xstrTenpoBaika_2
    Dim xlngTenpoTankaTekiyo_2
    Dim xstrHacchuTani_2
    Dim xstrHacchuIrisu_2
    Dim xstrHacchuTaniAndIrisu_2

    '●３価
    Dim xlngShokuzaiID_3
    Dim xstrHonbuBaika_3
    Dim xstrTenpoBaika_3
    Dim xlngTenpoTankaTekiyo_3
    Dim xstrHacchuTani_3
    Dim xstrHacchuIrisu_3
    Dim xstrHacchuTaniAndIrisu_3

    '●半製品
    Dim xstrHanseihinStartDay
    Dim xstrHanseihinGenka
    Dim xstrHanseihinZaikoTani

    '●配送区分
    Dim xlngHaisoKubun
    Dim xlngHaisoBumonCd
    Dim xstrHaisoBumon
    Dim xstrNewFurikaeTankaStartDay
    Dim xstrFurikaeTankaSettei
    Dim xstrFurikaeTankaTekiyo
    Dim xstrFurikaeTani
    Dim xstrFurikaeIrisu
    Dim xstrFurikaeTaniAndIrisu
    Dim xstrHighlightNewFurikaeStartDay

    '●各種Rowspanサイズ
    Dim xlngRowspanShokuzaiDetailAll
    Dim xlngRowspanHaiso

    '●各種強調表示
    Dim xstrHighlight_1ka
    Dim xstrHighlight_2ka
    Dim xstrHighlight_3ka
    Dim xstrHighlight_Hanseihin

    '●先頭適用食材価、金額
    Dim xblnTankaAri
    Dim xstrTekiyouShokuzai
    Dim xstrTekiyouHonbuTanka
    Dim xstrTekiyouTenpoTanka
    Dim xlngTekiyouHansihinTanka
    Dim xlngTenpoTankaBase
    Dim xlngTenpoTankaUp
    Dim xlngTenpoTankaTekiyo
    Dim xlngTenpoTanka

    '全体での行数を足していくこと
    xlngRowspanShokuzaiDetailAll = 0

    If aplngShokuzaiID = 0 Then
        '半製品
        xstrTankaTaniName   = apKigyoShokuzaiMaster.RecordTbl(P_CON_KIGYO_SHOKUZAI_IDX_TANKATANI_NAME, 0)
        xstrHacchuTaniName  = apKigyoShokuzaiMaster.RecordTbl(P_CON_KIGYO_SHOKUZAI_IDX_HACCHUTANI_NAME, 0)

        xstrHanseihinStartDay   = afFormat_Date(apKigyoShokuzaiMaster.RecordTbl(P_CON_KIGYO_SHOKUZAI_IDX_START_DATE_NEW_HANSEIHIN, 0))
        xstrHanseihinGenka      = apKigyoShokuzaiMaster.RecordTbl(P_CON_KIGYO_SHOKUZAI_IDX_HANSEIHIN_GENKA, 0) & "円"
        xstrHanseihinZaikoTani  = apKigyoShokuzaiMaster.RecordTbl(P_CON_KIGYO_SHOKUZAI_IDX_TANKATANI_NAME, 0)

        '◆基本
        xlngRowspanShokuzaiDetailAll    = xlngRowspanShokuzaiDetailAll + 3

        '◆配送部門
        xlngHaisoKubun                  = cLng(apKigyoShokuzaiMaster.RecordTbl(P_CON_KIGYO_SHOKUZAI_IDX_HAISO_KUBUN, 0))
        xlngHaisoBumonCd                = cLng(apKigyoShokuzaiMaster.RecordTbl(P_CON_KIGYO_SHOKUZAI_IDX_TENPO_CD, 0))
        If xlngHaisoKubun = 0 And xlngHaisoBumonCd = 0 Then
            '配送部門無し
            xlngRowspanHaiso = 1
            xlngRowspanShokuzaiDetailAll    = xlngRowspanShokuzaiDetailAll + 1
            xstrHaisoBumon   = "設定無し"
        Else
            If  aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
                xlngRowspanHaiso = 1
                xlngRowspanShokuzaiDetailAll    = xlngRowspanShokuzaiDetailAll + 1
               If xlngHaisoKubun = 1 Then
                    '配送区分１の場合は店舗設定
                    xstrHaisoBumon = "店舗設定"
                Else
                    xstrHaisoBumon   = "設定無し"
                End If
            Else
                xlngRowspanHaiso = 4
                xlngRowspanShokuzaiDetailAll    = xlngRowspanShokuzaiDetailAll + 4
                xstrHaisoBumon                  = apKigyoShokuzaiMaster.RecordTbl(P_CON_KIGYO_SHOKUZAI_IDX_TENPO_NAME, 0)
                xstrNewFurikaeTankaStartDay     = afFormat_Date(apKigyoShokuzaiMaster.RecordTbl(P_CON_KIGYO_SHOKUZAI_IDX_START_DATE_NEW_FURIKAETANKA, 0))
                xstrFurikaeTankaSettei          = apKigyoShokuzaiMaster.RecordTbl(P_CON_KIGYO_SHOKUZAI_IDX_FURIKAETANKA, 0)
                xstrFurikaeTankaTekiyo          = cLng(apKigyoShokuzaiMaster.RecordTbl(P_CON_KIGYO_SHOKUZAI_IDX_FURIKAETANKA_TEKIYO_KUBUN, 0))
                xstrFurikaeTankaSettei          = xstrFurikaeTankaSettei & aparrTenpoBaikaSuffix(xstrFurikaeTankaTekiyo)
                xstrFurikaeTani                 = apKigyoShokuzaiMaster.RecordTbl(P_CON_KIGYO_SHOKUZAI_IDX_HACCHUTANI_NAME, 0)
                xstrFurikaeIrisu                = apKigyoShokuzaiMaster.RecordTbl(P_CON_KIGYO_SHOKUZAI_IDX_HONBU_IRISU, 0)
                xstrFurikaeTaniAndIrisu         = ""
                If xstrFurikaeTani <> "" And xstrFurikaeIrisu <> "" Then
                    xstrFurikaeTaniAndIrisu = xstrFurikaeTani & "／" & xstrFurikaeIrisu & "（" & xstrFurikaeTani & "）"
                End If
            End If
        End If

        '金額計算
        xlngTekiyouHansihinTanka = cLng(apKigyoShokuzaiMaster.RecordTbl(P_CON_KIGYO_SHOKUZAI_IDX_HANSEIHIN_GENKA, 0))
        If xlngHaisoBumonCd = 0 Then

        Else
            Select Case cLng(apKigyoShokuzaiMaster.RecordTbl(P_CON_KIGYO_SHOKUZAI_IDX_FURIKAETANKA_TEKIYO_KUBUN, 0))
                Case 0  '％ＵＰ
                    xlngTekiyouHansihinTanka = xlngTekiyouHansihinTanka * (100 + cLng(apKigyoShokuzaiMaster.RecordTbl(P_CON_KIGYO_SHOKUZAI_IDX_FURIKAETANKA, 0))) / 100
                Case 1  '円ＵＰ
                    xlngTekiyouHansihinTanka = xlngTekiyouHansihinTanka + cLng(apKigyoShokuzaiMaster.RecordTbl(P_CON_KIGYO_SHOKUZAI_IDX_FURIKAETANKA, 0))
                Case 2  '円（固定）
                    xlngTekiyouHansihinTanka = cLng(apKigyoShokuzaiMaster.RecordTbl(P_CON_KIGYO_SHOKUZAI_IDX_FURIKAETANKA, 0))
            End Select            
        End If

        xstrHighlight_Hanseihin = ""
        If apdateKijunDate >= xstrHanseihinStartDay And xstrHanseihinStartDay <> "" Then
            xstrHighlight_Hanseihin = " cell_highlight_yellow "
        End If
        

    Else
        '半製品でない
        xstrTankaTaniName   = apGyoshaShokuzaiMaster.RecordTbl(P_CON_KIGYO_SHOKUZAI_IDX_TANKATANI_NAME, 0)
        xstrHacchuTaniName  = apGyoshaShokuzaiMaster.RecordTbl(P_CON_KIGYO_SHOKUZAI_IDX_TENPO_NAME, 0)

        xstrShokuzaiSiiresakiSettei = ""
        xstrShokuzaiNewTankaStartDay = ""
        xstrHighlightShokuzaiSiiresakiSettei = ""
        xstrHighlightShokuzaiNewTankaStartDay = ""
        If apGyoshaShokuzaiCount.firstdata > 1 Then
            xstrShokuzaiSiiresakiSettei = P_CON_SHOKUZAI_DETAIL_SIIRESAKI_ARI
        End If
        
        xlngRowspanShokuzaiDetailAll    = xlngRowspanShokuzaiDetailAll + 2

        xlngShokuzaiID_Living = aplngShokuzaiID
        If apGyoshaShokuzaiCount.firstdata > 1 Then
            Select Case aplngKensakuKijunKubun
            Case P_CON_DISPLAY_GYOTAI_BASE 
                '【業態基準】
                xlngShokuzaiID_Living = cLng(apShokuzaiShiiresakiConfig_Gyotai.RecordTbl(P_CON_SHOKUZAI_SIIRE_IDX_SHOKUZAI_ID, 0))
            Case Else
                '【食材、店舗基準】
                xlngShokuzaiID_Living = cLng(apShokuzaiShiiresakiConfig_Tenpo.RecordTbl(P_CON_SHOKUZAI_SIIRE_IDX_SHOKUZAI_ID, 0))
            End Select
        End If
        If xlngShokuzaiID_Living <> aplngShokuzaiID Then
            xstrHighlightShokuzaiSiiresakiSettei = " cell_highlight_red "
            If apstrWkComType = CON_HONBU Then
                xstrShokuzaiSiiresakiSettei = P_CON_SHOKUZAI_DETAIL_SIIRESAKI_OTHER
            Else
                xstrShokuzaiSiiresakiSettei = P_CON_SHOKUZAI_DETAIL_SIIRESAKI_NOTHING
            End If
        End If
        xstrShokuzaiNewTankaStartDay = afFormat_Date(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_TANKASTARTDAY, 0))
        
        '◆食材１価
        xlngRowspanShokuzaiDetailAll    = xlngRowspanShokuzaiDetailAll + 3
        xstrHonbuBaika_1         = apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_HONBUBAIKA, 0) & "円"
        xstrTenpoBaika_1         = apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_TENPOBAIKA, 0)
        xlngTenpoTankaTekiyo_1   = cLng(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_TENPOTANKATEKIYOKUBUN, 0))
        xstrTenpoBaika_1         = xstrTenpoBaika_1 & aparrTenpoBaikaSuffix(xlngTenpoTankaTekiyo_1)
        xstrHacchuTani_1         = apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_HACCHUTANI_NAME, 0)
        xstrHacchuIrisu_1        = apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_HACCHUIRISU, 0)
        xstrHacchuTaniAndIrisu_1 = ""
        If xstrHacchuTani_1 <> "" And xstrHacchuIrisu_1 <> "" Then
            xstrHacchuTaniAndIrisu_1 = xstrHacchuTani_1 & "／" & xstrHacchuIrisu_1 & "（" & xstrHacchuTani_1 & "）"
        End If

        '◆食材２価
        xlngShokuzaiID_2         = cLng(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_SHOKUZAI_ID_2, 0))
        If xlngShokuzaiID_2 <> 0 Then
            xlngRowspanShokuzaiDetailAll    = xlngRowspanShokuzaiDetailAll + 3
            xstrHonbuBaika_2         = apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_HONBUBAIKA_2, 0) & "円"
            xstrTenpoBaika_2         = apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_TENPOBAIKA_2, 0)
            xlngTenpoTankaTekiyo_2   = cLng(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_TENPOTANKATEKIYOKUBUN_2, 0))
            xstrTenpoBaika_2         = xstrTenpoBaika_2 & aparrTenpoBaikaSuffix(xlngTenpoTankaTekiyo_2)
            xstrHacchuTani_2         = apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_HACCHUTANI_NAME_2, 0)
            xstrHacchuIrisu_2        = apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_HACCHUIRISU_2, 0)
            xstrHacchuTaniAndIrisu_2 = ""
            If xstrHacchuTani_2 <> "" And xstrHacchuIrisu_2 <> "" Then
                xstrHacchuTaniAndIrisu_2 = xstrHacchuTani_2 & "／" & xstrHacchuIrisu_2 & "（" & xstrHacchuTani_2 & "）"
            End If
        End If

        '◆食材３価
        xlngShokuzaiID_3         = cLng(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_SHOKUZAI_ID_3, 0))
        If xlngShokuzaiID_3 <> 0 Then
            xlngRowspanShokuzaiDetailAll    = xlngRowspanShokuzaiDetailAll + 3
            xstrHonbuBaika_3         = apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_HONBUBAIKA_3, 0) & "円"
            xstrTenpoBaika_3         = apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_TENPOBAIKA_3, 0)
            xlngTenpoTankaTekiyo_3   = cLng(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_TENPOTANKATEKIYOKUBUN_3, 0))
            xstrTenpoBaika_3         = xstrTenpoBaika_3 & aparrTenpoBaikaSuffix(xlngTenpoTankaTekiyo_3)
            xstrHacchuTani_3         = apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_HACCHUTANI_NAME_3, 0)
            xstrHacchuIrisu_3        = apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_HACCHUIRISU_3, 0)
            xstrHacchuTaniAndIrisu_3 = ""
            If xstrHacchuTani_3 <> "" And xstrHacchuIrisu_3 <> "" Then
                xstrHacchuTaniAndIrisu_3 = xstrHacchuTani_3 & "／" & xstrHacchuIrisu_3 & "（" & xstrHacchuTani_3 & "）"
            End If
        End If

        '◆配送部門
        xlngHaisoKubun                  = cLng(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_HAISOKUBUN, 0))
        xlngHaisoBumonCd                = cLng(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_HAISOBUMONCD, 0))

        If xlngHaisoBumonCd = 0 Then
            '配送部門無し
            xlngRowspanHaiso = 1
            xlngRowspanShokuzaiDetailAll    = xlngRowspanShokuzaiDetailAll + 1
            If xlngHaisoKubun <> 0 And aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
                xstrHaisoBumon   = P_CON_TENPO_TANKA_SETTEI_ICHIBU
            Else
                xstrHaisoBumon   = P_CON_TENPO_TANKA_SETTEI_OFF
            End If
        Else
            If aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE And xlngHaisoKubun = 1 Then
                '業態で配送区分が１の場合は「一部店舗設定」
                xlngRowspanHaiso = 1
                xlngRowspanShokuzaiDetailAll    = xlngRowspanShokuzaiDetailAll + 1
                xstrHaisoBumon   = P_CON_TENPO_TANKA_SETTEI_ICHIBU
            Else
                If apstrWkComType = CON_HONBU Then
                    xlngRowspanHaiso = 4
                    xlngRowspanShokuzaiDetailAll    = xlngRowspanShokuzaiDetailAll + 4
                    xstrHaisoBumon                  = apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_HAISOBUMONNAME, 0)
                    xstrNewFurikaeTankaStartDay     = afFormat_Date(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_FURIKAETANKASTARTDAY, 0))
                    xstrFurikaeTankaSettei          = apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_FURIKAETANKA, 0)
                    xstrFurikaeTankaTekiyo          = cLng(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_FURIKAETANKATEKIYOKUBUN, 0))
                    xstrFurikaeTankaSettei          = xstrFurikaeTankaSettei & aparrTenpoBaikaSuffix(xstrFurikaeTankaTekiyo)
                    xstrFurikaeTani                 = apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_HONBUHACCHUTANI_NAME, 0)
                    xstrFurikaeIrisu                = apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_HONBUIRISU, 0)
                    xstrFurikaeTaniAndIrisu         = ""
                    If xstrFurikaeTani <> "" And xstrFurikaeIrisu <> "" Then
                        xstrFurikaeTaniAndIrisu = xstrFurikaeTani & "／" & xstrFurikaeIrisu & "（" & xstrFurikaeTani & "）"
                    End If
                Else
                    xlngRowspanHaiso = 1
                    xlngRowspanShokuzaiDetailAll    = xlngRowspanShokuzaiDetailAll + 1
                    xstrHaisoBumon                  = apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_HAISOBUMONNAME, 0)
                End If
            End If
        End If

        '◆強調表示

        '新単価開始日
        If apdateKijunDate >= xstrShokuzaiNewTankaStartDay And xstrShokuzaiNewTankaStartDay <> "" Then
            If xlngShokuzaiID_Living = aplngShokuzaiID Then
                xstrHighlightShokuzaiNewTankaStartDay = " cell_highlight_yellow "
            End If
        End If
        '食材３種
        If apGyoshaShokuzaiCount.firstdata > 1 Then
            If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then
                xlngTankaEda = cLng(apShokuzaiShiiresakiConfig_Tenpo.RecordTbl(P_CON_SHOKUZAI_SIIRE_IDX_SHOKUZAI_ID_EDA, 0))
            Else
                xlngTankaEda = cLng(apShokuzaiShiiresakiConfig_Gyotai.RecordTbl(P_CON_SHOKUZAI_SIIRE_IDX_SHOKUZAI_ID_EDA, 0))
            End If
        End If
        '新振替単価開始日
        xstrHighlightNewFurikaeStartDay = ""
        If apdateKijunDate >= xstrNewFurikaeTankaStartDay And xstrNewFurikaeTankaStartDay <> "" Then
            If xlngShokuzaiID_Living = aplngShokuzaiID Then
                xstrHighlightNewFurikaeStartDay = " cell_highlight_yellow "
            End If
        End If
        
        If xlngTankaEda = 2 Then
            If xlngShokuzaiID_Living = aplngShokuzaiID Then
                '強調表示は「使っている食材」のみ
                xstrHighlight_1ka = " cell_field_gray "
                xstrHighlight_2ka = " cell_highlight_yellow "
                xstrHighlight_3ka = " cell_field_gray "
            End If
            xstrTekiyouShokuzai = "２価"
            xstrTekiyouHonbuTanka = xstrHonbuBaika_2
            xstrTekiyouTenpoTanka = apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_TENPOBAIKA_2, 0) & "円"

            xlngTenpoTankaBase    = cLng(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_HONBUBAIKA_2, 0))
            xlngTenpoTankaUp      = cLng(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_TENPOBAIKA_2, 0))
            xlngTenpoTankaTekiyo  = cLng(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_TENPOTANKATEKIYOKUBUN_2, 0))
        ElseIf xlngTankaEda = 3 Then
            If xlngShokuzaiID_Living = aplngShokuzaiID Then
                '強調表示は「使っている食材」のみ
                xstrHighlight_1ka = " cell_field_gray "
                xstrHighlight_2ka = " cell_field_gray "
                xstrHighlight_3ka = " cell_highlight_yellow "
            End If
            xstrTekiyouShokuzai = "３価"
            xstrTekiyouHonbuTanka = xstrHonbuBaika_3
            xstrTekiyouTenpoTanka = apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_TENPOBAIKA_3, 0) & "円"

            xlngTenpoTankaBase    = cLng(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_HONBUBAIKA_3, 0))
            xlngTenpoTankaUp      = cLng(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_TENPOBAIKA_3, 0))
            xlngTenpoTankaTekiyo  = cLng(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_TENPOTANKATEKIYOKUBUN_3, 0))
        Else
            If xlngShokuzaiID_Living = aplngShokuzaiID Then
                '強調表示は「使っている食材」のみ
                xstrHighlight_1ka = " cell_highlight_yellow "
                xstrHighlight_2ka = " cell_field_gray "
                xstrHighlight_3ka = " cell_field_gray "
            End If
            xstrTekiyouShokuzai = "食材"
            xstrTekiyouHonbuTanka = xstrHonbuBaika_1
            xstrTekiyouTenpoTanka = apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_TENPOBAIKA, 0) & "円"

            xlngTenpoTankaBase    = cLng(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_HONBUBAIKA, 0))
            xlngTenpoTankaUp      = cLng(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_TENPOBAIKA, 0))
            xlngTenpoTankaTekiyo  = cLng(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_TENPOTANKATEKIYOKUBUN, 0))
        End If

        '単価計算
        xblnTankaAri = False
        If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then
            If apUsingTanka_Tenpo.RecordCnt = 0 Then
                xstrTekiyouHonbuTanka = 0
                xstrTekiyouTenpoTanka = 0
            Else
                xblnTankaAri = True
                xstrTekiyouHonbuTanka = cLng(apUsingTanka_Tenpo.RecordTbl(P_CON_TANKA_IDX_HONBU_BAIKA, 0))
                xstrTekiyouTenpoTanka = cLng(apUsingTanka_Tenpo.RecordTbl(P_CON_TANKA_IDX_TENPO_BAIKA, 0))
            End If
        Else
            If apUsingTanka_Gyotai.RecordCnt = 0 Then
                xstrTekiyouHonbuTanka = 0
                xstrTekiyouTenpoTanka = 0
            Else
                xblnTankaAri = True
                xstrTekiyouHonbuTanka = cLng(apUsingTanka_Gyotai.RecordTbl(P_CON_TANKA_IDX_HONBU_BAIKA, 0))
                xstrTekiyouTenpoTanka = cLng(apUsingTanka_Gyotai.RecordTbl(P_CON_TANKA_IDX_TENPO_BAIKA, 0))
                xstrTekiyouTenpoTanka = afGet_TankaByTekiyoKubun(xstrTekiyouHonbuTanka, xstrTekiyouTenpoTanka, cLng(apUsingTanka_Gyotai.RecordTbl(P_CON_TANKA_IDX_TENPOTANKA_TEKIYO_KUBUN, 0)))
            End If
        End If

        '振替の考慮
        If xlngHaisoBumonCd <> 0 Then
            xstrTekiyouTenpoTanka = afGet_TankaByTekiyoKubun(xstrTekiyouTenpoTanka, cLng(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_FURIKAETANKA, 0)), cLng(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_FURIKAETANKATEKIYOKUBUN, 0)))
        End If
    End If
    

%>
    <% If aplngShokuzaiID <> 0 Then %>
        <% '半製品でない場合' %>
        <tr>
            <td class="cell_size cell_highlight_orange cell_left cell_border_top" colspan="2">
                食材情報
            </td>
            <td class="cell_size cell_highlight_orange cell_left cell_border_top" colspan="3">
                <% If xblnTankaAri Then %>
                現在設定している本部売価・店舗売価：【<% cwStr(xstrTekiyouShokuzai) %>】&nbsp;&nbsp;&nbsp;本部　<% cwStr(xstrTekiyouHonbuTanka & "円") %>&nbsp;&nbsp;&nbsp;店舗　<% cwStr(xstrTekiyouTenpoTanka & "円") %>
                <% End If %>
                <% If xblnTankaAri AND apblnIsPerTenpoTanka Then %>
                    　※店舗毎単価
                <% End If %>
            </td>
        </tr>
        <% If xstrShokuzaiSiiresakiSettei <> "" Then %>
        <tr>
            <td class="cell_size cell_highlight_orange cell_center cell_border_top" style="width:20px" rowspan="2">
                基<br />
                本
            </td>
            <td class="cell_header2 cell_border cell_left" style="width:170px">
                食材仕入先設定
            </td>
            <td class="cell_field cell_border cell_center <% cwStr(xstrHighlightShokuzaiSiiresakiSettei) %>" style="width:auto">
                <% cwStr(xstrShokuzaiSiiresakiSettei) %>
            </td>
            <td class="cell_field cell_border cell_center" style="width:auto" rowspan="<% cwStr(xlngRowspanShokuzaiDetailAll) %>">
                <% If apstrWkComType = CON_HONBU Then %>
                    <% If aplngApprovalStatus = P_CON_APPROVAL_STATUS_APPROVE Then %>
                        <a href="#" onclick="asOpenNewWindowTMF430(<% cwStr(aplngRowIndex) %>)">
                        企業食材マスタ
                        </a>
                    <% End If %>
                <% Else %>
                    <a href="#" onclick="asOpenNewWindowTMF210(<% cwStr(aplngRowIndex) %>)">
                    業者食材マスタ
                    </a>
                <% End If %>
            </td>
            <td class="cell_field cell_border cell_left" >
                <p>
                    <% cwStr(P_CON_HONBU_SHOKUZAI_SHOKUZAI_DETAIL_0) %>
                </p>
            </td>
        </tr>
        <% End If %>
        <tr>
            <% If xstrShokuzaiSiiresakiSettei = "" Then %>
            <td class="cell_size cell_highlight_orange cell_center cell_border_top" style="width:20px" rowspan="1">
                基<br />
                本
            </td>
            <% End If %>
            <td class="cell_header2 cell_border cell_left" style="width:170px">
                新単価開始日
            </td>
            <td class="cell_field cell_border cell_center <% cwStr(xstrHighlightShokuzaiNewTankaStartDay) %>" style="width:auto">
                <% cwStr(xstrShokuzaiNewTankaStartDay) %>
            </td>
            <% If xstrShokuzaiSiiresakiSettei = "" Then %>
            <td class="cell_field cell_border cell_center" style="width:auto" rowspan="<% cwStr(xlngRowspanShokuzaiDetailAll - 1) %>">
                <% If apstrWkComType = CON_HONBU Then %>
                    <% If aplngApprovalStatus = P_CON_APPROVAL_STATUS_APPROVE Then %>
                        <a href="#" onclick="asOpenNewWindowTMF430(<% cwStr(aplngRowIndex) %>)">
                        企業食材マスタ
                        </a>
                    <% End If %>
                <% Else %>
                    <a href="#" onclick="asOpenNewWindowTMF210(<% cwStr(aplngRowIndex) %>)">
                    業者食材マスタ
                    </a>
                <% End If %>
            </td>
            <% End If %>
            <td class="cell_field cell_border cell_left" >
                <p>
            
                </p>
            </td>
        </tr>
        <tr>
            <td class="cell_size cell_highlight_orange cell_center cell_border_top" style="width:20px" rowspan="3">
                食<br />
                材
            </td>
            <td class="cell_header2 cell_border cell_left" style="width:170px">
                本部売価
            </td>
            <td class="cell_field cell_border cell_center <% cwStr(xstrHighlight_1ka) %>" style="width:auto">
                <% cwStr(xstrHonbuBaika_1) %>
            </td>
            <td class="cell_field cell_border cell_left" rowspan="3">
                <p>
                </p>
            </td>
        </tr>
        <tr>
            <td class="cell_header2 cell_border cell_left" style="width:170px">
                店舗売価
            </td>
            <td class="cell_field cell_border cell_center <% cwStr(xstrHighlight_1ka) %>" style="width:auto">
                <% cwStr(xstrTenpoBaika_1) %>
            </td>
        </tr>
        <tr>
            <td class="cell_header2 cell_border cell_left" style="width:170px">
                発注単位／入数（単価単位）
            </td>
            <td class="cell_field cell_border cell_center <% cwStr(xstrHighlight_1ka) %>" style="width:auto">
                <% cwStr(xstrHacchuTaniAndIrisu_1) %>
            </td>
        </tr>
        <% If xlngShokuzaiID_2 <> 0 Then %>
        <tr>
            <td class="cell_size cell_highlight_orange cell_center cell_border_top" style="width:20px" rowspan="3">
                食<br />
                材<br />
                ２
            </td>
            <td class="cell_header2 cell_border cell_left" style="width:170px">
                本部売価
            </td>
            <td class="cell_field cell_border cell_center <% cwStr(xstrHighlight_2ka) %>" style="width:auto">
                <% cwStr(xstrHonbuBaika_2) %>
            </td>
            <td class="cell_field cell_border cell_left" rowspan="3">
                <p>
            
                </p>
            </td>
        </tr>
        <tr>
            <td class="cell_header2 cell_border cell_left" style="width:170px">
                店舗売価
            </td>
            <td class="cell_field cell_border cell_center <% cwStr(xstrHighlight_2ka) %>" style="width:auto">
                <% cwStr(xstrTenpoBaika_2) %>
            </td>
        </tr>
        <tr>
            <td class="cell_header2 cell_border cell_left" style="width:170px">
                発注単位／入数（単価単位）
            </td>
            <td class="cell_field cell_border cell_center <% cwStr(xstrHighlight_2ka) %>" style="width:auto">
                <% cwStr(xstrHacchuTaniAndIrisu_2) %>
            </td>
        </tr>
        <% End If %>
        <% If xlngShokuzaiID_3 <> 0 Then %>
        <tr>
            <td class="cell_size cell_highlight_orange cell_center cell_border_top" style="width:20px" rowspan="3">
                食<br />
                材<br />
                ３
            </td>
            <td class="cell_header2 cell_border cell_left" style="width:170px">
                本部売価
            </td>
            <td class="cell_field cell_border cell_center <% cwStr(xstrHighlight_3ka) %>" style="width:auto">
                <% cwStr(xstrHonbuBaika_3) %>
            </td>
            <td class="cell_field cell_border cell_left" rowspan="3">
                <p>
                </p>
            </td>
        </tr>
        <tr>
            <td class="cell_header2 cell_border cell_left" style="width:170px">
                店舗売価
            </td>
            <td class="cell_field cell_border cell_center <% cwStr(xstrHighlight_3ka) %>" style="width:auto">
                <% cwStr(xstrTenpoBaika_3) %>
            </td>
        </tr>
        <tr>
            <td class="cell_header2 cell_border cell_left" style="width:170px">
                発注単位／入数（単価単位）
            </td>
            <td class="cell_field cell_border cell_center <% cwStr(xstrHighlight_3ka) %>" style="width:auto">
                <% cwStr(xstrHacchuTaniAndIrisu_3) %>
            </td>
        </tr>
        <% End If %>

    <% Else %>
        <% '半製品の場合' %>
        <tr>
            <td class="cell_size cell_highlight_orange cell_left cell_border_top" colspan="2">
                食材情報
            </td>
            <td class="cell_size cell_highlight_orange cell_left cell_border_top" colspan="3">
                現在設定している単価：<% cwStr(xlngTekiyouHansihinTanka) %>円
            </td>
        </tr>

        <tr>
            <td class="cell_size cell_highlight_orange cell_center cell_border_top" style="width:20px" rowspan="3">
                基<br />
                本
            </td>
            <td class="cell_header2 cell_border cell_left" style="width:170px">
                新半製品開始日
            </td>
            <td class="cell_field cell_border cell_center <% cwStr(xstrHighlight_Hanseihin) %>" style="width:auto">
                <% cwStr(xstrHanseihinStartDay) %>
            </td>
            <td class="cell_field cell_border cell_center" rowspan="<% cwStr(xlngRowspanShokuzaiDetailAll) %>">
                <a href="#" onclick="asOpenNewWindowTMF430(<% cwStr(aplngRowIndex) %>)">
                企業食材マスタ
                </a>
            </td>
            <td class="cell_field cell_border cell_left " rowspan="3">
                <p>
                </p>
            </td>
        </tr>
        <tr>
            <td class="cell_header2 cell_border cell_left" style="width:170px">
                半製品原価
            </td>
            <td class="cell_field cell_border cell_center " style="width:auto">
                <% cwStr(xstrHanseihinGenka) %>
            </td>
        </tr>
        <tr>
            <td class="cell_header2 cell_border cell_left" style="width:170px">
                在庫単位
            </td>
            <td class="cell_field cell_border cell_center " style="width:auto">
                <% cwStr(xstrHanseihinZaikoTani) %>
            </td>

        </tr>
    <% End If %>

    <tr>
        <td class="cell_size cell_highlight_orange cell_center cell_border_top" style="width:20px;margin-top:2px;margin-bottom:2px" rowspan="<% cwStr(xlngRowspanHaiso) %>">
            配<br />
            送
        </td>
        <td class="cell_header2 cell_border cell_left" style="width:170px">
            配送部門
        </td>
        <td class="cell_field cell_border cell_center" style="width:auto">
            <% cwStr(xstrHaisoBumon) %>
        </td>
        <td class="cell_field cell_border cell_left" rowspan="<% cwStr(xlngRowspanHaiso) %>">
            <p>
            </p>
        </td>
    </tr>
    <% If xlngRowspanHaiso = 4 Then %>
    <tr>
        <td class="cell_header2 cell_border cell_left" style="width:170px">
            新振替単価開始日
        </td>
        <td class="cell_field cell_border cell_center <% cwStr(xstrHighlightNewFurikaeStartDay) %>" style="width:auto">
            <% cwStr(xstrNewFurikaeTankaStartDay) %>
        </td>
    </tr>
    <tr>
        <td class="cell_header2 cell_border cell_left" style="width:170px">
            振替単価設定
        </td>
        <td class="cell_field cell_border cell_center" style="width:auto">
            <% cwStr(xstrFurikaeTankaSettei) %>
        </td>
    </tr>
    <tr>
        <td class="cell_header2 cell_border cell_left" style="width:170px">
            発注単位/入数（単価単位）
        </td>
        <td class="cell_field cell_border cell_center" style="width:auto">
            <% cwStr(xstrFurikaeTaniAndIrisu) %>
        </td>
    </tr>

    <% End If %>

<%
End Sub
%>

<%
Sub asCreateHtml_ContentsSub_TenpoTanka()
'************************************************************************
'*  関数名      : asCreateHtml_ContentsSub_TenpoTanka()
'*  機能概要    : 検索処理結果HTMLを出力する（リスト（テーブル）部分店舗単価）
'*  引数        : 無し
'*  備考        : 半製品ではこのメソッドは使わない前提
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    '●店舗単価使用設定
    Dim xstrTenpoTankaUseOnOff
    Dim xlngTenpoTankaUseOnOff_Value

    If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then
        xlngTenpoTankaUseOnOff_Value = cLng(apTenpoTankaUse_Tenpo.RecordTbl(P_CON_TENPO_TANAKA_TENPO_IDX_FC_KUBUN, 0))
        If xlngTenpoTankaUseOnOff_Value = P_CON_TENPO_TANKA_VALUE_ON Then
            '店舗の場合は「使用する」
            xstrTenpoTankaUseOnOff = P_CON_TENPO_TANKA_STRING_ON
        Else
            xstrTenpoTankaUseOnOff = P_CON_TENPO_TANKA_STRING_OFF
        End If
    Else
        xlngTenpoTankaUseOnOff_Value = cLng(apTenpoTankaUse_Gyotai.RecordTbl(P_CON_TENPO_TANAKA_GYOTAI_IDX_EXIST_FLAG, 0))
        If xlngTenpoTankaUseOnOff_Value = P_CON_TENPO_TANKA_VALUE_ON Then
            '業態の場合は「一部設定有」
            xstrTenpoTankaUseOnOff = P_CON_TENPO_TANKA_STRING_ICHIBU
        Else
            xstrTenpoTankaUseOnOff = P_CON_TENPO_TANKA_STRING_OFF
        End If

    End If

    '●店舗仕入単価設定区分
    Dim xstrTenpoSiireKubun
    Dim xDblTenpoSiireKubun_Value
    xDblTenpoSiireKubun_Value = cDbl(apGyoshaShokuzaiMaster.RecordTbl(P_CON_GYOSHA_SHOKUZAI_IDX_TENPOSIIRE_TANKASET_KUBUN, 0))
    If xDblTenpoSiireKubun_Value = P_CON_TENPO_SIIRE_TANKA_VALUE_KIGYO_ON_GYOSHA_NONE Or xDblTenpoSiireKubun_Value = P_CON_TENPO_SIIRE_TANKA_VALUE_KIGYO_ON_GYOSHA_VIEW Then
        xstrTenpoSiireKubun = P_CON_TENPO_TANKA_SETTEI_ON
    Else
        xstrTenpoSiireKubun = P_CON_TENPO_TANKA_SETTEI_OFF
    End If

    '●店舗価格設定
    Dim xstrTenpoKakakuSettei
    Dim xstrSetteiTaisyo
    Dim xstrStartDay
    Dim xstrEndDay
    Dim xDblUpRitsu
    Dim xlngUpGaku
    Dim xstrSetteiNaiyo
    Dim xstrSetteiNaiyoDay

    If apblnKigyoShokuzaiMasterExist Then
        If aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
            If apTenpoShiireTanka_Gyotai.RecordCnt > 0 Then
                xstrTenpoKakakuSettei = P_CON_TENPO_TANKA_SETTEI_ICHIBU
            End If
        Else
            If apTenpoShiireTanka_Tenpo.RecordTbl(P_CON_TENPOTANKA_IDX_SETTEI_KUBUN, 0) = "" Then
                xstrTenpoKakakuSettei = P_CON_TENPO_TANKA_SETTEI_OFF
            Else
                xstrTenpoKakakuSettei = P_CON_TENPO_TANKA_SETTEI_ON
                xstrSetteiTaisyo = apTenpoShiireTanka_Tenpo.RecordTbl(P_CON_TENPOTANKA_IDX_SETTEI_KUBUN, 0)
                If xstrSetteiTaisyo <> "" Then
                    xstrStartDay     = afFormat_Date(apTenpoShiireTanka_Tenpo.RecordTbl(P_CON_TENPOTANKA_IDX_START_DAY, 0))
                    xstrEndDay       = afFormat_Date(apTenpoShiireTanka_Tenpo.RecordTbl(P_CON_TENPOTANKA_IDX_END_DAY, 0))
                    xDblUpRitsu      = cDbl(apTenpoShiireTanka_Tenpo.RecordTbl(P_CON_TENPOTANKA_IDX_UP_RITSU, 0))
                    xlngUpGaku       = cLng(apTenpoShiireTanka_Tenpo.RecordTbl(P_CON_TENPOTANKA_IDX_UP_GAKU, 0))
                End If
        
                Select Case True
                Case xDblUpRitsu = 0
                    xstrSetteiNaiyo = cStr(xlngUpGaku) & aparrTenpoBaikaSuffix(2)   '円（固定）
                Case xDblUpRitsu = 1
                    xstrSetteiNaiyo = cStr(xlngUpGaku) & aparrTenpoBaikaSuffix(1)   '円ＵＰ
                Case xDblUpRitsu > 1
                    xstrSetteiNaiyo = cStr((xDblUpRitsu - 1) * 100) & aparrTenpoBaikaSuffix(0)   '％ＵＰ   TODO:１００倍が必要か要確認
                End Select
                xstrSetteiNaiyoDay = ""
                If xstrStartDay <> "" Then
                    xstrSetteiNaiyoDay = xstrStartDay & "～"
                End If
                If xstrEndDay <> "" Then
                    If xstrSetteiNaiyoDay = "" Then
                       xstrSetteiNaiyoDay = xstrSetteiNaiyoDay & "～"
                    End If
                    xstrSetteiNaiyoDay = xstrSetteiNaiyoDay & xstrEndDay
                End If
            End If
        End If
    End If

    '●店舗価格端数設定
    Dim xstrHasuSetteiKubun
    Dim xstrHasuKetasu
    Dim xstrHasuShoriKubun
    Dim xlngHasuKetasu_Value
    Dim xlngHasuShoriKubun_Value

    xstrHasuSetteiKubun = ""
    xstrHasuKetasu      = ""
    xstrHasuShoriKubun  = ""
    If apblnKigyoShokuzaiMasterExist Then
        If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then

            If cLng(apTenpoShiireTankaHasu_Tenpo.RecordTbl(P_CON_HASU_IDX_TAISHO_KIGYOCD, 0)) = 0 Then
                '対象企業に端数設定がされていない場合、処理なし
            Else
                'データ有りの場合
                If cLng(apTenpoTankaUse_Tenpo.RecordTbl(P_CON_TENPO_TANAKA_TENPO_IDX_FC_KUBUN_TRUTH, 0)) = 1 Then
                    '店舗がFC店舗の場合
                    xstrHasuSetteiKubun = apTenpoShiireTankaHasu_Tenpo.RecordTbl(P_CON_HASU_IDX_SETTEI_KUBUN, 0) & "有"
                Else
                    If apTenpoShiireTankaHasu_Tenpo.RecordTbl(P_CON_HASU_IDX_SETTEI_KUBUN, 0) = "企業設定" Then
                        xstrHasuSetteiKubun = apTenpoShiireTankaHasu_Tenpo.RecordTbl(P_CON_HASU_IDX_SETTEI_KUBUN, 0) & "有"
                    End If
                End If
                If xstrHasuSetteiKubun <> "" Then
                    xstrHasuKetasu      = "（" & aparrHasuKetasu(cLng(apTenpoShiireTankaHasu_Tenpo.RecordTbl(P_CON_HASU_IDX_KETASU, 0))) & "）"
                    xstrHasuShoriKubun  = aparrHasuShoriKubun(cLng(apTenpoShiireTankaHasu_Tenpo.RecordTbl(P_CON_HASU_IDX_SHORI_KUBUN, 0)))
                End If
            End If
        Else
            If apTenpoShiireTankaHasu_Gyotai.RecordCnt > 0 Then
                xstrHasuSetteiKubun = P_CON_TENPO_TANKA_SETTEI_ICHIBU
            Else
                xstrHasuSetteiKubun = P_CON_TENPO_TANKA_SETTEI_OFF
            End If
        End If
    End If

    '●Rowspanサイズ
    Dim xlngRowspanKakakuAndHasu
    Dim xlngRowspanAll
    xlngRowspanKakakuAndHasu = 5
    xlngRowspanAll = 7
    If xstrTenpoKakakuSettei = P_CON_TENPO_TANKA_SETTEI_OFF Or aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
        xlngRowspanKakakuAndHasu = xlngRowspanKakakuAndHasu - 2
        xlngRowspanAll = xlngRowspanAll - 2
    End If
    If apblnKigyoShokuzaiMasterExist = False Or aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
        xlngRowspanKakakuAndHasu = xlngRowspanKakakuAndHasu - 2
        xlngRowspanAll = xlngRowspanAll - 2
    End If

    '●備考
    Dim xstrTenpoTanka_Memo_0_0     '店舗単価設定_0
    Dim xstrTenpoTanka_Memo_0_1     '店舗単価設定_1
    Dim xstrTenpoTanka_Memo_1       '店舗仕入単価設定区分
    Dim xstrTenpoTanka_Memo_2       '店舗価格設定
    xstrTenpoTanka_Memo_0_0 = ""
    xstrTenpoTanka_Memo_0_1 = ""
    xstrTenpoTanka_Memo_1   = ""
    xstrTenpoTanka_Memo_2   = ""
    If apstrWkComType = CON_HONBU And aplngShokuzaiID <> 0 Then
        xstrTenpoTanka_Memo_0_0 = P_CON_HONBU_SHOKUZAI_TENPO_TANKA_0_0
        xstrTenpoTanka_Memo_0_1 = P_CON_HONBU_SHOKUZAI_TENPO_TANKA_0_1
        xstrTenpoTanka_Memo_1   = P_CON_HONBU_SHOKUZAI_TENPO_TANKA_1
        xstrTenpoTanka_Memo_2   = P_CON_HONBU_SHOKUZAI_TENPO_TANKA_2
    End If

%>
    <tr>
        <td class="cell_size cell_highlight_orange cell_left cell_border_top" colspan="5">
            店舗単価の設定項目
        </td>
    </tr>
    <tr>
        <td class="cell_size cell_highlight_orange cell_center" style="width:20px" rowspan="7">

        </td>
        <td class="cell_header2 cell_border cell_left" style="width:170px">
            店舗単価使用設定
        </td>
        <td class="cell_field cell_border cell_center" style="width:auto">
            <% cwStr(xstrTenpoTankaUseOnOff) %>
        </td>
        <td class="cell_field cell_border cell_center" style="width:auto" >
            
        </td>
        <td class="cell_field cell_border cell_left" >
            <p>
                <% cwStr(xstrTenpoTanka_Memo_0_0) %>
                <br />
                <% cwStr(xstrTenpoTanka_Memo_0_1) %>
            </p>
        </td>
    </tr>

    <% If apstrWkComType = CON_SIIRE And xDblTenpoSiireKubun_Value = P_CON_TENPO_SIIRE_TANKA_VALUE_KIGYO_ON_GYOSHA_NONE Then %>
        <% '仕入先ログインで、業者閲覧不可の場合は表示自体行わない' %>
    <% Else %>
    <tr>
        <td class="cell_header2 cell_border cell_left" style="width:170px">
            店舗仕入単価設定区分
        </td>
        <td class="cell_field cell_border cell_center" style="width:auto">
            <% cwStr(xstrTenpoSiireKubun) %>
        </td>
        <td class="cell_field cell_border cell_center" style="width:auto" >
            <% If apstrWkComType = CON_HONBU Then %>
            <a href="#" onclick="asOpenNewWindowTMF400(<% cwStr(aplngRowIndex) %>)">
            企業仕入先マスタ
            </a>
            <% End If %>
        </td>
        <td class="cell_field cell_border cell_left" >
            <p>
                <% cwStr(xstrTenpoTanka_Memo_1) %>
            </p>
        </td>
    </tr>
    <% End If %>

    <% If apblnKigyoShokuzaiMasterExist Then %>
        <tr>
            <td class="cell_header2 cell_border cell_left" style="width:170px">
                店舗価格設定
            </td>
            <td class="cell_field cell_border cell_center" style="width:auto">
                <% cwStr(xstrTenpoKakakuSettei) %>
            </td>
            <td class="cell_field cell_border cell_center" style="width:auto" rowspan="<% cwStr(xlngRowspanKakakuAndHasu) %>">
                <% If apstrWkComType = CON_HONBU Then %>
                    <a href="#" onclick="asOpenNewWindowTMFG20(<% cwStr(aplngRowIndex) %>)">
                    店舗価格マスタ
                    </a>
                <% End If %>
            </td>
            <td class="cell_field cell_border cell_left" rowspan="<% cwStr(xlngRowspanKakakuAndHasu) %>">
                <p>
                    <% cwStr(xstrTenpoTanka_Memo_2) %>
                </p>
            </td>
        </tr>
        <% If xstrTenpoKakakuSettei <> P_CON_TENPO_TANKA_SETTEI_OFF Then %>
        <% If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then %>
        <tr>
            <td class="cell_header2 cell_border cell_left" style="width:170px">
                &nbsp;&nbsp;設定対象
            </td>
            <td class="cell_field cell_border cell_center" style="width:auto">
                <% cwStr(xstrSetteiTaisyo) %>
            </td>
        </tr>
        <tr>
            <td class="cell_header2 cell_border cell_left" style="width:170px">
                &nbsp;&nbsp;設定内容
            </td>
            <td class="cell_field cell_border cell_center" style="width:auto">
                <% cwStr(xstrSetteiNaiyo) %>
                <% If xstrSetteiNaiyoDay <> "" Then %>
                    <br />
                    <% cwStr(xstrSetteiNaiyoDay) %>
                <% End If %>
            </td>
        </tr>
        <% End If %>
        <% End If %>
        <% If xstrHasuSetteiKubun <> "" Then %>
        <% If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then %>
        <tr>
            <td class="cell_header2 cell_border cell_left" style="width:170px">
                店舗価格端数設定
            </td>
            <td class="cell_field cell_border cell_center" style="width:auto">
                <% cwStr(xstrHasuSetteiKubun ) %>
            </td>
        </tr>
        <tr>
            <td class="cell_header2 cell_border cell_left" style="width:170px">
                &nbsp;&nbsp;設定内容
            </td>
            <td class="cell_field cell_border cell_center" style="width:auto">
                <% cwStr(xstrHasuShoriKubun & xstrHasuKetasu) %>
            </td>
        </tr>
        <% End If %>
        <% End If %>
    <% End If %>

<%
End Sub
%>

<%

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidOpenPopupResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>

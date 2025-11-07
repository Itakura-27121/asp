<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk10/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : openPopupCopyAtOneTimeLayer.asp
'*  機能概要    : 複写レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 17.5.11  No.16_099 売上速報対応（ASPIT標準）(s-597)
'*              :              No.16_080 売上取込エラー改善（ﾌｰﾄﾞｱﾄﾞﾚｽ）(s-557) by 吉村み
'*              : Rev 17.7.12  [M_売上データ取込管理]に登録しないPOS種別のデータを複写した際の不具合対応 by 吉村み
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'*              : Rev 21.11.2  No.215 スマレジとの売上連携対応（s-1091） by 西野
'*              : Rev 25.9.17 V2A9-1221 Airレジデータ（Airレジフォーマット対応）連携の件（s-1412） by 堺
'*              : Rev 25.11.6  V2A9-1245 総売上金額算出方法の仕様改修について（s-1421） by 森口
'************************************************************************
    
    '基本パラメタ
    Dim aplngUpdateMode
    Dim aplngUpdateResult
    Dim aplngListRowCount
    Dim aplngSyoriMode

    '検索用パラメタ
    Dim aplngSearchKigyoCd
    Dim aplngSearchTenpoCdFrom
    Dim aplngSearchTenpoCdTo
    Dim apstrSearchTenpoCdMulti
    Dim apstrSearchTenpoName
    Dim aplngTenpoChoices
    Dim aplngSearchMode

    '登録用パラメタ
    Dim aparrCommitTargetOnOff
    Dim aparrCommitKigyoCd
    Dim aparrCommitTenpoCd
    Dim aparrCommitPosName
    Dim aparrCommitConfigExists
    Dim aparrCommitTanmatsuNo
    Dim aparrCommitPosKigyoCd
    Dim aparrCommitPosType
    Dim aparrCommitKeiroCd

    '検索結果保持オブジェクト
    Dim apobjListResult

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得（基本）
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    aplngKigyoCd                = apRequestDataMap.GetLng("idKigyoCd", 0)
    aplngTenpoCd                = apRequestDataMap.GetLng("idTenpoCd", 0)
    aplngPosType                = apRequestDataMap.GetLng("idPosType", 0)
    aplngPosType_Old            = apRequestDataMap.GetLng("idPosType", 0)
    aplngMakerCd                = apRequestDataMap.GetLng("idMakerCd", 0)
    aplngSyoriMode              = apRequestDataMap.GetLng("idSyoriMode", 0)
    aplngListRowCount           = apRequestDataMap.GetLng("idListRowCount", 0)
    aplngCommitMode             = P_CON_COMMIT_MODE_COPY
    Call csOutputLogDebug("MAIN(openPopupCopyAtOneTimeLayer.asp)", "agstrLogName    =" & agstrLogName, agblnDebugMode)
    Call csOutputLogDebug("MAIN(openPopupCopyAtOneTimeLayer.asp)", "aplngKigyoCd    =" & aplngKigyoCd, agblnDebugMode)
    Call csOutputLogDebug("MAIN(openPopupCopyAtOneTimeLayer.asp)", "aplngTenpoCd    =" & aplngTenpoCd, agblnDebugMode)
    Call csOutputLogDebug("MAIN(openPopupCopyAtOneTimeLayer.asp)", "aplngPosType    =" & aplngPosType, agblnDebugMode)
    Call csOutputLogDebug("MAIN(openPopupCopyAtOneTimeLayer.asp)", "aplngSyoriMode  =" & aplngSyoriMode, agblnDebugMode)

    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    aplngResultCode             = G_CON_RESULT_CODE_SUCCESSFUL
    apstrWorkCreateDate         = cfSetDatetime()
    
    '画面からのPOST値（パラメタ）追加取得
    Select Case aplngSyoriMode
        Case P_CON_COPY_SYORIMODE_SEARCH
            Call asGetKensakuParameter()
        Case P_CON_COPY_SYORIMODE_COMMIT
            '疎通ステータスは「正常」で保持（※途中で「保留」があれば保留に書き換えるﾌﾗｸﾞ
            aplngResultSotsu = 1
            Call asGetCommitValues()
    End Select
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMain_MeisaiSearch()
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Or aplngResultCode = G_CON_RESULT_CODE_NO_DATA Then
        Call asCreateHtml_MeisaiSearch()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing

    Call csOutputLogDebug("MAIN(openPopupCopyAtOneTimeLayer.asp)", "複写レイヤAjax処理終了", agblnDebugMode)


Sub asGetKensakuParameter()
'************************************************************************
'*  関数名      : 検索用パラメタを取得()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    aplngSearchKigyoCd              = cLng(apRequestDataMap.GetLng("idUsableKigyoCopyLayer", 0))
    aplngSearchTenpoCdFrom          = cLng(apRequestDataMap.GetLng("idTenpoCdFrom", 0))
    aplngSearchTenpoCdTo            = cLng(apRequestDataMap.GetLng("idTenpoCdTo", 0))
    apstrSearchTenpoCdMulti         = Trim(apRequestDataMap.GetStrNullToDefault("idTenpoCdMulti", ""))
    apstrSearchTenpoName            = Trim(apRequestDataMap.GetStrNullToDefault("idTenpoName", ""))
    aplngTenpoChoices               = apRequestDataMap.GetLng("nameTenpoChoices", 0)
    aplngSearchMode                 = apRequestDataMap.GetLng("nameScope", 0)

    Call csOutputLogDebug("asGetKensakuParameter(openPopupCopyAtOneTimeLayer.asp)", "aplngSearchKigyoCd      =" & aplngSearchKigyoCd, agblnDebugMode)
    Call csOutputLogDebug("asGetKensakuParameter(openPopupCopyAtOneTimeLayer.asp)", "aplngSearchTenpoCdFrom  =" & aplngSearchTenpoCdFrom, agblnDebugMode)
    Call csOutputLogDebug("asGetKensakuParameter(openPopupCopyAtOneTimeLayer.asp)", "aplngSearchTenpoCdTo    =" & aplngSearchTenpoCdTo, agblnDebugMode)
    Call csOutputLogDebug("asGetKensakuParameter(openPopupCopyAtOneTimeLayer.asp)", "apstrSearchTenpoCdMulti =" & apstrSearchTenpoCdMulti, agblnDebugMode)
    Call csOutputLogDebug("asGetKensakuParameter(openPopupCopyAtOneTimeLayer.asp)", "apstrSearchTenpoName    =" & apstrSearchTenpoName, agblnDebugMode)
    Call csOutputLogDebug("asGetKensakuParameter(openPopupCopyAtOneTimeLayer.asp)", "aplngTenpoChoices       =" & aplngTenpoChoices, agblnDebugMode)
    Call csOutputLogDebug("asGetKensakuParameter(openPopupCopyAtOneTimeLayer.asp)", "aplngSearchMode         =" & aplngSearchMode, agblnDebugMode)

End Sub


Sub asGetCommitValues()
'************************************************************************
'*  関数名      : asGetCommitValues()
'*  機能概要    : 更新用パラメタを取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xIdx

    ReDim aparrCommitTargetOnOff(aplngListRowCount)
    ReDim aparrCommitKigyoCd(aplngListRowCount)
    ReDim aparrCommitTenpoCd(aplngListRowCount)
    ReDim aparrCommitPosName(aplngListRowCount)
    ReDim aparrCommitConfigExists(aplngListRowCount)
    ReDim aparrCommitTanmatsuNo(aplngListRowCount)
    ReDim aparrCommitPosKigyoCd(aplngListRowCount)
    ReDim aparrCommitPosType(aplngListRowCount)
    ReDim aparrCommitKeiroCd(aplngListRowCount)

    For xIdx = 0 To aplngListRowCount - 1
        aparrCommitTargetOnOff(xIdx)  = apRequestDataMap.GetLng("idCheckCopyTo_" & cStr(xIdx)      , 0)
        aparrCommitKigyoCd(xIdx)      = apRequestDataMap.GetLng("idHiddenKigyoCd_" & cStr(xIdx)    , 0)
        aparrCommitTenpoCd(xIdx)      = apRequestDataMap.GetLng("idHiddenTenpoCd_" & cStr(xIdx)    , 0)
        aparrCommitPosName(xIdx)      = apRequestDataMap.GetStrNullToDefault("idSelectPosRechoice_" & cStr(xIdx), "")
        aparrCommitConfigExists(xIdx) = apRequestDataMap.GetLng("idHiddenExists_" & cStr(xIdx)     , 0)
        aparrCommitTanmatsuNo(xIdx)   = apRequestDataMap.GetStrNullToDefault("idTextTanmatsuNo_" & cStr(xIdx), "")
        aparrCommitPosKigyoCd(xIdx)   = apRequestDataMap.GetStrNullToDefault("idTextPosKigyoCd_" & cStr(xIdx), "")
        aparrCommitPosType(xIdx)      = apRequestDataMap.GetLng("idHiddenPosType_" & cStr(xIdx)    , -1)
        aparrCommitKeiroCd(xIdx)      = apRequestDataMap.GetLng("idHiddenKeiroCd_" & cStr(xIdx)    , 0)
        Call csOutputLogDebug("asGetCommitValues(openPopupCopyAtOneTimeLayer.asp)", "aparrCommitTargetOnOff(xIdx) =" & aparrCommitTargetOnOff(xIdx), agblnDebugMode)
        Call csOutputLogDebug("asGetCommitValues(openPopupCopyAtOneTimeLayer.asp)", "aparrCommitKigyoCd(xIdx)     =" & aparrCommitKigyoCd(xIdx), agblnDebugMode)
        Call csOutputLogDebug("asGetCommitValues(openPopupCopyAtOneTimeLayer.asp)", "aparrCommitTenpoCd(xIdx)     =" & aparrCommitTenpoCd(xIdx), agblnDebugMode)
        Call csOutputLogDebug("asGetCommitValues(openPopupCopyAtOneTimeLayer.asp)", "aparrCommitPosName(xIdx)     =" & aparrCommitPosName(xIdx), agblnDebugMode)
        Call csOutputLogDebug("asGetCommitValues(openPopupCopyAtOneTimeLayer.asp)", "aparrCommitConfigExists(xIdx)=" & aparrCommitConfigExists(xIdx), agblnDebugMode)
        Call csOutputLogDebug("asGetCommitValues(openPopupCopyAtOneTimeLayer.asp)", "aparrCommitTanmatsuNo(xIdx)  =" & aparrCommitTanmatsuNo(xIdx), agblnDebugMode)
        Call csOutputLogDebug("asGetCommitValues(openPopupCopyAtOneTimeLayer.asp)", "aparrCommitPosKigyoCd(xIdx)  =" & aparrCommitPosKigyoCd(xIdx), agblnDebugMode)
        Call csOutputLogDebug("asGetCommitValues(openPopupCopyAtOneTimeLayer.asp)", "aparrCommitPosType(xIdx)     =" & aparrCommitPosType(xIdx), agblnDebugMode)
        Call csOutputLogDebug("asGetCommitValues(openPopupCopyAtOneTimeLayer.asp)", "aparrCommitKeiroCd(xIdx)     =" & aparrCommitKeiroCd(xIdx), agblnDebugMode)
    Next
End Sub


Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.5.11  No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'************************************************************************
    
    If apblnIsError Then
        'エラー動作の確認
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If

    If Not afGet_TargetInformation() Then
        Exit Sub
    End If    
    aplngZentenFollowTenpo = apTargetInformation.RecordTbl(P_CON_TARGET_IDX_STATUS, 0)

    '起動処理モードにより取得情報変更
    Select Case aplngSyoriMode
        Case P_CON_COPY_SYORIMODE_NORMAL

            If Not afGetUsableKigyo() Then
                Exit Sub
            End If

        Case P_CON_COPY_SYORIMODE_SEARCH
            If Not afGetCopyListSearchResult() Then
                Exit Sub
            End IF
            aplngMakerCd = apTargetInformation.RecordTbl(P_CON_TARGET_IDX_MAKERCD, 0)
            aplngPosKigyoCd = apTargetInformation.RecordTbl(P_CON_TARGET_IDX_POSKIGYOCD, 0)
            If Not afGetUsablePosNameByMaker() Then
                Exit Sub
            End If
        Case P_CON_COPY_SYORIMODE_COMMIT
            'マスタ更新（DELETE,INSERT）
            objConn.BeginTrans
            If Not afDeleteMasterJounalize_Copy() Then
                objConn.RollbackTrans
                Exit Sub
            End If

            '速報フォルダ作成のとき速報を取り込む店舗か判断するためのフラグをセット
            If Not afGetSokuhouTorikomiFlg() Then
                objConn.RollbackTrans
                Exit Sub
            End If

            If Not afInsertMasterJounalize_Copy() Then
                objConn.RollbackTrans
                Exit Sub
            End If
            
            If aplngKeiroCd <> 0 Then
                '経路有り時のみ、フォルダ作成振分を実施                
                If Not afMakefolderJounalize_Copy() Then
                    'Mkdirできなかった場合もRollback
                    objConn.RollbackTrans
                    Exit Sub
                End If
            End If
            objConn.CommitTrans

    End Select
    
End Sub


Function afGetCopyListSearchResult()
'************************************************************************
'*  関数名      : afGetCopyListSearchResult()
'*  機能概要    : コピー対象の一覧をリスト表示するための一覧を取得
'*  引数        : 無し
'*  戻り値      : true：正常時、false：エラー時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetCopyListSearchResult = False
    
    Set xParameterList = New ParameterList
    xSql = ""
    
    '未設定のデータを取得
    xSql = afCreateSql_CopyList(xParameterList, 0)

    '設定済みデータを含む場合は、取得用SQLをUNION
    If aplngSearchMode = P_CON_SCOPE_INCLUDE_EXISTING Then
        xSql = xSql & " UNION ALL " & afCreateSql_CopyList(xParameterList, 1)
    End If
    xSql = xSql & " ORDER BY 企業CD, 店舗CD "

    Set apobjListResult = cfSelectArrayData(xSql, xParameterList, "afGetCopyListSearchResult(openPopupCopyAtOneTimeLayer.asp)")

    Select Case apobjListResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    Case Else
        'SQL_NG
        If apobjListResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetCopyListSearchResult = True

End Function

Function afCreateSql_CopyList(byRef vParameterList, byVal vbolExists)
'************************************************************************
'*  関数名      : afCreateSql_CopyList()
'*  機能概要    : コピー対象の一覧をリスト表示するためのSQLを作成
'*  引数        : byRef：vParameterList：パラメタ
'*              : byVal：vbolExists    ：設定済み有無（0：未設定、1：設定済み）
'*  戻り値      : true：正常時、false：エラー時
'*  備考        : 未設定、設定それぞれのSQLを組む
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.6.26  No.16_077 売上取込エラー改善（POSCUBE) by 吉村み
'*              : Rev 18.7.6 No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'************************************************************************

    afCreateSql_CopyList = ""
    Dim xSql

    xSql = ""

    'SQL作成（基本部分）
    xSql = xSql & "SELECT M_店舗.[企業CD] "
    xSql = xSql & "      ,M_企業.[企業名称] "
    xSql = xSql & "      ,M_店舗.[店舗CD] "
    xSql = xSql & "      ,M_店舗.[店舗名称] "
    xSql = xSql & "      ,M_店舗.[店舗ｶﾅ名称] "
    xSql = xSql & "      , " & cStr(vbolExists) & " AS 設定有無 "   '設定済みか否か、SELECTで持っておく
    xSql = xSql & "      ,ISNULL(CONVERT(VARCHAR, TBL_管理JOIN.[端末番号]), '') AS 端末番号 "
    xSql = xSql & "      ,ISNULL(TBL_管理JOIN.[POS種別], -1) AS POS種別 "
    xSql = xSql & "      ,ISNULL(TBL_付加JOIN.[経路CD], 0) AS 経路CD "
    xSql = xSql & "      ,ISNULL(CONVERT(VARCHAR, TBL_管理JOIN.[POS企業CD]), '') AS POS企業CD "
    xSql = xSql & "  FROM [M_店舗] WITH(NOLOCK) "
    xSql = xSql & "  INNER JOIN [M_企業] WITH(NOLOCK) "
    xSql = xSql & "  ON  M_店舗.企業CD = M_企業.企業CD "
    xSql = xSql & "  INNER JOIN [M_店舗詳細] WITH(NOLOCK) "
    xSql = xSql & "  ON  M_店舗.企業CD = M_店舗詳細.企業CD "
    xSql = xSql & "  AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
    xSql = xSql & "  INNER JOIN M_企業修正 WITH(NOLOCK) "
    xSql = xSql & "  ON  M_店舗.企業CD = M_企業修正.企業CD "
    xSql = xSql & "  LEFT JOIN ( " & afCreateSql_FourTablesUnionAll("TBL_WORK") & ")  TBL_管理JOIN "    
    xSql = xSql & "  ON  M_店舗.企業CD = TBL_管理JOIN.企業CD "
    xSql = xSql & "  AND M_店舗.店舗CD = TBL_管理JOIN.店舗CD "
    xSql = xSql & "  LEFT JOIN M_売上ﾃﾞｰﾀ取込管理_付加情報 TBL_付加JOIN "
    xSql = xSql & "  ON  TBL_管理JOIN.企業CD  = TBL_付加JOIN.企業CD "
    xSql = xSql & "  AND TBL_管理JOIN.店舗CD  = TBL_付加JOIN.店舗CD "
    xSql = xSql & "  AND TBL_管理JOIN.POS種別 = TBL_付加JOIN.POS種別 "

    xSql = xSql & "  WHERE M_店舗.企業CD = ?"
    Call vParameterList.AddNumeric(aplngSearchKigyoCd, 8, 0)                '企業CD, numeric(8, 0)

	xSql = xSql & "  AND (CASE WHEN M_店舗詳細.ASPITﾃﾞｰﾀ終了日付 <> '9999/99/99' "
	xSql = xSql & "           THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.ASPITﾃﾞｰﾀ終了日付),111) "
	xSql = xSql & "           ELSE '9999/99/99' "
	xSql = xSql & "       END) > ? "
    Call vParameterList.AddVarchar(Left(apstrWorkCreateDate, 10), 10)       '当日, varchar(10, 0)

    'SQL作成（画面入力による変更部分・企業）
    If aplngKigyoCd = aplngSearchKigyoCd Then
        '企業がコピー元と同じ場合は、自店舗は除外
        xSql = xSql & "  AND M_店舗.店舗CD <> ? "
        Call vParameterList.AddNumeric(aplngTenpoCd, 4, 0)                '店舗CD, numeric(4, 0)
    End If

    'SQL作成（画面入力による変更部分・店舗CD）
    Select Case aplngTenpoChoices
        Case P_CON_TENPO_CHOICES_SOLO
            Call csOutputLogDebug("afGetCopyListSearchResult(openPopupCopyAtOneTimeLayer.asp)", "店舗指定：SOLO", agblnDebugMode)
            If aplngSearchTenpoCdFrom <> 0 Then
                xSql = xSql & "  AND M_店舗.店舗CD = ? "
                Call vParameterList.AddNumeric(aplngSearchTenpoCdFrom, 4, 0)    '店舗CD, numeric(4, 0)
            End If

        Case P_CON_TENPO_CHOICES_MULTI
            Call csOutputLogDebug("afGetCopyListSearchResult(openPopupCopyAtOneTimeLayer.asp)", "店舗指定：MULTI", agblnDebugMode)
            If apstrSearchTenpoCdMulti <> "" Then
                Dim xlngTenpoCdSplit
                Dim xArray
                Dim xIdx
                xArray = Split(apstrSearchTenpoCdMulti, vbLf)
                xSql = xSql & " AND M_店舗.店舗CD IN ("
                For xIdx = 0 To UBound(xArray)
                    xlngTenpoCdSplit = cLng(Trim(xArray(xIdx)))
                    If xlngTenpoCdSplit = 0 Then
                        Exit For
                    End If
                    If xIdx > 0 Then
                        xSql = xSql & ", ?"
                    Else
                        xSql = xSql & "?"
                    End If
                    Call vParameterList.AddNumeric(xlngTenpoCdSplit, 4, 0)           '店舗CD, numeric(4, 0)
                Next
                xSql = xSql & ")"
            End If

        Case P_CON_TENPO_CHOICES_FORWARDMATCH
            Call csOutputLogDebug("afGetCopyListSearchResult(openPopupCopyAtOneTimeLayer.asp)", "店舗指定：FORWARD_MATCH", agblnDebugMode)
            If aplngSearchTenpoCdFrom <> 0 Then
                xSql = xSql & "  AND M_店舗.店舗CD LIKE ? "
                Call vParameterList.AddVarchar(cStr(aplngSearchTenpoCdFrom) & "%", 5)    '店舗CD, numeric(4, 0) +1
            End If

        Case P_CON_TENPO_CHOICES_RANGE
            Call csOutputLogDebug("afGetCopyListSearchResult(openPopupCopyAtOneTimeLayer.asp)", "店舗指定：RANGE", agblnDebugMode)
            If aplngSearchTenpoCdFrom <> 0 Then
                xSql = xSql & "  AND M_店舗.店舗CD >= ?"
                Call vParameterList.AddNumeric(aplngSearchTenpoCdFrom, 4, 0)    '店舗CD, numeric(4, 0)
            End If
            If aplngSearchTenpoCdTo <> 0 Then
                xSql = xSql & "  AND M_店舗.店舗CD <= ?"
                Call vParameterList.AddNumeric(aplngSearchTenpoCdTo, 4, 0)      '店舗CD, numeric(4, 0)
            End If
            
    End Select

    'SQL作成（画面入力による変更部分・店舗名）
    If apstrSearchTenpoName <> "" Then
        xSql = xSql & "  AND M_店舗.店舗名称 LIKE ? "
        Call vParameterList.AddVarchar("%" & apstrSearchTenpoName & "%", 52)    '店舗, varchar(50) +2
    End If

    'SQL作成（画面入力による変更部分・検索範囲）
    Dim xstrNot
    Dim xstrAndOr

    'SQL作成（画面入力による変更部分・設定有無）
    If vbolExists = 0 Then
        '未設定データの場合は、NOT EXISTS、管理と付加どちらかにあってはだめ
        xstrNot = "NOT"
        xstrAndOr = "AND"
    Else
        '未設定データの場合は、NOT EXISTS、管理と付加どちらかにあるデータも対象
        xstrNot = ""
        xstrAndOr = "OR"
    End If
    xSql = xSql & "  AND (" & xstrNot & " EXISTS (  "
    xSql = xSql & "    SELECT  * "
    xSql = xSql & "    FROM (" & afCreateSql_FourTablesUnionAll("TBL_WORK") & ")  TBL_管理 "
    xSql = xSql & "    WHERE TBL_管理.企業CD = M_店舗.企業CD "
    xSql = xSql & "      AND TBL_管理.店舗CD = M_店舗.店舗CD "
    xSql = xSql & "  ) "
    xSql = xSql & "  " & xstrAndOr & " " & xstrNot & " EXISTS (  "
    xSql = xSql & "    SELECT  * "
    xSql = xSql & "    FROM M_売上ﾃﾞｰﾀ取込管理_付加情報 TBL_付加 WITH(NOLOCK) "
    xSql = xSql & "    WHERE TBL_付加.企業CD = M_店舗.企業CD "
    xSql = xSql & "      AND TBL_付加.店舗CD = M_店舗.店舗CD "
    xSql = xSql & "  ) "
    xSql = xSql & "  ) "


    afCreateSql_CopyList = xSql

End Function


Function afDeleteMasterJounalize_Copy()
'************************************************************************
'*  関数名      : afDeleteMasterJounalize_Copy()
'*  機能概要    : マスタ削除親処理（複写レイヤ）
'*  引数        : 無し
'*  戻り値      : true：正常時、false：エラー時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xlngKigyoCd_Swap
    Dim xlngTenpoCd_Swap
    Dim xIdx
    
    afDeleteMasterJounalize_Copy = false
    Call csOutputLogDebug("afDeleteMasterJounalize_Copy(openPopupCopyAtOneTimeLayer.asp)", "DELETE処理開始", agblnDebugMode)

    'コピー元情報を「aplng」にもっているので、削除に一旦退避
    xlngKigyoCd_Swap = aplngKigyoCd
    xlngTenpoCd_Swap = aplngTenpoCd

    For xIdx = 0 To aplngListRowCount - 1
        If cLng(aparrCommitTargetOnOff(xIdx)) = 1  Then    '対象チェックON時のみ削除処理（存在無しでも過去データで手修正によるデータ残存可能性）
            aplngKigyoCd    = aparrCommitKigyoCd(xIdx)
            aplngTenpoCd    = aparrCommitTenpoCd(xIdx)
            apstrTanmatsuNo = aparrCommitTanmatsuNo(xIdx)
            aplngPosType_Old = aparrCommitPosType(xIdx)
            aplngKeiroCd_Old = aparrCommitKeiroCd(xIdx)
            aplngPosType    = cLng(apTargetInformation.RecordTbl(P_CON_TARGET_IDX_POSTYPE, 0))
            aplngKeiroCd    = cLng(apTargetInformation.RecordTbl(P_CON_TARGET_IDX_KEIROCD, 0))
            '経路の情報はとっておく
            If Not afGetSelectedKeiro() Then
                aplngKigyoCd = xlngKigyoCd_Swap
                aplngTenpoCd = xlngTenpoCd_Swap
                Exit Function
            End If
            Dim vlngKeepAirTriq
            vlngKeepAirTriq = 0
            If aplngKeiroCd = aplngKeiroCd_Old Then
                '経路が変更無いときは、消さない
                vlngKeepAirTriq = 1
            End If
            If Not afDeleteMasterJounalize(vlngKeepAirTriq) Then
                aplngKigyoCd = xlngKigyoCd_Swap
                aplngTenpoCd = xlngTenpoCd_Swap
                Exit Function
            End If
        End If
    Next
    aplngKigyoCd = xlngKigyoCd_Swap
    aplngTenpoCd = xlngTenpoCd_Swap

    Call csOutputLogDebug("afDeleteMasterJounalize_Copy(openPopupCopyAtOneTimeLayer.asp)", "DELETE処理正常終了", agblnDebugMode)
    afDeleteMasterJounalize_Copy = true
End Function

Function afInsertMasterJounalize_Copy()
'************************************************************************
'*  関数名      : afInsertMasterJounalize_Copy()
'*  機能概要    : マスタ登録親処理（複写レイヤ）
'*  引数        : 無し
'*  戻り値      : true：正常時、false：エラー時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'************************************************************************
    Dim xIdx
    
    afInsertMasterJounalize_Copy = false
    Call csOutputLogDebug("afInsertMasterJounalize_Copy(openPopupCopyAtOneTimeLayer.asp)", "INSERT処理開始", agblnDebugMode)

    For xIdx = 0 To aplngListRowCount - 1
        If cLng(aparrCommitTargetOnOff(xIdx)) Then    '対象チェックONで複写（登録）処理
            aplngPosType = cLng(apTargetInformation.RecordTbl(P_CON_TARGET_IDX_POSTYPE, 0))
            aplngKeiroCd = cLng(apTargetInformation.RecordTbl(P_CON_TARGET_IDX_KEIROCD, 0))
            '経路の情報はとっておく
            If Not afGetSelectedKeiro() Then
                Exit Function
            End If

            '１行ずつ追加
            If Not afInsertMasterJounalize_CopyOne(xIdx) Then
                Exit Function
            End If
        End If
    Next

    '企業単位の場合、「１回だけ」実施（企業が異なる場合のみ）
    'すでに定義があるかどうかは、関数内でチェックする
    If aplngKeiroCd <> 0 Then
        If cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_CONFIG, 0)) = P_CON_CONFIG_BY_KIGYO Then
            If Not(afInsertMasterFtpKanri_ByKigyo_Copy()) Then
                Exit Function
            End If
        End If
    End If

    Call csOutputLogDebug("afInsertMasterJounalize_Copy(openPopupCopyAtOneTimeLayer.asp)", "INSERT処理正常終了", agblnDebugMode)
    afInsertMasterJounalize_Copy = true

End Function

Function afInsertMasterJounalize_CopyOne(byVal vIdx)
'************************************************************************
'*  関数名      : afInsertMasterJounalize_Copy()
'*  機能概要    : マスタ登録親処理（複写レイヤ）
'*  引数        : byVal vIdx：画面行数（0～）
'*  戻り値      : true：正常時、false：エラー時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'************************************************************************

    afInsertMasterJounalize_CopyOne = false 

    '管理    
    Select Case aplngPosType
        Case P_CON_POSTYPE_NECF1OLD
            If Not(afInsertMasterNECI_Copy(vIdx)) Then
                Exit Function
            End If
        Case P_CON_POSTYPE_CXD
            If Not(afInsertMasterCXDHenkan_Copy(vIdx)) Then
                Exit Function
            End If
        Case P_CON_POSTYPE_SHARP, P_CON_POSTYPE_FOODADDRESS
            If Not(afInsertMasterTanmatsuHenkan_Copy(vIdx)) Then
                Exit Function
            End If
        Case Else
            If Not(afInsertMasterKanri_Copy(vIdx)) Then
                Exit Function
            End If
    End Select

    '付加
    If Not(afInsertMasterFuka_Copy(vIdx)) Then
        Exit Function
    End If

    '売上区分、売上区分連携は、企業CDが一致の場合のみコピー実施
    If aplngKigyoCd = aparrCommitKigyoCd(vIdx) Then
        
        If Not(afInsertMasterUriageKubun_Copy(1, vIdx)) Then
            Exit Function
        End If
        If Not(afInsertMasterUriageKubun_Copy(2, vIdx)) Then
            Exit Function
        End If
        If Not(afInsertMasterUriageRenkei_Copy(vIdx)) Then
            Exit Function
        End If
    End If

    '値引区分、値引区分連携は、企業CDが一致の場合のみコピー実施
    If aplngKigyoCd = aparrCommitKigyoCd(vIdx) Then
        If Not(afInsertMasterNebikiKubun_Copy(1, vIdx)) Then
            Exit Function
        End If
        If Not(afInsertMasterNebikiKubun_Copy(2, vIdx)) Then
            Exit Function
        End If
        If Not(afInsertMasterNebikiRenkei_Copy(vIdx)) Then
            Exit Function
        End If
    End If

    '通信系はコピーはしないが店舗単位の場合は「同じ設定があるか」は見る（複写終了時のメッセージ制御）
    If aplngKeiroCd <> 0 Then
        If cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_PUTGET, 0)) = P_CON_PUTGETTYPE_GET And _
           cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_CONFIG, 0)) = P_CON_CONFIG_BY_TENPO Then
            If cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_TSUSHIN, 0)) = P_CON_TSUSHIN_FTP Then
                If Not afCheckMasterFtpKanri_CopyTo(vIdx) Then
                    Exit Function
                End If
            Else
                If Not afCheckMasterAirTriq_CopyTo(vIdx) Then
                    Exit Function
                End If
            End If
        End If
    End If

    '税種類は、企業CDが一致の場合のみコピー実施
    If aplngKigyoCd = aparrCommitKigyoCd(vIdx) Then
        If Not afInsertMasterTaxType_Copy(vIdx) Then
            Exit Function
        End If
    End If

    afInsertMasterJounalize_CopyOne = true
End Function


Function afInsertMasterNECI_Copy(byVal vIdx)
'************************************************************************
'*  関数名      : afInsertMasterNECI_Copy
'*  機能概要    : M_NECIﾃﾞｰﾀ取込管理へINSERT
'*  引数        : byVal vIdx：画面行数（0～）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertMasterNECI_Copy = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [M_NECIﾃﾞｰﾀ取込管理] ( "
    xSql = xSql & "       [企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[値引区分ﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[売上区分ﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ別税ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別税ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別単品値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別席料ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別税ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別単品値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別席料ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[処理区分] "
    xSql = xSql & "      ,[ﾕｰｻﾞID] "
    xSql = xSql & "      ,[更新日付] "
    xSql = xSql & ")  "
    xSql = xSql & "SELECT  "
    xSql = xSql & "       ? AS [企業CD] "
    xSql = xSql & "      ,? AS [店舗CD] "
    Call xParameterList.AddNumeric(aparrCommitKigyoCd(vIdx), 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aparrCommitTenpoCd(vIdx), 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "      ,[値引区分ﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[売上区分ﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ別税ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別税ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別単品値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別席料ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別税ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別単品値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別席料ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[処理区分] "
    xSql = xSql & "      ,? AS [ﾕｰｻﾞID] "
    xSql = xSql & "      ,? AS [更新日付] "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付
    xSql = xSql & "FROM M_NECIﾃﾞｰﾀ取込管理 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "      企業CD = ? "
    xSql = xSql & "  AND 店舗CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertMasterNECI_Copy(openPopupCopyAtOneTimeLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertMasterNECI_Copy = True
    Case Else
        'SQL_NG
        afInsertMasterNECI_Copy = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afInsertMasterCXDHenkan_Copy(byVal vIdx)
'************************************************************************
'*  関数名      : afInsertMasterCXDHenkan_Copy
'*  機能概要    : M_ｼｽﾃﾑ連携企業変換へINSERT
'*  引数        : byVal vIdx：画面行数（0～）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 18.7.6 No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertMasterCXDHenkan_Copy = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [M_ｼｽﾃﾑ連携企業変換] ( "
    xSql = xSql & "       [POS区分] "
    xSql = xSql & "      ,[提供会社コード] "
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[ASPIT企業CD] "
    xSql = xSql & "      ,[ASPIT店舗CD] "
    xSql = xSql & "      ,[備考] "
    xSql = xSql & "      ,[ﾒﾆｭｰCD取得元区分] "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ別取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[支払明細取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[取消明細取込ﾌﾗｸﾞ] "
    xSql = xSql & ") "
    xSql = xSql & "SELECT  "
    xSql = xSql & "       [POS区分] "
    xSql = xSql & "      ,[提供会社コード] "
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,? AS [店舗CD] "
    xSql = xSql & "      ,? AS [ASPIT企業CD] "
    xSql = xSql & "      ,? AS [ASPIT店舗CD] "
    Call xParameterList.AddNumeric(aparrCommitTanmatsuNo(vIdx), 4, 0)   'POS店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aparrCommitKigyoCd(vIdx), 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aparrCommitTenpoCd(vIdx), 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "      ,[備考] "
    xSql = xSql & "      ,[ﾒﾆｭｰCD取得元区分] "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ別取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[支払明細取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[取消明細取込ﾌﾗｸﾞ] "
    xSql = xSql & "FROM M_ｼｽﾃﾑ連携企業変換 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "      ASPIT企業CD = ? "
    xSql = xSql & "  AND ASPIT店舗CD = ? "
    xSql = xSql & "  AND POS区分 = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertMasterCXDHenkan_Copy(openPopupCopyAtOneTimeLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertMasterCXDHenkan_Copy = True
    Case Else
        'SQL_NG
        afInsertMasterCXDHenkan_Copy = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function



Function afInsertMasterTanmatsuHenkan_Copy(byVal vIdx)
'************************************************************************
'*  関数名      : afInsertMasterTanmatsuHenkan_Copy
'*  機能概要    : M_端末番号企業店舗変換へINSERT
'*  引数        : byVal vIdx：画面行数（0～）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.5.11  No.16_080 売上取込エラー改善（ﾌｰﾄﾞｱﾄﾞﾚｽ）(s-557) by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertMasterTanmatsuHenkan_Copy = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [M_端末番号企業店舗変換] ( "
    xSql = xSql & "       [POS種別] "
    xSql = xSql & "      ,[端末番号] "
    xSql = xSql & "      ,[ASPIT企業CD] "
    xSql = xSql & "      ,[ASPIT店舗CD] "
    xSql = xSql & "      ,[ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ税抜区分] "
    xSql = xSql & "      ,[時間別税抜区分] "
    xSql = xSql & "      ,[客層別税抜区分] "
    xSql = xSql & "      ,[消費税端数処理] "
    xSql = xSql & "      ,[時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ別取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[支払明細取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[値引明細取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾕｰｻﾞID] "
    xSql = xSql & "      ,[更新日付] "
    xSql = xSql & ") "
    xSql = xSql & "SELECT  "
    xSql = xSql & "       [POS種別] "
    xSql = xSql & "      ,? AS [端末番号] "
    xSql = xSql & "      ,? AS [ASPIT企業CD] "
    xSql = xSql & "      ,? AS [ASPIT店舗CD] "
    Call xParameterList.AddVarchar(aparrCommitTanmatsuNo(vIdx), 13)     '端末番号, varchar(13)
    Call xParameterList.AddNumeric(aparrCommitKigyoCd(vIdx), 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aparrCommitTenpoCd(vIdx), 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "      ,[ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ税抜区分] "
    xSql = xSql & "      ,[時間別税抜区分] "
    xSql = xSql & "      ,[客層別税抜区分] "
    xSql = xSql & "      ,[消費税端数処理] "
    xSql = xSql & "      ,[時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ別取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[支払明細取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[値引明細取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,? AS [ﾕｰｻﾞID] "
    xSql = xSql & "      ,? AS [更新日付] "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付
    xSql = xSql & "FROM M_端末番号企業店舗変換 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "      ASPIT企業CD = ? "
    xSql = xSql & "  AND ASPIT店舗CD = ? "
    xSql = xSql & "  AND POS種別 = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertMasterTanmatsuHenkan_Copy(openPopupCopyAtOneTimeLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertMasterTanmatsuHenkan_Copy = True
    Case Else
        'SQL_NG
        afInsertMasterTanmatsuHenkan_Copy = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertMasterKanri_Copy(byVal vIdx)
'************************************************************************
'*  関数名      : afInsertMasterKanri
'*  機能概要    : M_売上ﾃﾞｰﾀ取込管理へINSERT
'*  引数        : byVal vIdx：画面行数（0～）
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 【修正POINT：実績項目追加】
'*                【修正POINT：詳細項目追加】
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 18.7.6   No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'*              : Rev 25.11.6  V2A9-1245 総売上金額算出方法の仕様改修について（s-1421） by 森口
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx

    Dim xstrKobetsuPath

    afInsertMasterKanri_Copy = False
    
    If apSelectedKeiro.RecordCnt = 0 Then
        xstrKobetsuPath = ""
    Else
        xstrKobetsuPath = apSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_EACH_PATH, 0)
        xstrKobetsuPath = afReplaceString(xstrKobetsuPath,      _     
                                          P_CON_FOLDER_KIGYOCD,  _
                                          cStr(aparrCommitKigyoCd(vIdx)),    _
                                          cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_EACH_KIGYOSWAPCD, 0)), _
                                          8)
        xstrKobetsuPath = afReplaceString(xstrKobetsuPath,      _     
                                          P_CON_FOLDER_TENPOCD,  _
                                          cStr(aparrCommitTenpoCd(vIdx)),    _
                                          cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_EACH_TENPOSWAPCD, 0)), _
                                          4)
    End If
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO M_売上ﾃﾞｰﾀ取込管理( "
    xSql = xSql & "    企業CD "
    xSql = xSql & "  , 店舗CD "
    xSql = xSql & "  , POS種別 "
    xSql = xSql & "  , 端末番号 "
    xSql = xSql & "  , POS企業CD "
    xSql = xSql & "  , 値引区分ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 売上区分ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ別税ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別税抜ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別席料ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別税ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別席料ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別値引ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾁｹｯﾄ税抜ﾌﾗｸﾞ "
    xSql = xSql & "  , 個別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 個別企業受信ﾊﾟｽ "
    xSql = xSql & "  , ﾃﾝﾎﾟｽﾌﾗｸﾞ "
    xSql = xSql & "  , NECACT部門使用区分 "
    xSql = xSql & "  , 時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , INOUT取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD "
    xSql = xSql & "  , ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD "
    xSql = xSql & "  , ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称 "
    xSql = xSql & "  , 営業日合算ﾌﾗｸﾞ "
    xSql = xSql & "  , 店舗ﾒﾆｭｰ取込方法 "
    xSql = xSql & "  , 個別結果送信ﾒｰﾙｱﾄﾞﾚｽ "
    xSql = xSql & "  , 上書ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ "
    xSql = xSql & "  , NEC合計値引401取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 券売機設置台数 "
    xSql = xSql & "  , 営業開始時刻 "
    xSql = xSql & "  , 営業時刻区分 "
    xSql = xSql & "  , ｻｰﾊﾞ優先ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別客層取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 支払明細取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 値引明細取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾁｹｯﾄ売上取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ｸﾚｼﾞｯﾄ売上取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 取消明細取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 売上速報取込ﾌﾗｸﾞ "
    xSql = xSql & "  , TECﾌﾘｰ1集計区分 "
    xSql = xSql & "  , TECﾌﾘｰ2集計区分 "
    xSql = xSql & "  , TECﾌﾘｰ3集計区分 "
    xSql = xSql & "  , TECﾒﾆｭｰ別ﾌﾘｰ集計区分 "
    xSql = xSql & "  , TEC売上税抜計算 "
    xSql = xSql & "  , TEC売上税抜計算端数処理区分 "
    xSql = xSql & "  , poscube軽減税率対応ﾌﾗｸﾞ "
    xSql = xSql & "  , 項目説明 "
    xSql = xSql & "  , ﾕｰｻﾞID "
    xSql = xSql & "  , 更新日付 "
    xSql = xSql & "  , 売上日判断基準日時 "
    xSql = xSql & "  , 売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ " 
    xSql = xSql & "  , ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ " 
    xSql = xSql & "  , 日報単品値割引ﾌﾗｸﾞ "
    xSql = xSql & ") "
    xSql = xSql & "SELECT "
    xSql = xSql & "    ? AS 企業CD "
    xSql = xSql & "  , ? AS 店舗CD "
    Call xParameterList.AddNumeric(aparrCommitKigyoCd(vIdx), 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aparrCommitTenpoCd(vIdx), 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "  , POS種別 "
    If (cLng(apTargetInformation.RecordTbl(P_CON_TARGET_IDX_POSTENPOUSE, 0)) = 1) Then
        If aparrCommitTanmatsuNo(vIdx) = "" And aplngPosType = P_CON_POSTYPE_DEJIJAPAN Then
            xSql = xSql & "  , NULL AS 端末番号 "
        Else
            xSql = xSql & "  , ? AS 端末番号 "
            Call xParameterList.AddVarchar(aparrCommitTanmatsuNo(vIdx), 32)     '端末番号, varchar(32)
        End If
    Else
        xSql = xSql & "  , 端末番号 "
    End If
    If (aplngPosType = P_CON_POSTYPE_AIRREG) Then
        xSql = xSql & "  , ? AS POS企業CD "
        Call xParameterList.AddVarchar(aparrCommitPosKigyoCd(vIdx), 13)     'POS企業CD, varchar(13)
    Else
        xSql = xSql & "  , POS企業CD "
    End If
    xSql = xSql & "  , 値引区分ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 売上区分ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ別税ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別税抜ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別席料ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別税ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別席料ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別値引ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾁｹｯﾄ税抜ﾌﾗｸﾞ "
    xSql = xSql & "  , 個別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ? AS 個別企業受信ﾊﾟｽ "
    Call xParameterList.AddVarchar(xstrKobetsuPath, 50)                 '個別企業受信ﾊﾟｽ, varchar(50)
    xSql = xSql & "  , ﾃﾝﾎﾟｽﾌﾗｸﾞ "
    xSql = xSql & "  , NECACT部門使用区分 "
    xSql = xSql & "  , 時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , INOUT取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD "
    xSql = xSql & "  , ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD "
    xSql = xSql & "  , ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称 "
    xSql = xSql & "  , 営業日合算ﾌﾗｸﾞ "
    xSql = xSql & "  , 店舗ﾒﾆｭｰ取込方法 "
    xSql = xSql & "  , 個別結果送信ﾒｰﾙｱﾄﾞﾚｽ "
    xSql = xSql & "  , 上書ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ "
    xSql = xSql & "  , NEC合計値引401取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 券売機設置台数 "
    xSql = xSql & "  , 営業開始時刻 "
    xSql = xSql & "  , 営業時刻区分 "
    xSql = xSql & "  , ｻｰﾊﾞ優先ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別客層取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 支払明細取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 値引明細取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾁｹｯﾄ売上取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ｸﾚｼﾞｯﾄ売上取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 取消明細取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 売上速報取込ﾌﾗｸﾞ "
    xSql = xSql & "  , TECﾌﾘｰ1集計区分 "
    xSql = xSql & "  , TECﾌﾘｰ2集計区分 "
    xSql = xSql & "  , TECﾌﾘｰ3集計区分 "
    xSql = xSql & "  , TECﾒﾆｭｰ別ﾌﾘｰ集計区分 "
    xSql = xSql & "  , TEC売上税抜計算 "
    xSql = xSql & "  , TEC売上税抜計算端数処理区分 "
    xSql = xSql & "  , poscube軽減税率対応ﾌﾗｸﾞ "
    xSql = xSql & "  , 項目説明 "
    xSql = xSql & "  , ? AS ﾕｰｻﾞID "
    xSql = xSql & "  , ? AS 更新日付 "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付
    xSql = xSql & "  , 売上日判断基準日時 "
    xSql = xSql & "  , 売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 日報単品値割引ﾌﾗｸﾞ "
    xSql = xSql & "FROM M_売上ﾃﾞｰﾀ取込管理 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "      企業CD = ? "
    xSql = xSql & "  AND 店舗CD = ? "
    xSql = xSql & "  AND POS種別 = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertMasterKanri_Copy(openPopupCopyAtOneTimeLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertMasterKanri_Copy = True
    Case Else
        'SQL_NG
        afInsertMasterKanri_Copy = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afInsertMasterFuka_Copy(byVal vIdx)
'************************************************************************
'*  関数名      : afInsertMasterFuka_Copy
'*  機能概要    : M_売上ﾃﾞｰﾀ取込管理_付加情報へINSERT
'*  引数        : byVal vIdx：画面行数（0～）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.5.11  No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    Dim xstrSokuhouPath

    afInsertMasterFuka_Copy = False
    
    '速報を取り込む店舗のみ速報ﾃﾞｰﾀ受信ﾊﾟｽを登録
    If apSelectedKeiro.RecordCnt = 0 Or apblnUriageSokuhouTorikomiFlg = False Then
        xstrSokuhouPath = ""
    Else
        Call asMakeSokuhouDataPath(xstrSokuhouPath,aparrCommitKigyoCd(vIdx),aparrCommitTenpoCd(vIdx),apSelectedKeiro)
    End If
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO M_売上ﾃﾞｰﾀ取込管理_付加情報( "
    xSql = xSql & "       [企業CD]  "
    xSql = xSql & "      ,[店舗CD]  "
    xSql = xSql & "      ,[POS種別]  "
    xSql = xSql & "      ,[ﾒｰｶｰCD]  "
    xSql = xSql & "      ,[POS機種名]  "
    xSql = xSql & "      ,[経路CD]  "
    xSql = xSql & "      ,[ﾛｸﾞｲﾝID]  "
    xSql = xSql & "      ,[ﾊﾟｽﾜｰﾄﾞ]  "
    xSql = xSql & "      ,[ﾌｫﾙﾀﾞﾊﾟｽ]  "
    xSql = xSql & "      ,[店舗説明]  "
    xSql = xSql & "      ,[集信終了日]  "
    xSql = xSql & "      ,[速報ﾃﾞｰﾀ受信ﾊﾟｽ]  "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系]  "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称]  "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価]  "
    xSql = xSql & "      ,[税種類設定ﾌﾗｸﾞ]  "
    xSql = xSql & "      ,[新税種類開始日]  "
    xSql = xSql & "      , ﾕｰｻﾞID "
    xSql = xSql & "      , 更新日付 "
    xSql = xSql & ") "
    xSql = xSql & "SELECT "
    xSql = xSql & "       ? AS [企業CD]  "
    xSql = xSql & "      ,? AS [店舗CD]  "
    Call xParameterList.AddNumeric(aparrCommitKigyoCd(vIdx), 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aparrCommitTenpoCd(vIdx), 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "      ,[POS種別]  "
    xSql = xSql & "      ,[ﾒｰｶｰCD]  "
    If aparrCommitPosName(vIdx) = "" Then
        xSql = xSql & "      ,[POS機種名]  "
    Else
    xSql = xSql & "      ,? AS [POS機種名]  "
        Call xParameterList.AddVarchar(aparrCommitPosName(vIdx), 50)    'POS機種名, varchar(50)
    End If
    xSql = xSql & "      ,[経路CD]  "
    xSql = xSql & "      ,[ﾛｸﾞｲﾝID]  "
    xSql = xSql & "      ,[ﾊﾟｽﾜｰﾄﾞ]  "
    xSql = xSql & "      ,[ﾌｫﾙﾀﾞﾊﾟｽ]  "
    xSql = xSql & "      ,[店舗説明]  "
    xSql = xSql & "      ,[集信終了日]  "
    xSql = xSql & "      , ? AS 速報ﾃﾞｰﾀ受信ﾊﾟｽ  "
    Call xParameterList.AddVarchar(xstrSokuhouPath, 50)     '速報ﾃﾞｰﾀ受信ﾊﾟｽ, varchar(50)
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系]  "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称]  "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価]  "
    xSql = xSql & "      ,[税種類設定ﾌﾗｸﾞ]  "
    xSql = xSql & "      ,[新税種類開始日]  "
    xSql = xSql & "      , ? AS ﾕｰｻﾞID "
    xSql = xSql & "      , ? AS 更新日付 "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付
    xSql = xSql & "FROM [M_売上ﾃﾞｰﾀ取込管理_付加情報] WITH(NOLOCK)  "
    xSql = xSql & "WHERE  "
    xSql = xSql & "      企業CD = ? "
    xSql = xSql & "  AND 店舗CD = ? "
    xSql = xSql & "  AND POS種別 = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertMasterFuka_Copy(openPopupCopyAtOneTimeLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertMasterFuka_Copy = True
    Case Else
        'SQL_NG
        afInsertMasterFuka_Copy = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertMasterUriageKubun_Copy(byval vTargetTable, byVal vIdx)
'************************************************************************
'*  関数名      : afInsertMasterUriageKubun_Copy()
'*  機能概要    : M_売上区分をWM_売上区分から作成する
'*  引数        : vTargetTable…1：無印、2：2
'*              : byVal vIdx：画面行数（0～）
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertMasterUriageKubun_Copy = False
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    If vTargetTable = 2 Then
        xSql = xSql & "INSERT INTO [M_売上区分2]( "
    Else
        xSql = xSql & "INSERT INTO [M_売上区分]( "
    End If
    xSql = xSql & "       [企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[売上区分CD] "
    xSql = xSql & "      ,[売上区分] "
    xSql = xSql & "      ,[支払項目名] "
    xSql = xSql & "      ,[POS区分] "
    xSql = xSql & "      ,[ﾁｹｯﾄCD] "
    xSql = xSql & "      ,[優先順位] "
    xSql = xSql & "      , ﾕｰｻﾞID "
    xSql = xSql & "      , 更新日付 "
    xSql = xSql & ") "
    xSql = xSql & "SELECT  "
    xSql = xSql & "       ? AS [企業CD] "
    xSql = xSql & "      ,? AS [店舗CD] "
    Call xParameterList.AddNumeric(aparrCommitKigyoCd(vIdx), 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aparrCommitTenpoCd(vIdx), 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "      ,[売上区分CD] "
    xSql = xSql & "      ,[売上区分] "
    xSql = xSql & "      ,[支払項目名] "
    xSql = xSql & "      ,[POS区分] "
    xSql = xSql & "      ,[ﾁｹｯﾄCD] "
    xSql = xSql & "      ,[優先順位] "
    xSql = xSql & "      , ? AS ﾕｰｻﾞID "
    xSql = xSql & "      , ? AS 更新日付 "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付
    If vTargetTable = 2 Then
        xSql = xSql & "  FROM [M_売上区分2] WITH(NOLOCK) "
    Else
        xSql = xSql & "  FROM [M_売上区分] WITH(NOLOCK) "
    End If
    xSql = xSql & " WHERE  "
    xSql = xSql & "       [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertMasterUriageKubun_Copy(openPopupCopyAtOneTimeLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertMasterUriageKubun_Copy = True
    Case Else
        'SQL_NG
        afInsertMasterUriageKubun_Copy = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function


Function afInsertMasterUriageRenkei_Copy(byVal vIdx)
'************************************************************************
'*  関数名      : afInsertMasterUriageRenkei_Copy()
'*  機能概要    : M_売上区分連携をWM_売上区分連携から作成する
'*  引数        : byVal vIdx：画面行数（0～）
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertMasterUriageRenkei_Copy = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [M_売上区分連携]( "
    xSql = xSql & "       [企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[売上区分CD] "
    xSql = xSql & "      ,[POS種別] "
    xSql = xSql & "      ,[外部システム売上コード] "
    xSql = xSql & "      , ﾕｰｻﾞID "
    xSql = xSql & "      , 更新日付 "
    xSql = xSql & ") "
    xSql = xSql & "SELECT  "
    xSql = xSql & "       ? AS [企業CD] "
    xSql = xSql & "      ,? AS [店舗CD] "
    Call xParameterList.AddNumeric(aparrCommitKigyoCd(vIdx), 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aparrCommitTenpoCd(vIdx), 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "      ,[売上区分CD] "
    xSql = xSql & "      ,[POS種別] "
    xSql = xSql & "      ,[外部システム売上コード] "
    xSql = xSql & "      , ? AS ﾕｰｻﾞID "
    xSql = xSql & "      , ? AS 更新日付 "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付
    xSql = xSql & "  FROM [M_売上区分連携] WITH(NOLOCK) "
    xSql = xSql & " WHERE  "
    xSql = xSql & "       [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertMasterUriageRenkei_Copy(openPopupCopyAtOneTimeLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertMasterUriageRenkei_Copy = True
    Case Else
        'SQL_NG
        afInsertMasterUriageRenkei_Copy = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function


Function afInsertMasterNebikiKubun_Copy(byval vTargetTable, byVal vIdx)
'************************************************************************
'*  関数名      : afInsertMasterNebikiKubun_Copy()
'*  機能概要    : M_値引区分をM_値引区分から作成する
'*  引数        : vTargetTable…1：無印、2：2
'*              : byVal vIdx：画面行数（0～）
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertMasterNebikiKubun_Copy = False
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    If vTargetTable = 2 Then
        xSql = xSql & "INSERT INTO [M_値引区分2]( "
    Else
        xSql = xSql & "INSERT INTO [M_値引区分]( "
    End If
    xSql = xSql & "       [企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[値引区分CD] "
    xSql = xSql & "      ,[値引区分] "
    xSql = xSql & "      ,[項目名] "
    xSql = xSql & "      ,[POS区分] "
    xSql = xSql & "      ,[ﾁｹｯﾄCD] "
    xSql = xSql & "      ,[優先順位] "
    xSql = xSql & "      , ﾕｰｻﾞID "
    xSql = xSql & "      , 更新日付 "
    xSql = xSql & ") "
    xSql = xSql & "SELECT  "
    xSql = xSql & "       ? AS [企業CD] "
    xSql = xSql & "      ,? AS [店舗CD] "
    Call xParameterList.AddNumeric(aparrCommitKigyoCd(vIdx), 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aparrCommitTenpoCd(vIdx), 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "      ,[値引区分CD] "
    xSql = xSql & "      ,[値引区分] "
    xSql = xSql & "      ,[項目名] "
    xSql = xSql & "      ,[POS区分] "
    xSql = xSql & "      ,[ﾁｹｯﾄCD] "
    xSql = xSql & "      ,[優先順位] "
    xSql = xSql & "      , ? AS ﾕｰｻﾞID "
    xSql = xSql & "      , ? AS 更新日付 "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付
    If vTargetTable = 2 Then
        xSql = xSql & "  FROM [M_値引区分2] WITH(NOLOCK) "
    Else
        xSql = xSql & "  FROM [M_値引区分] WITH(NOLOCK) "
    End If
    xSql = xSql & " WHERE  "
    xSql = xSql & "       [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertMasterNebikiKubun_Copy(openPopupCopyAtOneTimeLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertMasterNebikiKubun_Copy = True
    Case Else
        'SQL_NG
        afInsertMasterNebikiKubun_Copy = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function


Function afInsertMasterNebikiRenkei_Copy(byVal vIdx)
'************************************************************************
'*  関数名      : afInsertMasterNebikiRenkei_Copy()
'*  機能概要    : M_値引区分連携をM_値引区分連携から作成する
'*  引数        : byVal vIdx：画面行数（0～）
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertMasterNebikiRenkei_Copy = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [M_値引区分連携]( "
    xSql = xSql & "       [企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[値引区分CD] "
    xSql = xSql & "      ,[外部システム値引コード] "
    xSql = xSql & "      , ﾕｰｻﾞID "
    xSql = xSql & "      , 更新日付 "
    xSql = xSql & ") "
    xSql = xSql & "SELECT  "
    xSql = xSql & "       ? AS [企業CD] "
    xSql = xSql & "      ,? AS [店舗CD] "
    Call xParameterList.AddNumeric(aparrCommitKigyoCd(vIdx), 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aparrCommitTenpoCd(vIdx), 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "      ,[値引区分CD] "
    xSql = xSql & "      ,[外部システム値引コード] "
    xSql = xSql & "      , ? AS ﾕｰｻﾞID "
    xSql = xSql & "      , ? AS 更新日付 "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付
    xSql = xSql & "  FROM [M_値引区分連携] WITH(NOLOCK) "
    xSql = xSql & " WHERE  "
    xSql = xSql & "       [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertMasterNebikiRenkei_Copy(openPopupCopyAtOneTimeLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertMasterNebikiRenkei_Copy = True
    Case Else
        'SQL_NG
        afInsertMasterNebikiRenkei_Copy = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function

Function afInsertMasterTaxType_Copy(byVal vIdx)
'************************************************************************
'*  関数名      : afInsertMasterTaxType_Copy
'*  機能概要    : M_売上ﾃﾞｰﾀ取込_税種類設定へINSERT
'*  引数        : byVal vIdx：画面行数（0～）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertMasterTaxType_Copy = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " INSERT INTO M_売上ﾃﾞｰﾀ取込_税種類設定 ("
    xSql = xSql & "   企業CD"
    xSql = xSql & "   , 店舗CD"
    xSql = xSql & "   , POS種別"
    xSql = xSql & "   , 税種類CD"
    xSql = xSql & "   , 税種類名称"
    xSql = xSql & "   , 消費税区分"
    xSql = xSql & "   , 消費税率区分"
    xSql = xSql & "   , 新消費税区分"
    xSql = xSql & "   , 新消費税率区分"
    xSql = xSql & "   , ﾕｰｻﾞID"
    xSql = xSql & "   , 更新日付"
    xSql = xSql & " )"
    xSql = xSql & " SELECT "
    xSql = xSql & "   ? AS 企業CD"
    xSql = xSql & "   , ? AS 店舗CD"
    Call xParameterList.AddNumeric(aparrCommitKigyoCd(vIdx), 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aparrCommitTenpoCd(vIdx), 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "   , POS種別"
    xSql = xSql & "   , 税種類CD"
    xSql = xSql & "   , 税種類名称"
    xSql = xSql & "   , 消費税区分"
    xSql = xSql & "   , 消費税率区分"
    xSql = xSql & "   , 新消費税区分"
    xSql = xSql & "   , 新消費税率区分"
    xSql = xSql & "   , ? AS ﾕｰｻﾞID"
    xSql = xSql & "   , ? AS 更新日付"
    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付
    xSql = xSql & " FROM M_売上ﾃﾞｰﾀ取込_税種類設定 WITH(NOLOCK)"
    xSql = xSql & " WHERE"
    xSql = xSql & "   企業CD = ?"
    xSql = xSql & "   AND 店舗CD = ?"
    xSql = xSql & "   AND POS種別 = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertMasterTaxType_Copy(openPopupCopyAtOneTimeLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertMasterTaxType_Copy = True
    Case Else
        'SQL_NG
        afInsertMasterTaxType_Copy = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertMasterFtpKanri_ByKigyo_Copy()
'************************************************************************
'*  関数名      : afInsertMasterFtpKanri_ByKigyo_Copy()
'*  機能概要    : FTPの接続情報マスタへのINSERT（企業単位）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx

    Dim xlngSotsuStatus

    afInsertMasterFtpKanri_ByKigyo_Copy = False

    '疎通状態の確認（すでに同じID、パスワード、フォルダがあれば疎通OK）、結果によりINSERT先を保留か否か変更
    '企業単位FTPの設定のため、第2引数（店舗）は個別の店舗CDではなく「0」を渡す
    xlngSotsuStatus = afCheckSotsuStatusByPath_FTP(aparrCommitKigyoCd(0), 0, aplngKeiroCd)

    '1件でも疎通NGがあるか確認
    If (aplngResultSotsu = 1) Then
        aplngResultSotsu = xlngSotsuStatus 
    End If

    afInsertMasterFtpKanri_ByKigyo_Copy = True

End Function


Function afCheckMasterFtpKanri_CopyTo(byVal vIdx)
'************************************************************************
'*  関数名      : afCheckMasterFtpKanri_CopyTo()
'*  機能概要    : 複写先のFTP設定有無確認
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx

    Dim xlngSotsuStatus

    afCheckMasterFtpKanri_CopyTo = False

    '疎通状態の確認（すでに同じID、パスワード、フォルダがあれば疎通OK）、結果によりINSERT先を保留か否か変更
    xlngSotsuStatus = afCheckSotsuStatusByPath_FTP(aparrCommitKigyoCd(vIdx), aparrCommitTenpoCd(vIdx), aplngKeiroCd)

    '1件でも疎通NGがあるか確認
    If (aplngResultSotsu = 1) Then
        aplngResultSotsu = xlngSotsuStatus 
    End If

    afCheckMasterFtpKanri_CopyTo = True

End Function



Function afCheckMasterExistDejiFtpData()
'************************************************************************
'*  関数名      : afCheckMasterExistDejiFtpData()
'*  機能概要    : デジジャパンのFTP接続設定有無確認
'*  引数        : 無し
'*  戻り値      : 0:データ無し、1:データあり
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afCheckMasterExistDejiFtpData = 0

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT TOP 1 * "
    xSql = xSql & "FROM MNT_FTP接続管理 WITH(NOLOCK) "
    xSql = xSql & "WHERE 企業CD   = ? "
    xSql = xSql & "  AND 店舗CD   = 0 "
    xSql = xSql & "  AND 経路CD   = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)              '企業CD  , numeric(8, 0)
    Call xParameterList.AddNumeric(aplngKeiroCd, 3, 0)              '経路CD  , numeric(3, 0)

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afCheckMasterExistDejiFtpData(openPopupCopyAtOneTimeLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afCheckMasterExistDejiFtpData = 1
    Case SQL_DATA_NONE
        afCheckMasterExistDejiFtpData = 0
    Case Else
        'SQL_NG
        If apMaster.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing


End Function

Function afCheckSotsuStatusByPath_FTP(byVal vlngKigyoCd, byVal vlngTenpoCd, byVal vlngKeiroCd)
'************************************************************************
'*  関数名      : afCheckSotsuStatusByPath_FTP()
'*  機能概要    : FTPの疎通データ有無確認
'*  引数        : vlngKigyoCd: 複写先の企業CD
'*              : vlngTenpoCd: 複写先の店舗CD
'*              : vlngKeiroCd: 複写先の経路CD（複写元も同じ）
'*  戻り値      : 0:データ無し、1:データあり、2：対象パス無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afCheckSotsuStatusByPath_FTP = 0

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT TOP 1 * "
    xSql = xSql & "FROM MNT_FTP接続管理 WITH(NOLOCK) "
    xSql = xSql & "WHERE 企業CD = ? "
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)           '企業CD, numeric(8, 0)
    xSql = xSql & "  AND 店舗CD = ? "
    Call xParameterList.AddNumeric(vlngTenpoCd, 4, 0)           '店舗CD, numeric(4, 0)
    xSql = xSql & "  AND 経路CD = ? "
    Call xParameterList.AddNumeric(vlngKeiroCd, 3, 0)           '経路CD, numeric(3, 0)
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afCheckSotsuStatusByPath_FTP(openPopupCopyAtOneTimeLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afCheckSotsuStatusByPath_FTP = 1
    Case SQL_DATA_NONE
        afCheckSotsuStatusByPath_FTP = 0
    Case Else
        'SQL_NG
        If apMaster.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

End Function


Function afCheckMasterAirTriq_CopyTo(byVal vIdx)
'************************************************************************
'*  関数名      : afCheckMasterAirTriq_CopyTo()
'*  機能概要    : 複写先のAirTriq設定の有無確認
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    Dim xKetaOne

    afCheckMasterAirTriq_CopyTo = False
    xKetaOne = afGetMinimumCountGroup()
    If xKetaOne = 0 Then
        Exit Function
    End If

    Set xParameterList = New ParameterList

    'ループ（１週目がLOCALDATA、２週目がMASTER）
    For xIdx = 1 To 2
        xParameterList.Clear()

        'SQL文
        xSql = ""
        xSql = xSql & "SELECT TOP 1 * FROM [Z_AirTriq管理対象] WITH(NOLOCK) "
        xSql = xSql & "  WHERE "
        xSql = xSql & "    [企業CD] = ? "
        xSql = xSql & "    AND [店舗CD] = ? "
        Call xParameterList.AddNumeric(aparrCommitKigyoCd(vIdx), 8, 0)      '企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(aparrCommitTenpoCd(vIdx), 4, 0)      '店舗CD, numeric(4, 0)
        xSql = xSql & "    AND [AirTriqﾃﾞｨﾚｸﾄﾘﾊﾟｽ] = ? "
        xSql = xSql & "    AND [Aspitﾃﾞｨﾚｸﾄﾘﾊﾟｽ] = ?  "
        xSql = xSql & "    AND [ﾕｰｻﾞID] = ? "
        xSql = xSql & "    AND [ﾊﾟｽﾜｰﾄﾞ] = ? "
        '全店設定の一括複写は無いので、ファイルパスの「店舗＝0」の考慮は不要
        If xIdx = 1 Then
            Call xParameterList.AddVarchar(P_CON_AIRTRIQ_SERVERPATH_LOCALDATA & cStr(aparrCommitKigyoCd(vIdx)) & "/" & cStr(aparrCommitTenpoCd(vIdx)), 50)
            Call xParameterList.AddVarchar(P_CON_AIRTRIQ_LOCALPATH_LOCALDATA  & cStr(aparrCommitKigyoCd(vIdx)) & "\" & cStr(aparrCommitTenpoCd(vIdx)), 50)
            Call xParameterList.AddVarchar(P_CON_AIRTRIQ_USERID_LOCALDATA  , 20)
            Call xParameterList.AddVarchar(P_CON_AIRTRIQ_PASSWORD_LOCALDATA, 8)
        Else
            Call xParameterList.AddVarchar(P_CON_AIRTRIQ_SERVERPATH_MASTER & cStr(aparrCommitKigyoCd(vIdx)) & "/" & cStr(aparrCommitTenpoCd(vIdx)), 50)
            Call xParameterList.AddVarchar(P_CON_AIRTRIQ_LOCALPATH_MASTER  & cStr(aparrCommitKigyoCd(vIdx)) & "\" & cStr(aparrCommitTenpoCd(vIdx)), 50)
            Call xParameterList.AddVarchar(P_CON_AIRTRIQ_USERID_MASTER  , 20)
            Call xParameterList.AddVarchar(P_CON_AIRTRIQ_PASSWORD_MASTER, 8)
        End If

        Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afCheckMasterAirTriq_CopyTo(openPopupCopyAtOneTimeLayer.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            afCheckMasterAirTriq_CopyTo = True
        Case SQL_DATA_NONE
            afCheckMasterAirTriq_CopyTo = True
            '設定済みﾃﾞｰﾀが無い場合は、疎通NGセット（画面表示用ﾌﾗｸﾞ）
            aplngResultSotsu = 0
        Case Else
            'SQL_NG
            afCheckMasterAirTriq_CopyTo = False
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
        End Select

    Next
    
    Set xParameterList = Nothing

End Function



Function afMakefolderJounalize_Copy()
'************************************************************************
'*  関数名      : afMakefolderJounalize_Copy()
'*  機能概要    : MKDIRの振り分け処理（複写レイヤ）
'*  引数        : 無し
'*  戻り値      : true：正常時、false：エラー時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xlngKigyoCd_Swap
    Dim xlngTenpoCd_Swap
    Dim xIdx
    
    afMakefolderJounalize_Copy = false
    Call csOutputLogDebug("afMakefolderJounalize_Copy(openPopupCopyAtOneTimeLayer.asp)", "MKDIR処理（一括複写）開始", agblnDebugMode)

    'コピー元情報を「aplng」にもっているので、一旦退避
    xlngKigyoCd_Swap = aplngKigyoCd
    xlngTenpoCd_Swap = aplngTenpoCd

    For xIdx = 0 To aplngListRowCount - 1
        If cLng(aparrCommitTargetOnOff(xIdx)) = 1  Then    '対象チェックON時のみ削除処理（存在無しでも過去データで手修正によるデータ残存可能性）
            aplngKigyoCd    = aparrCommitKigyoCd(xIdx)
            aplngTenpoCd    = aparrCommitTenpoCd(xIdx)
            apstrTanmatsuNo = aparrCommitTanmatsuNo(xIdx)
            aplngPosType    = cLng(apTargetInformation.RecordTbl(P_CON_TARGET_IDX_POSTYPE, 0))
            aplngKeiroCd    = cLng(apTargetInformation.RecordTbl(P_CON_TARGET_IDX_KEIROCD, 0))
            '経路の情報はとっておく
            If Not afGetSelectedKeiro() Then
                aplngKigyoCd = xlngKigyoCd_Swap
                aplngTenpoCd = xlngTenpoCd_Swap
                Exit Function
            End If
            If Not afMakefolderJounalize() Then
                aplngKigyoCd = xlngKigyoCd_Swap
                aplngTenpoCd = xlngTenpoCd_Swap
                Exit Function
            End If
        End If
    Next
    aplngKigyoCd = xlngKigyoCd_Swap
    aplngTenpoCd = xlngTenpoCd_Swap

    Call csOutputLogDebug("afMakefolderJounalize_Copy(openPopupCopyAtOneTimeLayer.asp)", "MKDIR処理（一括複写）終了", agblnDebugMode)
    afMakefolderJounalize_Copy = true
End Function

Function afGetSokuhouTorikomiFlg()
'************************************************************************
'*  関数名      : afGetSokuhouTorikomiFlg
'*  機能概要    : M_売上ﾃﾞｰﾀ取込管理の売上速報取込ﾌﾗｸﾞを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 複写登録時の速報フォルダ作成の判断を行うため、複写元の速報取込ﾌﾗｸﾞを取得
'*              : M_売上データ取込管理に登録しないPOSの場合は速報取込ﾌﾗｸﾞ：Falseとする
'*              : 全店準拠の場合は速報取込ﾌﾗｸﾞ：Falseとする
'*  更新履歴    : Rev 17.5.11  No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'*              : Rev 17.7.12  [M_売上データ取込管理]に登録しないPOS種別のデータを複写した際の不具合対応 by 吉村み
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    
    afGetSokuhouTorikomiFlg = False
    
    'M_売上データ取込管理に登録しないPOSの場合は速報取込ﾌﾗｸﾞ：Falseとする
    Select Case aplngPosType
    Case P_CON_POSTYPE_CXD,P_CON_POSTYPE_SHARP,P_CON_POSTYPE_FOODADDRESS,P_CON_POSTYPE_NECF1OLD
        apblnUriageSokuhouTorikomiFlg = False
        afGetSokuhouTorikomiFlg = True
        Exit Function
    End Select

    '全店準拠の場合は速報取込ﾌﾗｸﾞ：Falseとする
    If aplngZentenFollowTenpo = P_CON_STATUS_FOLLOW_ZENTEN Then
        apblnUriageSokuhouTorikomiFlg = False
        afGetSokuhouTorikomiFlg = True
        Exit Function
    End If

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " [売上速報取込ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_売上ﾃﾞｰﾀ取込管理] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    xSql = xSql & " AND [POS種別] = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetSokuhouTorikomiFlg(openPopupCopyAtOneTimeLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '速報フォルダ作成のとき速報を取り込む店舗か判断するためのフラグをセット
        If xDBResult.RecordTbl(0,0) = "1" Then
            apblnUriageSokuhouTorikomiFlg = True
        Else
            apblnUriageSokuhouTorikomiFlg = False
        End If
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NG
        Call csOutputSqlLogError_Param("afGetSokuhouTorikomiFlg(openPopupCopyAtOneTimeLayer.asp):SQL_DATA_NONE", xSql, xParameterList)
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
    Set xParameterList = Nothing
    
    afGetSokuhouTorikomiFlg = True
    
End Function

Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する（親処理）
'*  引数        : 無し
'*  備考            : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************

    '起動処理モードにより取得情報変更
    Select Case aplngSyoriMode
        Case P_CON_COPY_SYORIMODE_NORMAL
            Call asCreateHtml_TableBase()
            Call asCreateHtml_TableCopyToCondition()

            Call csIncludeKigyoSelectHeader_Param("idUsableKigyoCopyLayer", agblnDebugMode)
            Call csIncludeKigyoSearchHeader_Param(True, agblnDebugMode)

            '検索結果出力用のdivを設定
            %>
            <div id="divsearchResult_Copy">
            <%
            Call asCreateHtml_Hidden()
            %>
            </div>
            <%

        Case P_CON_COPY_SYORIMODE_SEARCH
            '「divsearchResult_Copy」はすでにおいているので、その中身のみ更新
            If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
                Call asCreateHtml_TableCopyToList()
            End If    
            Call asCreateHtml_Hidden()
        Case P_CON_COPY_SYORIMODE_COMMIT
            '「divsearchResult_Copy」はすでにおいているので、その中身のみ更新
            Call asCreateHtml_Hidden()
    
    End Select

End Sub

Sub asCreateHtml_TableBase()
'************************************************************************
'*  関数名      : asCreateHtml_TableBase()
'*  機能概要    : コピー元情報表示
'*  引数        : 無し
'*  備考            : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xWidth

    xWidth = 823
    If (aplngPosType = P_CON_POSTYPE_AIRREG ) Then
        xWidth = 1200
    End If

%>
<div class="clearfix">


    <div class="center" style="margin : 5px;">
        <table class="tbl_radius tbl_shadow tbl_border" style="width:<%= xWidth %>px">
            <tr>
                <td class="cell_header cell_center" colspan="4">
                    複写元情報
                </td>
            </tr>
            <tr>
                <td class="cell_header" style="width:120px">
                    POSメーカー
                </td>
                <td class="cell_field" style="width:280px">
                    <% cwStr(apTargetInformation.RecordTbl(P_CON_TARGET_IDX_MAKERNAME, 0)) %>
                </td>
                <td class="cell_header" style="width:120px">
                    フォーマット
                </td>
                <td class="cell_field" style="width:280px">
                    <% cwStr(apTargetInformation.RecordTbl(P_CON_TARGET_IDX_FORMATNAME, 0)) %>
                </td>
            </tr>
            <tr>
                <td class="cell_header">
                    データ取得ルート
                </td>
                <td class="cell_field">
                    <% cwStr(apTargetInformation.RecordTbl(P_CON_TARGET_IDX_KEIRONAME, 0)) %>
                </td>
                <td class="cell_header">
                    機種名
                </td>
                <td class="cell_field">
                    <% cwStr(apTargetInformation.RecordTbl(P_CON_TARGET_IDX_POSNAME, 0)) %>
                </td>
            </tr>
            <tr>
                <td class="cell_header">
                    企業名
                </td>
                <td class="cell_field">
                    <% cwStr(apTargetInformation.RecordTbl(P_CON_TARGET_IDX_KIGYONAME, 0)) %>
                </td>
                <td class="cell_header">
                    店舗名
                </td>
                <td class="cell_field">
                    <% cwStr(apTargetInformation.RecordTbl(P_CON_TARGET_IDX_TENPONAME, 0)) %>
                </td>
            </tr>

        </table>
    </div>
</div>
<br />

<%
End Sub


Sub asCreateHtml_TableCopyToCondition()
'************************************************************************
'*  関数名      : asCreateHtml_TableCopyToCondition()
'*  機能概要    : コピー先情報検索条件入力部
'*  引数        : 無し
'*  備考            : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*  更新履歴    : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    
    Dim xlngSetKigyoCd
    Dim xlngKigyoLabelFlag
    Dim xstrComment
    Dim xWidth

    If aplngSearchKigyoCd = 0 Then
        xlngSetKigyoCd = aplngKigyoCd
    Else
        xlngSetKigyoCd = aplngSearchKigyoCd
    End If

    If cLng(apTargetInformation.RecordTbl(P_CON_TARGET_IDX_POSKIGYOUSE, 0)) = 1 Then
        xlngKigyoLabelFlag = 1
        xstrComment = "※指定のフォーマットでは同一企業内でのみ複写可能です"
    ElseIf cLng(apTargetInformation.RecordTbl(P_CON_TARGET_IDX_KEIRO_PUTGET, 0))  = P_CON_PUTGETTYPE_GET And _
           cLng(apTargetInformation.RecordTbl(P_CON_TARGET_IDX_KEIRO_TSUSHIN, 0)) = P_CON_TSUSHIN_FTP And _
           cLng(apTargetInformation.RecordTbl(P_CON_TARGET_IDX_KEIRO_CONFIG, 0))  = P_CON_CONFIG_BY_KIGYO Then
        xlngKigyoLabelFlag = 1
        xstrComment = "※指定のフォーマット・データ取得ルートでは、同一企業内でのみ複写可能です"
    ElseIf cLng(apTargetInformation.RecordTbl(P_CON_TARGET_IDX_STATUS, 0))  = P_CON_STATUS_FOLLOW_ZENTEN Then
        xlngKigyoLabelFlag = 1
        xstrComment = "※全店準拠のデータは、同一企業内でのみ複写可能です"
    Else
        xlngKigyoLabelFlag = 0
        xstrComment = "※複写元と異なる企業を選択した場合、売上区分と値引区分と税種類は複写しません"
    End If

    xWidth = 800
    If (aplngPosType = P_CON_POSTYPE_AIRREG ) Then
        xWidth = 1175
    End If

%>
<div class="clearfix">
    <div class="divKensakuJyoken center" style="margin : 5px;">
        <table class="tbl_radius tbl_shadow tbl_border" style="width:<%= xWidth %>px">
            <tr>
                <td class="cell_header cell_center" colspan="2">
                    複写先絞り込み検索
                </td>
            </tr>
            <% If xlngKigyoLabelFlag = 0 Then %>
            <tr style="height:50px">
                <td class="cell_header_search KigyoSearchAreaOpenerSecond" style="width:150px" id="idTdUsableKigyoCopyLayer">
                    企業名
                    <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TM) %>" width="40px" height="20px" style="vertical-align: middle;">
			        <input type="hidden" aspitignore="true" class="Id_SelectBox" value="idUsableKigyoCopyLayer" />
			        <input type="hidden" aspitignore="true" class="LayerTop"  value="" />
			        <input type="hidden" aspitignore="true" class="LayerLeft" value="350px" />
                </td>
                <td class="cell_field">

			        <select id="idUsableKigyoCopyLayer" class="sel_100per" size="1" style="margin-bottom:5px">
			        </select>
			        <input type="hidden" aspitignore="true" id="idUsableKigyoCopyLayer_FlagNoSelect"  value="0">
			        <input type="hidden" aspitignore="true" id="idUsableKigyoCopyLayer_NoSelectLabelType"  value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_DEFAULT) %>">
			        <input type="hidden" aspitignore="true" id="idUsableKigyoCopyLayer_InitValue"  value="<% cwStr(xlngSetKigyoCd) %>">
                    <input type="hidden" aspitignore="true" id="idUsableKigyoCopyLayer_ValueType"     value="<% cwStr(G_CON_KIGYO_SELECT_VALUE_TYPE_CODE) %>">
                    <input type="hidden" aspitignore="true" id="idUsableKigyoCopyLayer_DataFilterKubun"  value="<% cwStr(G_CON_KIGYO_DATA_FILTER_NONE) %>">
                    <span><% cwStr(xstrComment) %></span>
                </td>
            </tr>
            <% Else %>
            <tr style="height:40px">
                <td class="cell_header" style="width:150px" id="idTdUsableKigyoCopyLayer">
                    企業名
               </td>
                <td class="cell_field">
                    <span id="lblTargetKigyoCd"><% cwStr(apTargetInformation.RecordTbl(P_CON_TARGET_IDX_KIGYONAME, 0)) %></span>
                    <br />
                    <span><% cwStr(xstrComment) %></span>
                    <input type="hidden" id="idUsableKigyoCopyLayer" value="<% cwStr(xlngSetKigyoCd) %>" />
                </td>
            </tr>
            <% End If %>
            <tr>
                <td class="cell_header">
                    店舗コード
               </td>
                <td class="cell_field">
                    <input type="text" id="idTenpoCdFrom" class="txtNum8" maxlength="4" value="" />
                    <textarea rows="3" cols="4" id="idTenpoCdMulti" style="width:62px;display:none;" ></textarea>
                    &nbsp～&nbsp
                    <input type="text" id="idTenpoCdTo" class="txtNum8" maxlength="4" value="" disabled />
                    &nbsp&nbsp
                    <input type="radio" name="nameTenpoChoices" id="idTenpoChoices_0" value="<% cwStr(P_CON_TENPO_CHOICES_SOLO) %>" checked />
                    <label for="idTenpoChoices_0">値指定</label> &nbsp
                    <input type="radio" name="nameTenpoChoices" id="idTenpoChoices_1" value="<% cwStr(P_CON_TENPO_CHOICES_MULTI) %>" />
                    <label for="idTenpoChoices_1">複数指定</label> &nbsp
                    <input type="radio" name="nameTenpoChoices" id="idTenpoChoices_2" value="<% cwStr(P_CON_TENPO_CHOICES_FORWARDMATCH) %>" />
                    <label for="idTenpoChoices_2">前方一致</label> &nbsp
                    <input type="radio" name="nameTenpoChoices" id="idTenpoChoices_3" value="<% cwStr(P_CON_TENPO_CHOICES_RANGE) %>" />
                    <label for="idTenpoChoices_3">範囲指定</label> &nbsp
                </td>
            </tr>
            <tr>
                <td class="cell_header">
                    店舗名
               </td>
                <td class="cell_field">
                    <input type="text" id="idTenpoName" value="" class="txt_100per" maxlength="50"/> 
                </td>
            </tr>
            <tr>
                <td class="cell_header">
                    検索範囲
               </td>
                <td class="cell_field">
                    <input type="radio" name="nameScope" id="idScope_0" value="<% cwStr(P_CON_SCOPE_NOT_EXISTING) %>" checked />
                    <label for="idScope_0">設定済み店舗を含まない</label> &nbsp&nbsp
                    <input type="radio" name="nameScope" id="idScope_1" value="<% cwStr(P_CON_SCOPE_INCLUDE_EXISTING) %>" />
                    <label for="idScope_1">設定済み店舗を含む</label>
                </td>
            </tr>
        </table>
        <br />
        <table style="width:<%= xWidth %>px">
            <tr>
                <td class="cell_right">
                    <img src="<% cwStr(G_CON_IMG_BTN_SUB_SEARCH) %>" id="imgBtnCopySearch" name="imgBtnCopySearch" class="img_button" >
                </td>
            </tr>
        </table>
    </div>
</div>
<br />

<%
End Sub


Sub asCreateHtml_TableCopyToList()
'************************************************************************
'*  関数名      : asCreateHtml_TableCopyToList()
'*  機能概要    : コピー先候補一覧
'*  引数        : 無し
'*  備考            : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xIdx
    Dim xWidth

    xWidth = 823
    If (aplngPosType = P_CON_POSTYPE_AIRREG ) Then
        xWidth = 1200
    End If

%>
<div class="clearfix">
    <div class="left" style="margin : 5px;">
        <table style="width:<%= xWidth %>px">
            <tr>
                <td class="cell_left" style="width:100px">
                    <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL) %>"        id="imgBtnAllSelect" name="imgBtnAllSelect" class="img_button" >
                </td>
                <td class="cell_left" style="width:100px">
                    <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL) %>" id="imgBtnAllCancel" name="imgBtnAllCancel" class="img_button" >
                </td>
                <td class="cell_center" style="width:250px">
                </td>
                <td class="cell_center" style="width:auto">
                    <img src="<% cwStr(G_CON_IMG_BTN_SUB_ADD) %>"               id="imgBtnAddPos"    name="imgBtnAddPos"    class="img_button" >
                </td>
                <td class="cell_right" style="width:100px">
                    <img src="<% cwStr(G_CON_IMG_BTN_COPY_EXEC) %>" id="imgBtnCommit_top" name="imgBtnCommit" class="img_button" >
                </td>
            </tr>
        </table>
        <table class="tbl_radius tbl_shadow tbl_border" style="width:<%= xWidth %>px">
            <% 'テーブルヘッダ部' 
            Call asCreateHtml_TableCopyToList_Header()
            %>

            <% 'テーブル明細部' 
            For xIdx = 0 To apobjListResult.RecordCnt - 1
                Call asCreateHtml_TableCopyToList_Data(xIdx)
            Next    
            %>
        </table>
        <br />
        <div style="width:<%= xWidth %>px;text-align:right">
            <img src="<% cwStr(G_CON_IMG_BTN_COPY_EXEC) %>" id="imgBtnCommit_bottom" name="imgBtnCommit" class="img_button" >
        </div>
    </div>
</div>
<br />
<%
End Sub

Sub asCreateHtml_TableCopyToList_Header()
'************************************************************************
'*  関数名      : asCreateHtml_TableCopyToList_Header()
'*  機能概要    : 検索結果出力（ヘッダ部）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xlngColspan
    Dim xstrLabelTitle

    '端末番号/POS店舗CDを使用する場合は１つ増やす
    If (cLng(apTargetInformation.RecordTbl(P_CON_TARGET_IDX_POSTENPOUSE, 0)) = 1) Then
        xlngColspan = 6

        Select Case  aplngPosType
        Case P_CON_POSTYPE_SHARP,P_CON_POSTYPE_FOODADDRESS
            xstrLabelTitle      = "端末番号指定"
        Case P_CON_POSTYPE_SUMAREG
            xstrLabelTitle      = "スマレジ店舗ID指定"
        Case P_CON_POSTYPE_AIRREG
            xstrLabelTitle      = "AirレジAPIトークンID指定"
            xlngColspan = xlngColspan + 1
        Case Else
            xstrLabelTitle      = "POS店舗コード指定"
        End Select
    Else
        xlngColspan = 5
    End If


%>
    <tr>
        <td class="cell_header cell_center" colspan="<% cwStr(xlngColspan) %>">
            複写先選択
        </td>
    </tr>
    <tr>
        <td class="cell_header cell_center">
            選択
        </td>
        <td class="cell_header cell_center">
            店舗コード
        </td>
        <td class="cell_header cell_center">
            店舗名
        </td>
        <% If (aplngPosType = P_CON_POSTYPE_AIRREG) Then %>
        <td class="cell_header cell_center">
            AirレジAPIキー指定
        </td>
        <% End If %>
        <% If (cLng(apTargetInformation.RecordTbl(P_CON_TARGET_IDX_POSTENPOUSE, 0)) = 1) Then %>
        <td class="cell_header cell_center">
            <% cwStr(xstrLabelTitle) %>
        </td>
        <% End If %>
        <td class="cell_header cell_center">
            機種再選択
        </td>
        <td class="cell_header cell_center">
            設定状況
        </td>

    </tr>
<%
End Sub


Sub asCreateHtml_TableCopyToList_Data(byVal vIdx)
'************************************************************************
'*  関数名      : asCreateHtml_TableCopyToList_Header()
'*  機能概要    : 検索結果出力（ヘッダ部）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Const IDX_COPY_TO_KIGYOCD         = 0
    Const IDX_COPY_TO_KIGYONAME       = 1
    Const IDX_COPY_TO_TENPOCD         = 2
    Const IDX_COPY_TO_TENPONAME       = 3
    Const IDX_COPY_TO_TENPONAME_KANA  = 4
    Const IDX_COPY_TO_EXISTS          = 5
    Const IDX_COPY_TO_TANMATSU_NO     = 6
    Const IDX_COPY_TO_POSTYPE         = 7
    Const IDX_COPY_TO_KEIROCD         = 8
    Const IDX_COPY_TO_POSKIGYOCD      = 9
    
    Dim xIdx
    Dim xstrSetteiJyokyo
    Dim xstrTanmatsuNo
    Dim xlngTanmatsuNoCannotUse
    Dim xstrPosKigyoCd
    Dim xlngPosKigyoCdCannotUse

    Dim xstrTextMaxLength
    Dim xstrClassName_Text
    Dim xColWidth

    If cLng(apobjListResult.RecordTbl(IDX_COPY_TO_EXISTS, vIdx)) = 0 Then
        '管理側、付加側いずれにも設定が無い場合は「未設定」扱い
        xstrSetteiJyokyo = "未設定"
    Else
        xstrSetteiJyokyo = "設定済み"
    End If

    xColWidth = 130
    If (aplngPosType = P_CON_POSTYPE_AIRREG ) Then
        xColWidth = 250
        xstrPosKigyoCd = apobjListResult.RecordTbl(IDX_COPY_TO_POSKIGYOCD, vIdx)
        xstrTanmatsuNo = apobjListResult.RecordTbl(IDX_COPY_TO_TANMATSU_NO, vIdx)
        If xstrPosKigyoCd = "" Or xstrTanmatsuNo = "" Then
            xlngTanmatsuNoCannotUse = 1
        Else
            '最初からあるものは、自分のPOS企業CDと端末番号なので初期値分は使用可能
            xlngTanmatsuNoCannotUse = 0
        End If

    Else
        If (cLng(apTargetInformation.RecordTbl(P_CON_TARGET_IDX_POSTENPOUSE, 0)) = 1) Then
            xstrTanmatsuNo = apobjListResult.RecordTbl(IDX_COPY_TO_TANMATSU_NO, vIdx)
            If xstrTanmatsuNo = "" Then
                If aplngPosType = P_CON_POSTYPE_DEJIJAPAN Then
                    'デジジャパンは、端末番号無し（NULL）なら重複無し
                    xlngTanmatsuNoCannotUse = 0
                Else
                    xlngTanmatsuNoCannotUse = 1
                End If
            Else
                '端末番号が最初からあるものは、自分の端末番号なので初期値分は使用可能
                xlngTanmatsuNoCannotUse = 0
            End If
        End If
    End If

    Select Case aplngPosType
        Case P_CON_POSTYPE_CXD
            'M_ｼｽﾃﾑ連携企業変換を使用する場合
            xstrTextMaxLength   = "4"
            xstrClassName_Text  = "txtNum8"
        Case P_CON_POSTYPE_SHARP, P_CON_POSTYPE_FOODADDRESS
            'M_端末番号企業店舗変換を使用する場合
            xstrTextMaxLength   = "13"
            xstrClassName_Text  = "txtAlphabet txtNum15"
        Case P_CON_POSTYPE_SUMAREG 
            'M_売上ﾃﾞｰﾀ取込管理を使用する場合
            xstrTextMaxLength   = "9"
            xstrClassName_Text  = "txtNum9"
        Case P_CON_POSTYPE_AIRREG 
            'M_売上ﾃﾞｰﾀ取込管理を使用する場合
            xstrTextMaxLength   = "32"
            xstrClassName_Text  = "txtAlphabet txtAirToken"
        Case Else
            'M_売上ﾃﾞｰﾀ取込管理を使用する場合
            xstrTextMaxLength   = "4"
            xstrClassName_Text  = "txtNum8"
    End Select


%>
    <tr>
        <td class="cell_field cell_center" style="width:40px">
            <input type="checkbox" id="idCheckCopyTo_<% cwStr(vIdx) %>" value="1" />
            <input type="hidden" id="idHiddenKigyoCd_<% cwStr(vIdx) %>" value="<% cwStr(apobjListResult.RecordTbl(IDX_COPY_TO_KIGYOCD, vIdx)) %>" />
            <input type="hidden" id="idHiddenTenpoCd_<% cwStr(vIdx) %>" value="<% cwStr(apobjListResult.RecordTbl(IDX_COPY_TO_TENPOCD, vIdx)) %>" />
            <input type="hidden" id="idHiddenPosType_<% cwStr(vIdx) %>" value="<% cwStr(apobjListResult.RecordTbl(IDX_COPY_TO_POSTYPE, vIdx)) %>" />
            <input type="hidden" id="idHiddenKeiroCd_<% cwStr(vIdx) %>" value="<% cwStr(apobjListResult.RecordTbl(IDX_COPY_TO_KEIROCD, vIdx)) %>" />
        </td>
        <td class="cell_field cell_right" style="width:80px">
            <label><% cwStr(apobjListResult.RecordTbl(IDX_COPY_TO_TENPOCD, vIdx)) %></label>
        </td>
        <td class="cell_field cell_left" style="width:auto">
            <label><% cwStr(apobjListResult.RecordTbl(IDX_COPY_TO_TENPONAME, vIdx)) %></label>
        </td>
        <% If (aplngPosType = P_CON_POSTYPE_AIRREG) Then %>
        <td class="cell_field cell_center" style="width:130px">
            <input type="text" class="<% cwStr(xstrClassName_Text) %>" maxlength="13" id ="idTextPosKigyoCd_<% cwStr(vIdx) %>" value="<% cwStr(xstrPosKigyoCd) %>" onblur="asSetPosKigyoCdTanmatsuNoDuplicate(<% cwStr(vIdx) %>)" style="width:130px"/>
        </td>
        <% End If %>
        <% If (cLng(apTargetInformation.RecordTbl(P_CON_TARGET_IDX_POSTENPOUSE, 0)) = 1) Then %>
        <td class="cell_field cell_center" style="width:<%= xColWidth %>px">
            <input type="text" class="<% cwStr(xstrClassName_Text) %>" maxlength="<% cwStr(xstrTextMaxLength) %>" id ="idTextTanmatsuNo_<% cwStr(vIdx) %>" value="<% cwStr(xstrTanmatsuNo) %>" onblur="asSetPosKigyoCdTanmatsuNoDuplicate(<% cwStr(vIdx) %>)"/>
            <input type="hidden" id ="idhidTanmatsuNoCannotUse_<% cwStr(vIdx) %>" value="<% cwStr(xlngTanmatsuNoCannotUse) %>"/>
        </td>
        <% End If %>
        <td class="cell_field cell_center" style="width:auto">
            <div id="divSelectBoxPos_<% cwStr(vIdx) %>">
            <select id="idSelectPosRechoice_<% cwStr(vIdx) %>" class="sel_100per classSelectPosRechoice">
                <option value="" selected>変更なし</option>
                <% For xIdx = 0 To apUsablePosName.RecordCnt - 1 %>
                    <option value="<% cwStr(apUsablePosName.RecordTbl(P_CON_IDX_POSNAME_NAME, xIdx)) %>"><% cwStr(apUsablePosName.RecordTbl(P_CON_IDX_POSNAME_NAME, xIdx)) %></option>
                <% Next %>
            </select>
            </div>
        </td>
        <td class="cell_field cell_center" style="width:auto">
            <label><% cwStr(xstrSetteiJyokyo) %></label>
            <input type="hidden" id="idHiddenExists_<% cwStr(vIdx) %>" value="<% cwStr(apobjListResult.RecordTbl(IDX_COPY_TO_EXISTS, vIdx)) %>" />
        </td>

    </tr>

<%
End Sub


Sub asCreateHtml_Hidden()
'************************************************************************
'*  関数名      : asCreateHtml_Hidden()
'*  機能概要    : 処理結果出力（hidden部）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 18.7.6 No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'************************************************************************
    Call csOutputLogDebug("asCreateHtml_List(openPopupCopyAtOneTimeLayer.asp)", "asCreateHtml_Hidden START", agblnDebugMode)

    Dim xlngListRowCount
    xlngListRowCount = 0

    If aplngSyoriMode = P_CON_COPY_SYORIMODE_SEARCH Then
        xlngListRowCount = apobjListResult.RecordCnt
    End If
    
%>

<input type="hidden" id="idUpdateMode"      value="0" />

<input type="hidden" id="hidOpenPopupResultCopy"    value="<% cwStr(aplngResultCode) %>" />
<input type="hidden" id="strSourceId" />

<input type="hidden" id="idKigyoCdCopyFrom"  value="<% cwStr(aplngKigyoCd) %>" />
<input type="hidden" id="idTenpoCdCopyFrom"  value="<% cwStr(aplngTenpoCd) %>" />
<input type="hidden" id="idPosTypeCopyFrom"  value="<% cwStr(aplngPosType) %>" />
<input type="hidden" id="idPosKigyoCdFrom"   value="<% cwStr(aplngPosKigyoCd) %>" />
<input type="hidden" id="idMakerCdCopyFrom"  value="<% cwStr(aplngMakerCd) %>" />
<input type="hidden" id="idStatusCopyFrom"   value="<% cwStr(aplngZentenFollowTenpo) %>" />

<input type="hidden" id="idListRowCount" value="<% cwStr(xlngListRowCount) %>" />

<input type="hidden" id="idResultSotsu" value="<% cwStr(aplngResultSotsu) %>" />

<input type="hidden" id="PosNameCopyFrom" value="<% cwStr(apTargetInformation.RecordTbl(P_CON_TARGET_IDX_POSNAME, 0)) %>" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Call csOutputLogDebug("asCreateHtml_MeisaiSearch_TableHeader(openPopupCopyAtOneTimeLayer.asp)", "asCreateHtml_MeisaiSearch_TableHeader START", agblnDebugMode)
%>

<tr>
    <td class="cell_header cell_center" width="440px" nowrap>機種名</td>
    <td class="cell_header cell_center" width="50px" nowrap>表示順</td>
    <td class="cell_header cell_center" width="50px" nowrap>削除</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx            : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
<tr>
    <td class="cell_field cell_center" nowrap>
        <input type="text" id="idPosName_<% cwStr(vIdx) %>" class="txtAlphabet txt_100per" maxlength="50" value="<% cwStr(apUsablePosName.RecordTbl(P_CON_IDX_POSNAME_NAME, vIdx)) %>" />
    </td>
    <td class="cell_field cell_center" nowrap>
        <input type="text" id="idPosOrder_<% cwStr(vIdx) %>" class="txtNum4" maxlength="2" value="<% cwStr(apUsablePosName.RecordTbl(P_CON_IDX_POSNAME_HYOJIJYUN, vIdx)) %>" />
    </td>
    <td class="cell_field cell_center" nowrap>
        <input type="checkbox" id="idPosDelete_<% cwStr(vIdx) %>" value="<% cwStr(vIdx) %>"  />
    </td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidOpenPopupResultPos" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>

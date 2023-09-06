<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : 「在庫回転期間」検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************

Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xResultCode
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WTG_在庫照会_食材] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)   'サーバー名, varchar(20)
    'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function    
    End If

    xParameterList.Clear
    
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WTG_在庫照会_店舗部門] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)   'サーバー名, varchar(20)
    'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function    
    End If
    xParameterList.Clear
    
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WTG_在庫照会_実績] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)   'サーバー名, varchar(20)
    'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function    
    End If
    Set xParameterList = Nothing
    
    afDeleteWork_MeisaiSearch = True
    
End Function


Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果を各ワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ★ コピー先：afInsertWork_ZaikoTankaWorkData
'*              : ★ 以下の点以外、コピー先とロジックが変わらないこと！！
'*              :    ・ワーク登録先   ：WTG_在庫照会_店舗部門、WTG_在庫照会_食材、WTG_在庫照会_実績
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'***********************************************************************

    afInsertWork_MeisaiSearch = False

    '決算日＆月度ﾌﾗｸﾞを取得
    If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg, aplngSelKigyoCd)) Then
        Exit Function
    End If
    
    If apintShoriMode = P_CON_SHORI_MODE_ZAIKOKAITEN Then
        Call csGetGetudo(apdateKijun, apintKessanDay, apintGatsudoFlg, apstrGatsudoDateFrom)
        Call csGetGetudoDate(apstrGatsudoDateFrom, apintKessanDay, apintGatsudoFlg, apstrDateFromGatsudoFirstDate, apstrDateToGatsudoLastDay)
        
        apdateTargetDateFrom = apstrDateFromGatsudoFirstDate
        apdateTargetDateTo = apdateKijun
    End If

    Call csGetGetudo(apdateTargetDateFrom, apintKessanDay, apintGatsudoFlg, apstrGatsudoDateFrom)
    Call csGetGetudoDate(apstrGatsudoDateFrom, apintKessanDay, apintGatsudoFlg, apstrDateFromGatsudoFirstDate, apstrDateToGatsudoLastDay)

    apstrDateFromPreviousDate = FormatDateTime(DateAdd("d", -1, apdateTargetDateFrom))
    apstrDateToPreviousDate = FormatDateTime(DateAdd("d", -1, apdateTargetDateTo))

    apstrDateToGatsudoLastDay    = Right(apstrDateToGatsudoLastDay,2)
    apstrDateFromGatsudoFirstDay = Right(apstrDateFromGatsudoFirstDate,2)
    apstrKijunGatsudoFirstDate = apstrDateFromGatsudoFirstDate

    If Not afGetZaikoControlMaster(aplngSelKigyoCd) Then
        Exit Function
    End If
    'WTG_在庫照会_店舗部門に登録
    If Not afInsertWork_MeisaiSearch_TenpoBumon Then
        Exit Function
    End If

    'WTG_在庫照会_食材に登録
    If Not afInsertWork_MeisaiSearch_Shokuzai Then
        Exit Function
    End If

    'WTG_在庫照会_実績に登録
    If Not afInsertWork_MeisaiSearch_Jisseki Then
        Exit Function
    End If
    
    afInsertWork_MeisaiSearch = True
    
End Function


Function afInsertWork_MeisaiSearch_TenpoBumon()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch_TenpoBumon
'*  機能概要    : 検索結果をWTG_在庫照会_店舗部門に登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'***********************************************************************
    Dim xParameterList
    Dim xSql
    Dim xarrTenpoBumonTbl
    Dim xIdx
    Dim xTenpoBumonCnt1
    Dim xTenpoBumonCnt2
    Dim xSelChikuTbl
    Dim xSelGyotaiTbl
    Dim xSelTenpoTbl
    Dim xSelBumonTbl
    Dim xSelDaiChuBunruiTbl
    Dim xTemp
    Dim xTempTbl
    Dim xstrArrTemp
    Dim xResultCode
    afInsertWork_MeisaiSearch_TenpoBumon = False

    xarrTenpoBumonTbl = Split(apstrTargetTenpoBumonList, ",")

    Set xParameterList = New ParameterList

    If apintShoriMode = P_CON_SHORI_MODE_ZAIKOKAITEN Then
        '在庫回転期間検索実行時
 
         If apintKijunTenpo <> 0 Then
            xSql = ""
            xSql = xSql & " INSERT INTO [WTG_在庫照会_店舗部門] "
            xSql = xSql & "(  [SESSIONID]"
            xSql = xSql & ",  [作成日時]"
            xSql = xSql & ",  [サーバー名]"
            xSql = xSql & ",  [企業CD]"
            xSql = xSql & ",  [店舗CD]"
            xSql = xSql & ",  [店舗名称]"
            xSql = xSql & ",  [部門CD]"
            xSql = xSql & ",  [部門名称]"
            xSql = xSql & ",  [店舗区分]"
            xSql = xSql & ") "
            xSql = xSql & "  SELECT DISTINCT"
            xSql = xSql & "  ? AS [SESSIONID]"
            xSql = xSql & ", ? AS [作成日時]"
            xSql = xSql & ", ? AS [サーバー名]"
            Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
            Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
            Call xParameterList.AddVarchar(cfGetServerName(), 20)           'サーバー名, varchar(20)
            xSql = xSql & ", [M_店舗].[企業CD] "
            xSql = xSql & ", [M_店舗].[店舗CD] "
            xSql = xSql & ", [M_店舗].[店舗名称] "
            If apintKijunBumon > 0 Then
                xSql = xSql & ", [M_部門].[部門CD]"
                xSql = xSql & ", [M_部門].[部門名称]"
            Else
                xSql = xSql & ", 0 AS 部門CD"
                xSql = xSql & ", '未設定' AS 部門名称"
            End If
            xSql = xSql & ", [M_店舗].[店舗区分] "
            xSql = xSql & "  FROM [M_店舗]"
            xSql = xSql & " INNER JOIN (" & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", aplngSelKigyoCd, apintKijunTenpo, xParameterList)
            xSql = xSql & "       ) AS WK_店舗"
            xSql = xSql & "    ON WK_店舗.企業CD = [M_店舗].[企業CD]"
            xSql = xSql & "   AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
            If apintKijunBumon > 0 Then
                xSql = xSql & " INNER JOIN [M_部門] "
                xSql = xSql & "    ON [M_部門].[企業CD] = [M_店舗].[企業CD] "
                xSql = xSql & "   AND [M_部門].[店舗CD] = [M_店舗].[店舗CD] "
                xSql = xSql & "   AND [M_部門].[部門CD] = ?"
                Call xParameterList.AddNumeric(apintKijunBumon, 4, 0)       '部門CD, numeric(4,0)
            End If
            xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
            Call xParameterList.AddNumeric(aplngSelKigyoCd, 8, 0)       '企業CD, numeric(8,0)
            xSql = xSql & " AND [WK_店舗].[表示順] = ?"
            Call xParameterList.AddNumeric(apintKijunTenpo, 4, 0)       '店舗Index, numeric(4,0)    
            
            'INSERT実行
            xResultCode = cfExecuteSql_CPT(xSql, xParameterList, apintExistsKijunDataFlg, "afInsertWork_MeisaiSearch_TenpoBumon(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
            If xResultCode <> SQL_SUCCESS Then
                apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
                Set xParameterList = Nothing
                Exit Function    
            End If
            xParameterList.Clear()
        
        End If
        
        
        If Ubound(xarrTenpoBumonTbl) <> -1 Then
            For xIdx = 0 To UBound(xarrTenpoBumonTbl)
                If Right(xarrTenpoBumonTbl(xIdx),4) = "0000" Then
                    If xTemp <> "" Then
                        xTemp = xTemp & ","
                    End If
                    xTemp = xTemp & Left(xarrTenpoBumonTbl(xIdx),4)
                End If
            Next
            xTempTbl = Split(xTemp, ",")
        End If
        If xTemp <> "" Then
            xSql = ""
            xSql = xSql & "INSERT INTO [WTG_在庫照会_店舗部門] "
            xSql = xSql & "( [SESSIONID]"
            xSql = xSql & ", [作成日時]"
            xSql = xSql & ", [サーバー名]"
            xSql = xSql & ", [企業CD]"
            xSql = xSql & ", [店舗CD]"
            xSql = xSql & ", [店舗名称]"
            xSql = xSql & ", [部門CD]"
            xSql = xSql & ", [部門名称]"
            xSql = xSql & ", [店舗区分]"
            xSql = xSql & ") "
            xSql = xSql & "SELECT DISTINCT"
            xSql = xSql & "  ? AS [SESSIONID]"
            xSql = xSql & ", ? AS [作成日時]"
            xSql = xSql & ", ? AS [サーバー名]"
            Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
            Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
            Call xParameterList.AddVarchar(cfGetServerName(), 20)           'サーバー名, varchar(20)
            xSql = xSql & ", [M_店舗].[企業CD]"
            xSql = xSql & ", [M_店舗].[店舗CD]"
            xSql = xSql & ", [M_店舗].[店舗名称]"
            xSql = xSql & ", 0 AS 部門CD"
            If apintTanaoroshiJisshiKbn = 1 Then
                xSql = xSql & ", '' AS 部門名称"
            Else
                xSql = xSql & ", '未設定' AS 部門名称"
            End If
            xSql = xSql & ", [M_店舗].[店舗区分]"
            xSql = xSql & "  FROM [M_店舗]"
            xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
            Call xParameterList.AddNumeric(aplngSelKigyoCd, 8, 0)           '企業CD, numeric(8,0)
            xSql = xSql & "   AND [M_店舗].[店舗CD] IN (?"
            Call xParameterList.AddNumeric(Left(xTempTbl(0),4), 4, 0)           '店舗CD, numeric(4,0)
            For xIdx = 1 To UBound(xTempTbl)
                xSql = xSql & ",?"
                Call xParameterList.AddNumeric(Left(xTempTbl(xIdx),4), 4, 0)            '店舗CD, numeric(4,0)
            Next
            xSql = xSql & " ) "
            'INSERT実行
            xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTenpoBumonCnt1, "afInsertWork_MeisaiSearch_TenpoBumon(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
            If xResultCode <> SQL_SUCCESS Then
                apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
                Set xParameterList = Nothing
                Exit Function    
            End If
            xParameterList.Clear()
            
        End If

        If apstrTargetTenpoBumonList <> "" Then
            xSql = ""
            xSql = xSql & "INSERT INTO [WTG_在庫照会_店舗部門] "
            xSql = xSql & "( [SESSIONID]"
            xSql = xSql & ", [作成日時]"
            xSql = xSql & ", [サーバー名]"
            xSql = xSql & ", [企業CD]"
            xSql = xSql & ", [店舗CD]"
            xSql = xSql & ", [店舗名称]"
            xSql = xSql & ", [部門CD]"
            xSql = xSql & ", [部門名称]"
            xSql = xSql & ", [店舗区分]"
            xSql = xSql & ") "
            xSql = xSql & "SELECT DISTINCT"
            xSql = xSql & "  ? AS [SESSIONID]"
            xSql = xSql & ", ? AS [作成日時]"
            xSql = xSql & ", ? AS [サーバー名]"
            Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
            Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
            Call xParameterList.AddVarchar(cfGetServerName(), 20)           'サーバー名, varchar(20)
            xSql = xSql & ", [M_部門].[企業CD]"
            xSql = xSql & ", [M_店舗].[店舗CD]"
            xSql = xSql & ", [M_店舗].[店舗名称]"
            xSql = xSql & ", [M_部門].[部門CD]"
            xSql = xSql & ", [M_部門].[部門名称]"
            xSql = xSql & ", [M_店舗].[店舗区分]"
            xSql = xSql & "  FROM [M_店舗]"
            xSql = xSql & "  LEFT JOIN [M_部門]"
            xSql = xSql & "    ON [M_店舗].[企業CD] = [M_部門].[企業CD]"
            xSql = xSql & "   AND [M_店舗].[店舗CD] = [M_部門].[店舗CD]"
            xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
        Call xParameterList.AddNumeric(aplngSelKigyoCd, 8, 0)           '企業CD, numeric(8,0)

            If Ubound(xarrTenpoBumonTbl) <> -1 Then
                xSql = xSql & "   AND ( ([M_店舗].[店舗CD] = ? "
                Call xParameterList.AddNumeric(Left(xarrTenpoBumonTbl(0),4), 4, 0)          '店舗CD, numeric(4,0)
                xSql = xSql & "   AND [M_部門].[部門CD] = ? )"
                Call xParameterList.AddNumeric(Right(xarrTenpoBumonTbl(0),4), 4, 0)         '部門CD, numeric(4,0)
                For xIdx = 1 To UBound(xarrTenpoBumonTbl)
                    xSql = xSql & " OR ([M_店舗].[店舗CD] = ? "
                    Call xParameterList.AddNumeric(Left(xarrTenpoBumonTbl(xIdx),4), 4, 0)           '店舗CD, numeric(4,0)
                    xSql = xSql & " AND [M_部門].[部門CD] = ? )"
                    Call xParameterList.AddNumeric(Right(xarrTenpoBumonTbl(xIdx),4), 4, 0)          '部門CD, numeric(4,0)
                Next
                xSql = xSql & " ) "
            End If


            'INSERT実行
            xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTenpoBumonCnt2, "afInsertWork_MeisaiSearch_TenpoBumon(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
            If xResultCode <> SQL_SUCCESS Then
                apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
                Set xParameterList = Nothing
                Exit Function    
            End If

            Set xParameterList = Nothing
        End If
        apintTenpoBumonCnt = apintExistsKijunDataFlg + xTenpoBumonCnt1 + xTenpoBumonCnt2

    Else

        'WTG_在庫照会_店舗部門登録(ロス率、入出庫一覧)
        xSql = ""
        xSql = xSql & "INSERT INTO [WTG_在庫照会_店舗部門] "
        xSql = xSql & "( [SESSIONID]"
        xSql = xSql & ", [作成日時]"
        xSql = xSql & ", [サーバー名]"
        xSql = xSql & ", [企業CD]"
        xSql = xSql & ", [店舗CD]"
        xSql = xSql & ", [店舗名称]"
        xSql = xSql & ", [部門CD]"
        xSql = xSql & ", [部門名称]"
        xSql = xSql & ", [店舗区分]"
        xSql = xSql & ") "
        xSql = xSql & "SELECT DISTINCT"
        xSql = xSql & "  ? AS [SESSIONID]"
        xSql = xSql & ", ? AS [作成日時]"
        xSql = xSql & ", ? AS [サーバー名]"
        Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)           'サーバー名, varchar(20)
        xSql = xSql & ", [TMP_在庫情報].[企業CD]"
        xSql = xSql & ", [TMP_在庫情報].[店舗CD]"
        xSql = xSql & ", IsNull([M_店舗].店舗名称, '')"
        xSql = xSql & ", [TMP_在庫情報].[部門CD]"
        xSql = xSql & ", CASE WHEN [TMP_在庫情報].[部門CD] = 0"
        xSql = xSql & "       THEN '未設定'"
        xSql = xSql & "       ELSE IsNull(部門名称, '') END AS 部門名称"
        xSql = xSql & ", IsNull([M_店舗].店舗区分, 0)"
        If apstrShimeNengetsu >= apstrGatsudoDateFrom Then
            xSql = xSql & "  FROM [G_在庫履歴F] AS TMP_在庫情報 WITH (NOLOCK)"
        Else
            xSql = xSql & "  FROM [G_在庫F] AS TMP_在庫情報 WITH (NOLOCK)"
        End If
        xSql = xSql & "  LEFT JOIN (" & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", aplngSelKigyoCd, apstrSelTenpo, xParameterList)
        xSql = xSql & "            ) AS WK_店舗"
        xSql = xSql & "    ON [WK_店舗].[企業CD] = TMP_在庫情報.企業CD"
        xSql = xSql & "   AND [WK_店舗].[店舗CD] = TMP_在庫情報.店舗CD"
        xSql = xSql & "  LEFT JOIN [M_店舗] "
        xSql = xSql & "    ON [M_店舗].[企業CD] = TMP_在庫情報.企業CD"
        xSql = xSql & "   AND [M_店舗].[店舗CD] = TMP_在庫情報.店舗CD"
        xSql = xSql & "  LEFT JOIN [M_部門] "
        xSql = xSql & "    ON [M_部門].[企業CD] = TMP_在庫情報.企業CD"
        xSql = xSql & "   AND [M_部門].[店舗CD] = TMP_在庫情報.店舗CD"
        xSql = xSql & "   AND [M_部門].[部門CD] = TMP_在庫情報.部門CD"
        xSql = xSql & " INNER JOIN M_企業食材 WITH (NOLOCK)"
        xSql = xSql & "    ON [M_企業食材].[企業CD] = TMP_在庫情報.[企業CD]"
        xSql = xSql & "   AND [M_企業食材].[企業食材CD] = TMP_在庫情報.[企業食材CD]"
        xSql = xSql & " WHERE TMP_在庫情報.[企業CD] = ?"
        Call xParameterList.AddNumeric(aplngSelKigyoCd, 8, 0)       '企業CD, numeric(8,0)
        If apblnIsTenpo Then
            xSql = xSql & " AND TMP_在庫情報.[店舗CD] = ?"
            Call xParameterList.AddNumeric(apintLogonTenpoCd, 4, 0)       '店舗CD, numeric(4,0)
        End If
        '年月
        If apstrShimeNengetsu >= apstrGatsudoDateFrom Then
            xSql = xSql & "   AND TMP_在庫情報.[年月] = ?"
            Call xParameterList.AddVarchar(apstrGatsudoDateFrom, 7)     '指定日付Fromの月度, varchar(7)
        End If
        '動きがあるデータのみ取得
        If apstrShimeNextNengetsu >= apstrGatsudoDateFrom Then
            xSql = xSql & "   AND (   TMP_在庫情報.前月末棚卸数 <> 0"
            xSql = xSql & "        OR TMP_在庫情報.当月仕入入庫数 <> 0"
            xSql = xSql & "        OR TMP_在庫情報.当月本部移動入庫数 <> 0"
            xSql = xSql & "        OR TMP_在庫情報.当月移動入庫数 <> 0"
            xSql = xSql & "        OR TMP_在庫情報.当月生産入庫数 <> 0"
            xSql = xSql & "        OR TMP_在庫情報.当月移動出庫数 <> 0"
            xSql = xSql & "        OR TMP_在庫情報.当月売上出庫数 <> 0"
            xSql = xSql & "        OR TMP_在庫情報.当月入力出庫数 <> 0"
            xSql = xSql & "        OR TMP_在庫情報.当月ﾒﾆｭｰ廃棄数 <> 0"
            xSql = xSql & "        OR TMP_在庫情報.当月食材廃棄数 <> 0"
            xSql = xSql & "        OR TMP_在庫情報.当月棚卸出庫数 <> 0"
            xSql = xSql & "        OR TMP_在庫情報.当月生産出庫数 <> 0"
            xSql = xSql & "       )"
        Else
            xSql = xSql & "   AND (  (TMP_在庫情報.前月末棚卸数 "
            xSql = xSql & "           + TMP_在庫情報.当月仕入入庫数 "
            xSql = xSql & "           + TMP_在庫情報.当月本部移動入庫数 "
            xSql = xSql & "           + TMP_在庫情報.当月移動入庫数 "
            xSql = xSql & "           + TMP_在庫情報.当月生産入庫数 "
            xSql = xSql & "           + TMP_在庫情報.当月移動出庫数 "
            xSql = xSql & "           + TMP_在庫情報.当月売上出庫数 "
            xSql = xSql & "           + TMP_在庫情報.当月入力出庫数 "
            xSql = xSql & "           + TMP_在庫情報.当月ﾒﾆｭｰ廃棄数 "
            xSql = xSql & "           + TMP_在庫情報.当月食材廃棄数 "
            xSql = xSql & "           + TMP_在庫情報.当月棚卸出庫数 "
            xSql = xSql & "           + TMP_在庫情報.当月生産出庫数 ) <> 0"
            xSql = xSql & "        OR TMP_在庫情報.翌月仕入入庫数 <> 0"
            xSql = xSql & "        OR TMP_在庫情報.翌月本部移動入庫数 <> 0"
            xSql = xSql & "        OR TMP_在庫情報.翌月移動入庫数 <> 0"
            xSql = xSql & "        OR TMP_在庫情報.翌月生産入庫数 <> 0"
            xSql = xSql & "        OR TMP_在庫情報.翌月移動出庫数 <> 0"
            xSql = xSql & "        OR TMP_在庫情報.翌月売上出庫数 <> 0"
            xSql = xSql & "        OR TMP_在庫情報.翌月入力出庫数 <> 0"
            xSql = xSql & "        OR TMP_在庫情報.翌月ﾒﾆｭｰ廃棄数 <> 0"
            xSql = xSql & "        OR TMP_在庫情報.翌月食材廃棄数 <> 0"
            xSql = xSql & "        OR TMP_在庫情報.翌月棚卸出庫数 <> 0"
            xSql = xSql & "        OR TMP_在庫情報.翌月生産出庫数 <> 0"
            xSql = xSql & "       )"
        End If
        '地区
        xSelChikuTbl = Split(apstrSelChiku,",",-1,1)
        If xSelChikuTbl(0) <> "0" Then
            xSql = xSql & " AND [M_店舗].[地区CD] IN (? "
            Call xParameterList.AddNumeric(Right(xSelChikuTbl(0),4), 4, 0)      '地区CD, numeric(4,0)
            For xIdx = 1 To UBound(xSelChikuTbl, 1)
                xSql = xSql & ", ?"
                Call xParameterList.AddNumeric(Right(xSelChikuTbl(xIdx),4), 4, 0)       '地区CD, numeric(4,0)
            Next
            xSql = xSql & " ) "
        End If
        '業態
        xSelGyotaiTbl = Split(apstrSelGyotai,",",-1,1)
        If xSelGyotaiTbl(0) <> "0" Then
            xSql = xSql & " AND [M_店舗].[業態CD] IN (? "
            Call xParameterList.AddNumeric(Right(xSelGyotaiTbl(0),4), 4, 0)     '業態CD, numeric(4,0)
            For xIdx = 1 To UBound(xSelGyotaiTbl, 1)
                xSql = xSql & ", ?"
                Call xParameterList.AddNumeric(Right(xSelGyotaiTbl(xIdx),4), 4, 0)      '業態CD, numeric(4,0)
            Next
            xSql = xSql & " ) "
        End If
        '店舗
        xSelTenpoTbl = Split(apstrSelTenpo,",",-1,1)
        If xSelTenpoTbl(0) <> "0" Then
            xSql = xSql & " AND WK_店舗.[表示順] IN (? "
            Call xParameterList.AddNumeric(xSelTenpoTbl(0), 4, 0)       '店舗CD, numeric(4,0)
            For xIdx = 1 To UBound(xSelTenpoTbl, 1)
                xSql = xSql & ", ?"
                Call xParameterList.AddNumeric(xSelTenpoTbl(xIdx), 4, 0)        '店舗CD, numeric(4,0)
            Next
            xSql = xSql & " ) "
        End If
        '部門
        xSelBumonTbl = Split(apstrSelBumon,",",-1,1)
        If xSelBumonTbl(0) <> "0" Then
            xSql = xSql & " AND ("
            For xIdx = 0 To UBound(xSelBumonTbl, 1)
                If xIdx <> 0 Then
                    xSql = xSql & " OR "
                End If
                If xSelBumonTbl(xIdx) = "-1" Then
                    xSql = xSql & " TMP_在庫情報.部門CD = 0 "
                Else
                    xSql = xSql & " (M_部門.部門CD = ? AND M_部門.部門名称 = ?)"
                    Call xParameterList.AddNumeric(Left(xSelBumonTbl(xIdx),4), 4, 0)    '部門CD  , numeric(4,0)
                    Call xParameterList.AddVarchar(Mid(xSelBumonTbl(xIdx),5), 52)       '部門名称, varchar(52)
                End If
            Next
            xSql = xSql & " ) "
        End If
        '食材大中分類CD
        xSelDaiChuBunruiTbl = Split(apstrSelShokuzaiBunrui,",",-1,1)
        If xSelDaiChuBunruiTbl(0) <> "0" Then
            xSql = xSql & " AND (([M_企業食材].[大分類CD] = ?"
            Call xParameterList.AddNumeric(Mid(xSelDaiChuBunruiTbl(0),9,4), 4, 0)       '大分類CD, numeric(4,0)
            If Cint(Mid(xSelDaiChuBunruiTbl(0),13,4)) <> 0 Then
                xSql = xSql & " AND [M_企業食材].[中分類CD] = ?"
                Call xParameterList.AddNumeric(Mid(xSelDaiChuBunruiTbl(0),13,4), 4, 0)      '中分類CD, numeric(4,0)
            End If
            xSql = xSql & " )"
            For xIdx = 1 To UBound(xSelDaiChuBunruiTbl, 1)
                xSql = xSql & " OR ([M_企業食材].[大分類CD] = ?"
                Call xParameterList.AddNumeric(Mid(xSelDaiChuBunruiTbl(xIdx),9,4), 4, 0)        '大分類CD, numeric(4,0)
                If Cint(Mid(xSelDaiChuBunruiTbl(xIdx),13,4)) <> 0 Then
                    xSql = xSql & " AND [M_企業食材].[中分類CD] = ?"
                    Call xParameterList.AddNumeric(Mid(xSelDaiChuBunruiTbl(xIdx),13,4), 4, 0)       '中分類CD, numeric(4,0)
                End If
                xSql = xSql & " )"
            Next
            xSql = xSql & " ) "
        End If
        '半製品区分
        If apintHanseihinKbn <> P_CON_HANSEIHIN_KBN_ALL Then
            xSql = xSql & " AND [M_企業食材].[半製品区分] = ?"
            Call xParameterList.AddNumeric(apintHanseihinKbn, 1, 0)         '半製品区分, numeric(1,0)
        End If
        '食材CD
        Select Case apintShokuzaiCodeMethod
        Case G_CON_SHITEI_METHOD_VALUE
            '値指定
            If apstrShokuzaiCodeFrom <> "" Then
                xSql = xSql & " AND [M_企業食材].[企業食材CD] = ?"
                Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom, 13)         '企業食材CD, Varchar(13)
            End If
        Case G_CON_SHITEI_METHOD_MULTIPLE
            '複数指定
            If apstrShokuzaiCode <> "" Then
                apstrShokuzaiCode = Replace(apstrShokuzaiCode, vbLf, ",")
                xstrArrTemp = Split(apstrShokuzaiCode, ",")
                
                xSql = xSql & " AND   [M_企業食材].[企業食材CD] IN ("
                For xIdx = 0 To UBound(xstrArrTemp)
                    If xIdx = 0 Then
                        xSql = xSql & "?"
                    Else
                        xSql = xSql & ", ?"
                    End If
                    Call xParameterList.AddVarchar(Trim(xstrArrTemp(xIdx)), 13) '企業食材CD…Varchar(13)
                Next
                xSql = xSql & ") "
            End If
            Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
                '前方一致
                If apstrShokuzaiCodeFrom <> "" Then
                    xSql = xSql & " AND [M_企業食材].[企業食材CD] LIKE ?"
                    Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom & "%", 14)         '企業食材CD, Varchar(13)
                End If
            Case G_CON_SHITEI_METHOD_RANGE
                '範囲指定
                If apstrShokuzaiCodeFrom <> "" Then
                    xSql = xSql & " AND [M_企業食材].[企業食材CD] >= ?"
                    Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom, 13)         '企業食材CD, Varchar(13)
                End If
                If apstrShokuzaiCodeTo <> "" Then
                    xSql = xSql & " AND [M_企業食材].[企業食材CD] <= ?"
                    Call xParameterList.AddVarchar(apstrShokuzaiCodeTo, 13)         '企業食材CD, Varchar(13)
                End If
        End Select
        '食材名称
        If apstrShokuzaiName <> "" Then
            xSql = xSql & " AND ([M_企業食材].[企業食材名称] LIKE ?"
            xSql = xSql & " OR [M_企業食材].[企業食材ｶﾅ名称] LIKE ?)"
            Call xParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)         '企業食材名称, Varchar(50)
            Call xParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)         '企業食材ｶﾅ名称, Varchar(50)
        End If        
        'ロス管理区分
        Select Case apintLossKbn 
        Case P_CON_KBN_LOSS_KANRI_ALL
            If apintShoriMode = P_CON_SHORI_MODE_LOSSRATE Then
                xSql = xSql & "   AND [M_企業食材].[ロス管理対象区分] IN (1,2)"
            End If
        Case P_CON_KBN_LOSS_KANRI_HAIKI_TANAOROSHI
            xSql = xSql & "   AND [M_企業食材].[ロス管理対象区分] = 1"
        Case P_CON_KBN_LOSS_KANRI_HAIKI
            xSql = xSql & "   AND [M_企業食材].[ロス管理対象区分] = 2"
        End Select

        'INSERT実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, apintTenpoBumonCnt, "afInsertWork_MeisaiSearch_TenpoBumon(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set xParameterList = Nothing
            Exit Function    
        End If
        Set xParameterList = Nothing

    End If

    afInsertWork_MeisaiSearch_TenpoBumon = True

End Function

Function afInsertWork_MeisaiSearch_Shokuzai()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch_Shokuzai
'*  機能概要    : 検索結果をWTG_在庫照会_食材に登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'***********************************************************************
    Dim xParameterList
    Dim xSql
    Dim xstrArrTemp
    Dim xResultCode
    Dim xIdx
    Dim xSelDaiChuBunruiTbl
    afInsertWork_MeisaiSearch_Shokuzai = False

    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WTG_在庫照会_食材] "
    xSql = xSql & "( [SESSIONID]"
    xSql = xSql & ", [作成日時]"
    xSql = xSql & ", [サーバー名]"
    xSql = xSql & ", [企業CD]"
    xSql = xSql & ", [企業食材CD]"
    xSql = xSql & ", [企業食材名称]"
    xSql = xSql & ", [ロス管理対象区分]"
    xSql = xSql & ", [単位]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT DISTINCT"
    xSql = xSql & "  ? AS [SESSIONID]"
    xSql = xSql & ", ? AS [作成日時]"
    xSql = xSql & ", ? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)           'サーバー名, varchar(20)
    xSql = xSql & ", [WK_企業食材].[企業CD]"
    xSql = xSql & ", [WK_企業食材].[企業食材CD]"
    xSql = xSql & ", [WK_企業食材].[企業食材名称]"
    xSql = xSql & ", [WK_企業食材].[ロス管理対象区分]"
    xSql = xSql & ", IsNull([M_単位].[単位名称], '')"
    xSql = xSql & "  FROM (SELECT DISTINCT"
    xSql = xSql & "               TMP_在庫情報.[企業CD]"
    xSql = xSql & "             , TMP_在庫情報.[企業食材CD]"
    xSql = xSql & "             , [M_企業食材].[企業食材名称]"
    xSql = xSql & "             , [M_企業食材].[ロス管理対象区分]"
    xSql = xSql & "             , [M_企業食材].旧食材ID"
    xSql = xSql & "             , [M_企業食材].新仕入先開始日"
    xSql = xSql & "             , [M_企業食材].新食材ID"
    xSql = xSql & "             , [M_企業食材].半製品区分"
    xSql = xSql & "             , [M_企業食材].本部在庫単位"
    If apstrShimeNengetsu >= apstrGatsudoDateFrom Then
        '在庫締年月度 ≧ 指定期間From日の月度の場合
        xSql = xSql & "          FROM [G_在庫履歴F] AS TMP_在庫情報 WITH(NOLOCK)"
    Else
        '在庫締年月度 < 指定期間From日の月度の場合
        xSql = xSql & "          FROM [G_在庫F] AS TMP_在庫情報 WITH(NOLOCK)"
    End If
    xSql = xSql & "         INNER JOIN [WTG_在庫照会_店舗部門]"
    xSql = xSql & "            ON [WTG_在庫照会_店舗部門].[SESSIONID]  = ?"
    xSql = xSql & "           AND [WTG_在庫照会_店舗部門].[作成日時]   = ?"
    xSql = xSql & "           AND [WTG_在庫照会_店舗部門].[サーバー名] = ?"
    xSql = xSql & "           AND [WTG_在庫照会_店舗部門].[企業CD]     = TMP_在庫情報.[企業CD]"
    xSql = xSql & "           AND [WTG_在庫照会_店舗部門].[店舗CD]     = TMP_在庫情報.[店舗CD]"
    xSql = xSql & "           AND [WTG_在庫照会_店舗部門].[部門CD]     = TMP_在庫情報.[部門CD]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)           'サーバー名, varchar(20)
    If (apintShoriMode = P_CON_SHORI_MODE_ZAIKOKAITEN) And (apintKijunTenpo <> 0) Then
        '在庫回転期間 かつ 基準店舗が選択されている場合 ⇒ 基準店舗で利用可能な食材のみを抽出
        Dim xTenpoCd
        xTenpoCd = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", aplngSelKigyoCd, apintKijunTenpo, apblnConst_DebugMode)
        Dim xObjArgument
        Set xObjArgument = New Argument_TenpoShiyoShokuzai
        xObjArgument.Select_KigyoItem = True
        xObjArgument.Select_ShiiresakiItem = True
        xSql = xSql & "         INNER JOIN (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument)
        xSql = xSql & "               ) AS SHYOKUZAI"
        xSql = xSql & "            ON SHYOKUZAI.企業CD = TMP_在庫情報.[企業CD]"
        xSql = xSql & "           AND SHYOKUZAI.店舗CD = ?"
        xSql = xSql & "           AND SHYOKUZAI.企業食材CD = TMP_在庫情報.[企業食材CD]"
        xSql = xSql & "           AND SHYOKUZAI.開始日 <= ?"
        xSql = xSql & "           AND SHYOKUZAI.終了日 > ?"
        xSql = xSql & "           AND SHYOKUZAI.取扱終了日_在庫 >= ?"
        Call xParameterList.AddNumeric(xTenpoCd, 4, 0)          '店舗CD, numeric(4,0)
        Call xParameterList.AddVarchar(apdateKijun, 10)         '基準日, varchar(10)
        Call xParameterList.AddVarchar(apdateKijun, 10)         '基準日, varchar(10)
        Call xParameterList.AddVarchar(apdateKijun, 10)         '基準日, varchar(10)
    End If
    xSql = xSql & "         INNER JOIN M_企業食材 WITH (NOLOCK)"
    xSql = xSql & "            ON [M_企業食材].[企業CD] = TMP_在庫情報.[企業CD]"
    xSql = xSql & "           AND [M_企業食材].[企業食材CD] = TMP_在庫情報.[企業食材CD]"
    xSql = xSql & "         WHERE TMP_在庫情報.[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngSelKigyoCd, 8, 0)         '企業CD, numeric(8,0)
    If apstrShimeNengetsu >= apstrGatsudoDateFrom Then
        xSql = xSql & "          AND TMP_在庫情報.[年月] = ?"
        Call xParameterList.AddVarchar(apstrGatsudoDateFrom, 7)     '指定日付Fromの月度, varchar(7)
    End If
    If (apintShoriMode = P_CON_SHORI_MODE_ZAIKOKAITEN) Then
        xSql = xSql & " AND NOT ([M_企業食材].[ロス管理対象区分] = 0 AND [M_企業食材].[半製品区分] = 1)"
    End If
    '動きがあるデータのみ取得
    If apstrShimeNextNengetsu >= apstrGatsudoDateFrom Then
        xSql = xSql & "   AND (   TMP_在庫情報.前月末棚卸数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.当月仕入入庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.当月本部移動入庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.当月移動入庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.当月生産入庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.当月移動出庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.当月売上出庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.当月入力出庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.当月ﾒﾆｭｰ廃棄数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.当月食材廃棄数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.当月棚卸出庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.当月生産出庫数 <> 0"
        xSql = xSql & "       )"
    Else
        xSql = xSql & "   AND (  (TMP_在庫情報.前月末棚卸数 "
        xSql = xSql & "           + TMP_在庫情報.当月仕入入庫数 "
        xSql = xSql & "           + TMP_在庫情報.当月本部移動入庫数 "
        xSql = xSql & "           + TMP_在庫情報.当月移動入庫数 "
        xSql = xSql & "           + TMP_在庫情報.当月生産入庫数 "
        xSql = xSql & "           + TMP_在庫情報.当月移動出庫数 "
        xSql = xSql & "           + TMP_在庫情報.当月売上出庫数 "
        xSql = xSql & "           + TMP_在庫情報.当月入力出庫数 "
        xSql = xSql & "           + TMP_在庫情報.当月ﾒﾆｭｰ廃棄数 "
        xSql = xSql & "           + TMP_在庫情報.当月食材廃棄数 "
        xSql = xSql & "           + TMP_在庫情報.当月棚卸出庫数 "
        xSql = xSql & "           + TMP_在庫情報.当月生産出庫数 ) <> 0"
        xSql = xSql & "        OR TMP_在庫情報.翌月仕入入庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.翌月本部移動入庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.翌月移動入庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.翌月生産入庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.翌月移動出庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.翌月売上出庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.翌月入力出庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.翌月ﾒﾆｭｰ廃棄数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.翌月食材廃棄数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.翌月棚卸出庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.翌月生産出庫数 <> 0"
        xSql = xSql & "       )"
    End If
    '【検索条件】
    '食材大中分類CD
    xSelDaiChuBunruiTbl = Split(apstrSelShokuzaiBunrui,",",-1,1)
    If xSelDaiChuBunruiTbl(0) <> "0" Then
        xSql = xSql & " AND (([M_企業食材].[大分類CD] = ?"
        Call xParameterList.AddNumeric(Mid(xSelDaiChuBunruiTbl(0),9,4), 4, 0)       '大分類CD, numeric(4,0)
        If Cint(Mid(xSelDaiChuBunruiTbl(0),13,4)) <> 0 Then
            xSql = xSql & " AND [M_企業食材].[中分類CD] = ?"
            Call xParameterList.AddNumeric(Mid(xSelDaiChuBunruiTbl(xIdx),13,4), 4, 0)       '中分類CD, numeric(4,0)
        End If
        xSql = xSql & " )"
        For xIdx = 1 To UBound(xSelDaiChuBunruiTbl, 1)
            xSql = xSql & " OR ([M_企業食材].[大分類CD] = ?"
            Call xParameterList.AddNumeric(Mid(xSelDaiChuBunruiTbl(xIdx),9,4), 4, 0)        '大分類CD, numeric(4,0)
            If Cint(Mid(xSelDaiChuBunruiTbl(xIdx),13,4)) <> 0 Then
                xSql = xSql & " AND [M_企業食材].[中分類CD] = ?"
                Call xParameterList.AddNumeric(Mid(xSelDaiChuBunruiTbl(xIdx),13,4), 4, 0)       '中分類CD, numeric(4,0)
            End If
            xSql = xSql & " )"
        Next
        xSql = xSql & " ) "
    End If
    '半製品区分
    If apintHanseihinKbn <> P_CON_HANSEIHIN_KBN_ALL Then
        xSql = xSql & " AND [M_企業食材].[半製品区分] = ?"
        Call xParameterList.AddNumeric(apintHanseihinKbn, 1, 0)         '半製品区分, numeric(1,0)
    End If
    '食材CD
    Select Case apintShokuzaiCodeMethod
    Case G_CON_SHITEI_METHOD_VALUE
        '値指定
        If apstrShokuzaiCodeFrom <> "" Then
            xSql = xSql & " AND [M_企業食材].[企業食材CD] = ?"
            Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom, 13)         '企業食材CD, Varchar(13)
        End If
    Case G_CON_SHITEI_METHOD_MULTIPLE
        '複数指定
        If apstrShokuzaiCode <> "" Then
            apstrShokuzaiCode = Replace(apstrShokuzaiCode, vbLf, ",")
            xstrArrTemp = Split(apstrShokuzaiCode, ",")
            
            xSql = xSql & " AND   [M_企業食材].[企業食材CD] IN ("
            For xIdx = 0 To UBound(xstrArrTemp)
                If xIdx = 0 Then
                    xSql = xSql & "?"
                Else
                    xSql = xSql & ", ?"
                End If
                Call xParameterList.AddVarchar(Trim(xstrArrTemp(xIdx)), 13)    '企業食材CD…Varchar(13)
            Next
            xSql = xSql & ") "
        End If
        Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
            '前方一致
            If apstrShokuzaiCodeFrom <> "" Then
                xSql = xSql & " AND [M_企業食材].[企業食材CD] LIKE ?"
                Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom & "%", 14)         '企業食材CD, Varchar(13)
            End If
        Case G_CON_SHITEI_METHOD_RANGE
            '範囲指定
            If apstrShokuzaiCodeFrom <> "" Then
                xSql = xSql & " AND [M_企業食材].[企業食材CD] >= ?"
                Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom, 13)         '企業食材CD, Varchar(13)
            End If
            If apstrShokuzaiCodeTo <> "" Then
                xSql = xSql & " AND [M_企業食材].[企業食材CD] <= ?"
                Call xParameterList.AddVarchar(apstrShokuzaiCodeTo, 13)         '企業食材CD, Varchar(13)
            End If
    End Select
    '食材名称
    If apstrShokuzaiName <> "" Then
        xSql = xSql & " AND ([M_企業食材].[企業食材名称] LIKE ?"
        xSql = xSql & " OR [M_企業食材].[企業食材ｶﾅ名称] LIKE ?)"
        Call xParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)         '企業食材名称, Varchar(50)
        Call xParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)         '企業食材ｶﾅ名称, Varchar(50)
    End If
    'ロス管理区分
    Select Case apintLossKbn 
        Case P_CON_KBN_LOSS_KANRI_ALL
            If apintShoriMode = P_CON_SHORI_MODE_LOSSRATE Then
                xSql = xSql & "   AND [M_企業食材].[ロス管理対象区分] IN (1,2)"
            End If
        Case P_CON_KBN_LOSS_KANRI_HAIKI_TANAOROSHI
            xSql = xSql & "   AND [M_企業食材].[ロス管理対象区分] = 1"
        Case P_CON_KBN_LOSS_KANRI_HAIKI
            xSql = xSql & "   AND [M_企業食材].[ロス管理対象区分] = 2"
    End Select
    
    xSql = xSql & "       ) WK_企業食材"
    xSql = xSql & "  LEFT JOIN M_業者企業食材 WITH (NOLOCK)"
    xSql = xSql & "    ON [M_業者企業食材].[食材ID] = CASE WHEN [WK_企業食材].[新仕入先開始日] <= REPLACE(CONVERT(varchar,GETDATE(),120),'-','/') THEN [WK_企業食材].[新食材ID] ELSE [WK_企業食材].[旧食材ID] END"
    xSql = xSql & "  LEFT JOIN [M_単位] WITH(NOLOCK)"
    xSql = xSql & "    ON [M_単位].[単位CD] = CASE WHEN WK_企業食材.半製品区分 = 1 THEN WK_企業食材.本部在庫単位 ELSE [M_業者企業食材].[単価単位] END"
    xSql = xSql & " OPTION(RECOMPILE)"
    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, apintShokuzaiCnt, "afInsertWork_MeisaiSearch_Shokuzai(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function    
    End If
    
    Set xParameterList = Nothing
    
    If (apstrSourceId = "MEISAI_PREVIEW" Or apstrSourceId = "MEISAI_DOWNLOAD") And apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_TENPOBUMON And apblnValueAmount And apintShokuzaiCnt > 1 Then
        '複数食材の数量の集計は出力できません。
        apintResultCode = P_CON_RESULT_CODE_NOT_OUTPUT
        Exit Function
    End If
    
    afInsertWork_MeisaiSearch_Shokuzai = True
    
End Function

Function afInsertWork_MeisaiSearch_Jisseki()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch_Jisseki
'*  機能概要    : 検索結果をWTG_在庫照会_実績に登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'***********************************************************************

    afInsertWork_MeisaiSearch_Jisseki = False

    'ロス率、入出庫一覧検索実行時の実績登録

    If Not cfCalcRironZanRange(Session.SessionID, apstrWorkCreateDate, cfGetServerName(), apstrExeKickDateTime, SESSION("AspitID"), aplngSelKigyoCd, apdateTargetDateFrom, apdateTargetDateTo, apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = cfIIf(apblnRetryPossible_ZaikoShokai, G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Function
    End If

    If apintShoriMode = P_CON_SHORI_MODE_ZAIKOKAITEN Then
        '在庫回転期間検索実行時のワーク登録
        If Not afInsertWork_JissekiData_ZaikoKaitenKikan() Then
            Exit Function
        End If
        '在庫回転期間検索実行時のワーク更新
        If Not afUpdateWork_JissekiData_ZaikoKaitenKikan() Then
            Exit Function
        End If
        '在庫回転期間検索実行時の実績更新
        If Not afUpdateWork_MeisaiSearch_ZaikoKaitenKikan() Then
            Exit Function
        End If
    End If
    
    afInsertWork_MeisaiSearch_Jisseki = True
    
End Function

Function afInsertWork_JissekiData_ZaikoKaitenKikan()
'************************************************************************
'*  関数名      : Function afInsertWork_JissekiData_ZaikoKaitenKikan
'*  機能概要    : 在庫回転期間検索実行時のワーク登録処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'***********************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode

    afInsertWork_JissekiData_ZaikoKaitenKikan = False
    
    apdateTargetDateFrom        = cfFormatDateYMD(apRequestDataMap.GetStr("hidTargetDateFrom"))
    apdateTargetDateTo          = cfFormatDateYMD(apRequestDataMap.GetStr("hidTargetDateTo"))

    apstrDateFromPreviousDate = FormatDateTime(DateAdd("d", -1, apdateTargetDateFrom))
    apstrDateToPreviousDate = FormatDateTime(DateAdd("d", -1, apdateTargetDateTo))
    
    
    Call csGetGetudo(apdateTargetDateFrom, apintKessanDay, apintGatsudoFlg, apstrGatsudoDateFrom)
    Call csGetGetudoDate(apstrGatsudoDateFrom, apintKessanDay, apintGatsudoFlg, apstrDateFromGatsudoFirstDate, apstrDateToGatsudoLastDay)



    apstrGatsudoDateTo = apstrGatsudoDateFrom
    apstrDateToGatsudoLastDay    = Right(apstrDateToGatsudoLastDay,2)
    apstrDateFromGatsudoFirstDay = Right(apstrDateFromGatsudoFirstDate,2)
    
    '計算フラグをセット
    apblnCalcFlg_Jisseki   = (Right(apdateTargetDateFrom, 2) <> apstrDateFromGatsudoFirstDay) Or (Right(apdateTargetDateTo, 2) <> apstrDateToGatsudoLastDay)
    apblnCalcFlg_MaeRiron  = (Right(apdateTargetDateFrom, 2) <> apstrDateFromGatsudoFirstDay)
    apblnCalcFlg_AtoRiron  = (apstrShimeNengetsu < apstrGatsudoDateTo) Or (Right(apdateTargetDateFrom, 2) <> apstrDateFromGatsudoFirstDay) Or (Right(apdateTargetDateTo, 2) <> apstrDateToGatsudoLastDay)
    apblnCalcFlg_TanaMoney = (apstrShimeNextNengetsu >= apstrGatsudoDateTo)
    
    Set xParameterList = New ParameterList
    'WTG_在庫照会_実績_在庫回転期間に登録
    xSql = ""
    xSql = xSql & "INSERT INTO WTG_在庫照会_実績_在庫回転期間 "
    xSql = xSql & "( [SESSIONID]"
    xSql = xSql & ", [作成日時]"
    xSql = xSql & ", [サーバー名]"
    xSql = xSql & ", [企業CD]"
    xSql = xSql & ", [店舗CD]"
    xSql = xSql & ", [部門CD]"
    xSql = xSql & ", [企業食材CD]"
    xSql = xSql & ", [指定期間前理論在庫数]"
    xSql = xSql & ", [棚卸数]"
    xSql = xSql & ", [指定期間終了時理論在庫数]"
    xSql = xSql & ", [仕入入庫数]"
    xSql = xSql & ", [振替入庫数]"
    xSql = xSql & ", [生産入庫数]"
    xSql = xSql & ", [振替出庫数]"
    xSql = xSql & ", [売上出庫数]"
    xSql = xSql & ", [生産出庫数]"
    xSql = xSql & ", [廃棄出庫数]"
    xSql = xSql & ", [指定期間開始日直近棚卸日]"
    xSql = xSql & ", [指定期間開始日直近棚卸数]"
    xSql = xSql & ", [指定期間終了日直近棚卸日]"
    xSql = xSql & ", [指定期間終了日直近棚卸数]"
    xSql = xSql & ", [指定月度前月末棚卸数]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & "  ? AS [SESSIONID]"
    xSql = xSql & ", ? AS [作成日時]"
    xSql = xSql & ", ? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)           'サーバー名, varchar(20)
    xSql = xSql & ", TMP_在庫情報.[企業CD]"
    xSql = xSql & ", TMP_在庫情報.[店舗CD]"
    xSql = xSql & ", TMP_在庫情報.[部門CD]"
    xSql = xSql & ", TMP_在庫情報.[企業食材CD]"

    '指定期間前理論在庫数・金額
    If apblnCalcFlg_MaeRiron Then
        xSql = xSql & ", 0 AS 指定期間前理論在庫数"
    Else
        If apstrShimeNextNengetsu >= apstrGatsudoDateFrom Then
            xSql = xSql & ", 前月末棚卸数 AS 指定期間前理論在庫数"
        Else
            xSql = xSql & ", 前月末棚卸数   + ISNULL(当月仕入入庫数  , 0) + ISNULL(当月本部移動入庫数  , 0) + ISNULL(当月移動入庫数  , 0) + ISNULL(当月生産入庫数  , 0) - ISNULL(当月移動出庫数  , 0) - ISNULL(当月売上出庫数  , 0) - ISNULL(当月入力出庫数  , 0) - ISNULL(当月ﾒﾆｭｰ廃棄数  ,0) - ISNULL(当月食材廃棄数  , 0) - ISNULL(当月生産出庫数  , 0) - ISNULL(当月棚卸出庫数  , 0) AS 指定期間前理論在庫数"
        End If
    End If
    '棚卸数・金額
    xSql = xSql & ", TMP_指定期間終了日棚卸.[棚卸数] AS 棚卸数"
    
    '指定期間終了時理論在庫数・金額
    If apblnCalcFlg_AtoRiron Then
        xSql = xSql & ", 0 AS 指定期間終了時理論在庫数"
    Else
        xSql = xSql & ", ISNULL(当月末棚卸数  , 0) + ISNULL(当月棚卸出庫数  , 0) AS 指定期間終了時理論在庫数"
    End If
    '入出庫数・金額
    If apblnCalcFlg_Jisseki Then
        xSql = xSql & ", 0 AS 仕入入庫数"
        xSql = xSql & ", 0 AS 振替入庫数"
        xSql = xSql & ", 0 AS 生産入庫数"
        xSql = xSql & ", 0 AS 振替出庫数"
        xSql = xSql & ", 0 AS 売上出庫数"
        xSql = xSql & ", 0 AS 生産出庫数"
        xSql = xSql & ", 0 AS 廃棄出庫数"
    Else
        If apstrShimeNextNengetsu >= apstrGatsudoDateFrom Then
            '翌在庫締年月度 ≧ 指定期間From日の月度 
            xSql = xSql & ", ISNULL(TMP_在庫情報.[当月仕入入庫数]  ,0) AS 仕入入庫数"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[当月移動入庫数]  ,0) + ISNULL(TMP_在庫情報.[当月本部移動入庫数],0) AS 振替入庫数"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[当月生産入庫数]  ,0) AS 生産入庫数"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[当月移動出庫数]  ,0) AS 振替出庫数"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[当月売上出庫数]  ,0) AS 売上出庫数"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[当月生産出庫数]  ,0) AS 生産出庫数"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[当月ﾒﾆｭｰ廃棄数]  ,0) + ISNULL(TMP_在庫情報.[当月食材廃棄数],0) AS 廃棄出庫数"
        Else
            '翌在庫締年月度 < 指定期間From日の月度 
            xSql = xSql & ", ISNULL(TMP_在庫情報.[翌月仕入入庫数]  ,0) AS 仕入入庫数"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[翌月移動入庫数]  ,0) + ISNULL(TMP_在庫情報.[翌月本部移動入庫数],0) AS 振替入庫数"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[翌月生産入庫数]  ,0) AS 生産入庫数"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[翌月移動出庫数]  ,0) AS 振替出庫数"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[翌月売上出庫数]  ,0) AS 売上出庫数"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[翌月生産出庫数]  ,0) AS 生産出庫数"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[翌月ﾒﾆｭｰ廃棄数]  ,0) + ISNULL(TMP_在庫情報.[翌月食材廃棄数],0) AS 廃棄出庫数"
        End If
    End If

    If Right(apdateTargetDateFrom, 2) <> apstrDateFromGatsudoFirstDay Then
        xSql = xSql & ", TMP_指定期間開始日直近棚卸日.[年月日]"
        xSql = xSql & ", TMP_指定期間開始日直近棚卸.[棚卸数]"
    Else
        xSql = xSql & ", NULL"
        xSql = xSql & ", NULL"
    End If
    xSql = xSql & ", TMP_指定期間終了日直近棚卸日.[年月日]"
    xSql = xSql & ", TMP_指定期間終了日直近棚卸.[棚卸数]"
    If apstrShimeNextNengetsu < apstrGatsudoDateFrom Then
        xSql = xSql & ", 前月末棚卸数   + ISNULL(当月仕入入庫数  , 0) + ISNULL(当月本部移動入庫数  , 0) + ISNULL(当月移動入庫数  , 0) + ISNULL(当月生産入庫数  , 0) - ISNULL(当月移動出庫数  , 0) - ISNULL(当月売上出庫数  , 0) - ISNULL(当月入力出庫数  , 0) - ISNULL(当月ﾒﾆｭｰ廃棄数  ,0) - ISNULL(当月食材廃棄数  , 0) - ISNULL(当月生産出庫数  , 0) - ISNULL(当月棚卸出庫数  , 0) AS 指定月度前月末棚卸数"
    Else
        xSql = xSql & ", TMP_在庫情報.前月末棚卸数   AS 指定月度前月末棚卸数"
    End If
    'FROM句
    If apstrShimeNengetsu >= apstrGatsudoDateFrom Then
        xSql = xSql & "  FROM [G_在庫履歴F] AS TMP_在庫情報 WITH (NOLOCK, INDEX(PK_G_在庫履歴F)) "
    Else
        xSql = xSql & "  FROM [G_在庫F] AS TMP_在庫情報 WITH (NOLOCK, INDEX(PK_G_在庫F)) "
    End If
    
    'INNER JOIN WTG_在庫照会_店舗部門
    xSql = xSql & " INNER JOIN [WTG_在庫照会_店舗部門] WITH(NOLOCK, INDEX(PK_WTG_在庫照会_店舗部門)) "
    xSql = xSql & "    ON [WTG_在庫照会_店舗部門].[SESSIONID] = ?"
    xSql = xSql & "   AND [WTG_在庫照会_店舗部門].[作成日時] = ?"
    xSql = xSql & "   AND [WTG_在庫照会_店舗部門].[サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)           'サーバー名, varchar(20)
    xSql = xSql & "   AND [WTG_在庫照会_店舗部門].[企業CD] = [TMP_在庫情報].[企業CD]"
    xSql = xSql & "   AND [WTG_在庫照会_店舗部門].[店舗CD] = [TMP_在庫情報].[店舗CD]"
    xSql = xSql & "   AND [WTG_在庫照会_店舗部門].[部門CD] = [TMP_在庫情報].[部門CD]"
    
    'INNER JOIN WTG_在庫照会_食材
    xSql = xSql & " INNER JOIN [WTG_在庫照会_食材] WITH(NOLOCK, INDEX(PK_WTG_在庫照会_食材)) "
    xSql = xSql & "    ON [WTG_在庫照会_食材].[SESSIONID] = ?"
    xSql = xSql & "   AND [WTG_在庫照会_食材].[作成日時] = ?"
    xSql = xSql & "   AND [WTG_在庫照会_食材].[サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)           'サーバー名, varchar(20)
    xSql = xSql & "   AND [WTG_在庫照会_食材].[企業CD] = [TMP_在庫情報].[企業CD]"
    xSql = xSql & "   AND [WTG_在庫照会_食材].[企業食材CD] = [TMP_在庫情報].[企業食材CD]"
    
    If Right(apdateTargetDateFrom, 2) <> apstrDateFromGatsudoFirstDay Then
        'LEFT JOIN TMP_棚卸開始日 (開始前直近棚卸情報)
        xSql = xSql & "  LEFT JOIN ( "
        xSql = xSql & "        SELECT [G_棚卸F].[企業CD]"
        xSql = xSql & "             , [G_棚卸F].[店舗CD]"
        xSql = xSql & "             , [G_棚卸F].[部門CD]"
        xSql = xSql & "             , [G_棚卸F].[企業食材CD]"
        xSql = xSql & "             , MAX([G_棚卸F].[年月日]) AS [年月日]"
        xSql = xSql & "          FROM [G_棚卸F] WITH (NOLOCK, INDEX(PK_G_棚卸F))"
        xSql = xSql & "         WHERE [G_棚卸F].[年月日] BETWEEN ? AND ?"
        Call xParameterList.AddVarchar(apstrDateFromGatsudoFirstDate, 10)        '指定日付Fromの月度開始日, varchar(10)
        Call xParameterList.AddVarchar(apstrDateFromPreviousDate, 10)            '指定日付From-1, varchar(10)
        xSql = xSql & "         GROUP BY"
        xSql = xSql & "               [G_棚卸F].[企業CD]"
        xSql = xSql & "             , [G_棚卸F].[店舗CD]"
        xSql = xSql & "             , [G_棚卸F].[部門CD]"
        xSql = xSql & "             , [G_棚卸F].[企業食材CD]"
        xSql = xSql & "       ) AS TMP_指定期間開始日直近棚卸日 "
        xSql = xSql & "    ON TMP_指定期間開始日直近棚卸日.[企業CD] = TMP_在庫情報.[企業CD]"
        xSql = xSql & "   AND TMP_指定期間開始日直近棚卸日.[店舗CD] = TMP_在庫情報.[店舗CD]"
        xSql = xSql & "   AND TMP_指定期間開始日直近棚卸日.[部門CD] = TMP_在庫情報.[部門CD]"
        xSql = xSql & "   AND TMP_指定期間開始日直近棚卸日.[企業食材CD] = TMP_在庫情報.[企業食材CD]"
        xSql = xSql & "  LEFT JOIN G_棚卸F AS TMP_指定期間開始日直近棚卸 WITH(NOLOCK, INDEX(PK_G_棚卸F)) "
        xSql = xSql & "    ON TMP_指定期間開始日直近棚卸.[企業CD] = TMP_在庫情報.[企業CD]"
        xSql = xSql & "   AND TMP_指定期間開始日直近棚卸.[店舗CD] = TMP_在庫情報.[店舗CD]"
        xSql = xSql & "   AND TMP_指定期間開始日直近棚卸.[部門CD] = TMP_在庫情報.[部門CD]"
        xSql = xSql & "   AND TMP_指定期間開始日直近棚卸.[企業食材CD] = TMP_在庫情報.[企業食材CD]"
        xSql = xSql & "   AND TMP_指定期間開始日直近棚卸.[年月日] = TMP_指定期間開始日直近棚卸日.[年月日]"
    End If
    
    'LEFT JOIN TMP_棚卸最終日 (終了前直近棚卸情報)
    xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "        SELECT [G_棚卸F].[企業CD]"
    xSql = xSql & "             , [G_棚卸F].[店舗CD]"
    xSql = xSql & "             , [G_棚卸F].[部門CD]"
    xSql = xSql & "             , [G_棚卸F].[企業食材CD]"
    xSql = xSql & "             , MAX([G_棚卸F].[年月日]) AS [年月日]"
    xSql = xSql & "          FROM [G_棚卸F] WITH(NOLOCK, INDEX(PK_G_棚卸F)) "
    xSql = xSql & "         WHERE [G_棚卸F].[年月日] BETWEEN ? AND ?"
    Call xParameterList.AddVarchar(apstrDateFromGatsudoFirstDate, 10)     '指定日付Fromの月度開始日, varchar(10)
    Call xParameterList.AddVarchar(apstrDateToPreviousDate, 10)           '指定日付To-1, varchar(10)
    xSql = xSql & "         GROUP BY"
    xSql = xSql & "               [G_棚卸F].[企業CD]"
    xSql = xSql & "             , [G_棚卸F].[店舗CD]"
    xSql = xSql & "             , [G_棚卸F].[部門CD]"
    xSql = xSql & "             , [G_棚卸F].[企業食材CD]"
    xSql = xSql & "       ) AS TMP_指定期間終了日直近棚卸日 "
    xSql = xSql & "    ON TMP_指定期間終了日直近棚卸日.[企業CD] = TMP_在庫情報.[企業CD]"
    xSql = xSql & "   AND TMP_指定期間終了日直近棚卸日.[店舗CD] = TMP_在庫情報.[店舗CD]"
    xSql = xSql & "   AND TMP_指定期間終了日直近棚卸日.[部門CD] = TMP_在庫情報.[部門CD]"
    xSql = xSql & "   AND TMP_指定期間終了日直近棚卸日.[企業食材CD] = TMP_在庫情報.[企業食材CD]"
    xSql = xSql & "  LEFT JOIN G_棚卸F AS TMP_指定期間終了日直近棚卸 WITH(NOLOCK, INDEX(PK_G_棚卸F)) "
    xSql = xSql & "    ON TMP_指定期間終了日直近棚卸.[企業CD] = TMP_在庫情報.[企業CD]"
    xSql = xSql & "   AND TMP_指定期間終了日直近棚卸.[店舗CD] = TMP_在庫情報.[店舗CD]"
    xSql = xSql & "   AND TMP_指定期間終了日直近棚卸.[部門CD] = TMP_在庫情報.[部門CD]"
    xSql = xSql & "   AND TMP_指定期間終了日直近棚卸.[企業食材CD] = TMP_在庫情報.[企業食材CD]"
    xSql = xSql & "   AND TMP_指定期間終了日直近棚卸.[年月日] = TMP_指定期間終了日直近棚卸日.[年月日]"

    xSql = xSql & "  LEFT JOIN G_棚卸F AS TMP_指定期間終了日棚卸 WITH(NOLOCK, INDEX(PK_G_棚卸F)) "
    xSql = xSql & "    ON TMP_指定期間終了日棚卸.[企業CD] = TMP_在庫情報.[企業CD]"
    xSql = xSql & "   AND TMP_指定期間終了日棚卸.[店舗CD] = TMP_在庫情報.[店舗CD]"
    xSql = xSql & "   AND TMP_指定期間終了日棚卸.[部門CD] = TMP_在庫情報.[部門CD]"
    xSql = xSql & "   AND TMP_指定期間終了日棚卸.[企業食材CD] = TMP_在庫情報.[企業食材CD]"
    xSql = xSql & "   AND TMP_指定期間終了日棚卸.[年月日] = ?"
    Call xParameterList.AddVarchar(apdateTargetDateTo, 10)         '指定期間To, varchar(10)

    'WHERE句
    xSql = xSql & " WHERE [TMP_在庫情報].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngSelKigyoCd, 8, 0)       '企業CD, numeric(8,0)

    If apstrShimeNengetsu >= apstrGatsudoDateFrom Then
        xSql = xSql & " AND [TMP_在庫情報].[年月] = ?"
        Call xParameterList.AddVarchar(apstrGatsudoDateFrom, 7)     '指定日付Fromの月度, varchar(7)
    End If
    xSql = xSql & " OPTION(RECOMPILE)"
    xParameterList.CommandTimeout = P_CON_SQL_TIMEOUT
    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, apintJissekiCnt, "afInsertWork_MeisaiSearch_Jisseki(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function    
    End If
    Set xParameterList = Nothing
    
    afInsertWork_JissekiData_ZaikoKaitenKikan = True
End Function

Function afUpdateWork_JissekiData_ZaikoKaitenKikan()
'************************************************************************
'*  関数名      : Function afUpdateWork_JissekiData_ZaikoKaitenKikan
'*  機能概要    : 在庫回転期間検索実行時の更新処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'***********************************************************************

    
    Dim xParameterList
    Dim xSql
    Dim xStrSet
    Dim xstrTanka '単価
    Dim xRcdCnt    
    Dim xTempTableName
    Dim xResultCode
    Dim xstrDateFromZenGetsudoLastDate  '指定日付Fromの前月度終了日
    xstrDateFromZenGetsudoLastDate = cfFormatDateYMD(DateAdd("d", -1, apstrDateFromGatsudoFirstDate))
    
    afUpdateWork_JissekiData_ZaikoKaitenKikan = False
        
    Set xParameterList = New ParameterList
    
    
    If apblnCalcFlg_Jisseki Or apblnCalcFlg_MaeRiron Or apblnCalcFlg_AtoRiron Then
    
        '-----------------------------------------------------
        ' 生産出庫、売上出庫分更新
        '-----------------------------------------------------
        xTempTableName = "#temp_tgf480_UriSeiOUT"
        xStrSet = " SET "
        xSql = ""
        xSql = xSql & "SELECT * INTO " & xTempTableName
        xSql = xSql & "  FROM (SELECT [G_出庫F].[企業CD]"
        xSql = xSql & "             , [G_出庫F].[店舗CD]"
        xSql = xSql & "             , [G_出庫F].[部門CD]"
        xSql = xSql & "             , [G_出庫F].[企業食材CD]"
        If apblnCalcFlg_Jisseki Then
            xSql = xSql & "             , SUM(CASE WHEN [G_出庫F].[出庫日] >= ? AND [G_出庫F].[出庫区分] = 0 THEN [G_出庫F].[出庫数量] ELSE 0 END) AS 数量_売上"
            xSql = xSql & "             , SUM(CASE WHEN [G_出庫F].[出庫日] >= ? AND [G_出庫F].[出庫区分] = 2 THEN [G_出庫F].[出庫数量] ELSE 0 END) AS 数量_生産"
            Call xParameterList.AddVarchar(apdateTargetDateFrom, 10)            '指定期間From日, varchar(10)
            Call xParameterList.AddVarchar(apdateTargetDateFrom, 10)            '指定期間From日, varchar(10)
        End If
        If apblnCalcFlg_MaeRiron Then
            xSql = xSql & "             , SUM(CASE WHEN [G_出庫F].[出庫日] > ISNULL([WTG_在庫照会_実績_在庫回転期間].[指定期間開始日直近棚卸日], ?) AND [G_出庫F].[出庫日] < ? THEN [出庫数量] ELSE 0 END) AS 数量_開始"
            Call xParameterList.AddVarchar(xstrDateFromZenGetsudoLastDate, 10)  '指定日付Fromの月度開始日-1, varchar(10)
            Call xParameterList.AddVarchar(apdateTargetDateFrom, 10)            '指定期間From日, varchar(10)
        End If
        If apblnCalcFlg_AtoRiron Then
            xSql = xSql & "             , SUM(CASE WHEN [G_出庫F].[出庫日] > ISNULL([WTG_在庫照会_実績_在庫回転期間].[指定期間終了日直近棚卸日], ?) THEN [出庫数量] ELSE 0 END) AS 数量_終了"
            Call xParameterList.AddVarchar(xstrDateFromZenGetsudoLastDate, 10)  '指定日付Fromの月度開始日-1, varchar(10)
        End If
        xSql = xSql & "          FROM [G_出庫F] WITH(NOLOCK, INDEX(IDX_G_出庫F3))"
        xSql = xSql & "         INNER JOIN [WTG_在庫照会_実績_在庫回転期間] WITH(NOLOCK)"
        xSql = xSql & "            ON [WTG_在庫照会_実績_在庫回転期間].[SESSIONID]  = ?"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[作成日時]   = ?"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[サーバー名] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)           'サーバー名, varchar(20)
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[企業CD] = [G_出庫F].[企業CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[店舗CD] = [G_出庫F].[店舗CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[部門CD] = [G_出庫F].[部門CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[企業食材CD] = [G_出庫F].[企業食材CD]"
        xSql = xSql & "         WHERE [G_出庫F].[企業CD] = ?"
        xSql = xSql & "           AND [G_出庫F].[出庫日] BETWEEN ? AND ?"
        Call xParameterList.AddNumeric(aplngSelKigyoCd, 8, 0)      '企業CD, numeric(8,0)
        Call xParameterList.AddVarchar(apstrDateFromGatsudoFirstDate, 10)  '指定期間From日の月度開始日, varchar(10)
        Call xParameterList.AddVarchar(apdateTargetDateTo, 10)             '指定期間To日, varchar(10)
        xSql = xSql & "         GROUP BY"
        xSql = xSql & "               [G_出庫F].[企業CD]"
        xSql = xSql & "             , [G_出庫F].[店舗CD]"
        xSql = xSql & "             , [G_出庫F].[部門CD]"
        xSql = xSql & "             , [G_出庫F].[企業食材CD]"
        xSql = xSql & "       ) WK"
        xSql = xSql & " OPTION(RECOMPILE)"
        xSql = xSql & ";"
        xSql = xSql & "UPDATE [WTG_在庫照会_実績_在庫回転期間]"
        If apblnCalcFlg_Jisseki Then
            xSql = xSql & "   SET 売上出庫数                 = ISNULL(TMP_売上生産出庫F.[数量_売上],0)"
            xSql = xSql & "     , 生産出庫数                 = ISNULL(TMP_売上生産出庫F.[数量_生産],0)"
            xStrSet = ","
        End If
        If apblnCalcFlg_MaeRiron Then
            xSql = xSql & xStrSet & " 指定期間前理論在庫数       = 指定期間前理論在庫数 - ISNULL(TMP_売上生産出庫F.数量_開始,0)"
            xStrSet = ","
        End If
        If apblnCalcFlg_AtoRiron Then
            xSql = xSql & xStrSet & " 指定期間終了時理論在庫数   = 指定期間終了時理論在庫数 - ISNULL(TMP_売上生産出庫F.数量_終了,0)"
        End If
        xSql = xSql & "  FROM [WTG_在庫照会_実績_在庫回転期間]"
        xSql = xSql & " INNER JOIN " & xTempTableName & " AS TMP_売上生産出庫F"
        xSql = xSql & "    ON [TMP_売上生産出庫F].[企業CD] = [WTG_在庫照会_実績_在庫回転期間].[企業CD]"
        xSql = xSql & "   AND [TMP_売上生産出庫F].[店舗CD] = [WTG_在庫照会_実績_在庫回転期間].[店舗CD]"
        xSql = xSql & "   AND [TMP_売上生産出庫F].[部門CD] = [WTG_在庫照会_実績_在庫回転期間].[部門CD]"
        xSql = xSql & "   AND [TMP_売上生産出庫F].[企業食材CD] = [WTG_在庫照会_実績_在庫回転期間].[企業食材CD]"
        xSql = xSql & " WHERE [WTG_在庫照会_実績_在庫回転期間].[SESSIONID] = ?"
        xSql = xSql & "   AND [WTG_在庫照会_実績_在庫回転期間].[作成日時] = ?"
        xSql = xSql & "   AND [WTG_在庫照会_実績_在庫回転期間].[サーバー名] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)           'サーバー名, varchar(20)
        xSql = xSql & " OPTION(RECOMPILE)"
        xParameterList.CommandTimeout = P_CON_SQL_TIMEOUT
        'UPDATE実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCnt, "afInsertWork_MeisaiSearch_Jisseki(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set xParameterList = Nothing
            Exit Function    
        End If

        xParameterList.Clear
        
        
        '-----------------------------------------------------
        ' 振替出庫分更新
        '-----------------------------------------------------
        xStrSet = " SET "
        xSql = ""
        xSql = xSql & "UPDATE [WTG_在庫照会_実績_在庫回転期間]"
        If apblnCalcFlg_Jisseki Then
            xSql = xSql & "   SET 振替出庫数                 = ISNULL(TMP_振替出庫F.[数量],0)"
            xStrSet = ","
        End If
        If apblnCalcFlg_MaeRiron Then
            xSql = xSql & xStrSet & " 指定期間前理論在庫数       = 指定期間前理論在庫数 - ISNULL(TMP_振替出庫F.数量_開始,0)"
            xStrSet = ","
        End If
        If apblnCalcFlg_AtoRiron Then
            xSql = xSql & xStrSet & " 指定期間終了時理論在庫数   = 指定期間終了時理論在庫数 - ISNULL(TMP_振替出庫F.数量_終了,0)"
        End If
        xSql = xSql & "  FROM [WTG_在庫照会_実績_在庫回転期間]"
        xSql = xSql & " INNER JOIN ( "
        xSql = xSql & "        SELECT [G_振替F].[企業CD]"
        xSql = xSql & "             , [G_振替F].[振替元店舗CD] AS 店舗CD"
        xSql = xSql & "             , [G_振替F].[振替元部門CD] AS 部門CD"
        xSql = xSql & "             , [G_振替F].[企業食材CD]"
        If apblnCalcFlg_Jisseki Then
            xSql = xSql & "             , SUM(CASE WHEN G_振替F.振替日 >= ? THEN [G_振替F].[振替数量] ELSE 0 END) AS 数量"
            Call xParameterList.AddVarchar(apdateTargetDateFrom, 10)            '指定期間From日, varchar(10)
        End If
        If apblnCalcFlg_MaeRiron Then
            xSql = xSql & "             , SUM(CASE WHEN [G_振替F].[振替日] > ISNULL([WTG_在庫照会_実績_在庫回転期間].[指定期間開始日直近棚卸日], ?) AND [G_振替F].[振替日] < ? THEN [G_振替F].[振替数量] ELSE 0 END) AS 数量_開始"
            Call xParameterList.AddVarchar(xstrDateFromZenGetsudoLastDate, 10)  '指定日付Fromの月度開始日-1, varchar(10)
            Call xParameterList.AddVarchar(apdateTargetDateFrom, 10)            '指定期間From日, varchar(10)
        End If
        If apblnCalcFlg_AtoRiron Then
            xSql = xSql & "             , SUM(CASE WHEN [G_振替F].[振替日] > ISNULL([WTG_在庫照会_実績_在庫回転期間].[指定期間終了日直近棚卸日], ?) THEN [G_振替F].[振替数量] ELSE 0 END) AS 数量_終了"
            Call xParameterList.AddVarchar(xstrDateFromZenGetsudoLastDate, 10)  '指定日付Fromの月度開始日-1, varchar(10)
        End If
        xSql = xSql & "          FROM [G_振替F] WITH (NOLOCK, INDEX(IDX_G_振替F7))"
        xSql = xSql & "         INNER JOIN [WTG_在庫照会_実績_在庫回転期間] WITH(NOLOCK)"
        xSql = xSql & "            ON [WTG_在庫照会_実績_在庫回転期間].[SESSIONID] = ?"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[作成日時] = ?"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[サーバー名] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)           'サーバー名, varchar(20)
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[企業CD] = [G_振替F].[企業CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[店舗CD] = [G_振替F].[振替元店舗CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[部門CD] = [G_振替F].[振替元部門CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[企業食材CD] = [G_振替F].[企業食材CD]"
        If apintKeihiKamokuKbn = 0 Then
            xSql = xSql & "          LEFT JOIN S_振替伝票HF WITH (NOLOCK, INDEX(IDX_S_振替伝票HF1)) "
            xSql = xSql & "            ON [S_振替伝票HF].[企業CD] = [G_振替F].[企業CD]"
            xSql = xSql & "           AND [S_振替伝票HF].[振替伝票番号] = [G_振替F].[振替伝票番号]"
            xSql = xSql & "          LEFT JOIN M_企業食材 WITH (NOLOCK, INDEX(IDX_M_企業食材1)) "
            xSql = xSql & "            ON [M_企業食材].[企業CD] = [G_振替F].[企業CD]"
            xSql = xSql & "           AND [M_企業食材].[企業食材CD] = [G_振替F].[企業食材CD]"
            xSql = xSql & "          LEFT JOIN M_大分類 WITH (NOLOCK, INDEX(IDX_M_大分類2)) "
            xSql = xSql & "            ON [M_大分類].[企業CD] = [M_企業食材].[企業CD]"
            xSql = xSql & "           AND [M_大分類].[大分類CD] = [M_企業食材].[大分類CD]"
            xSql = xSql & "          LEFT JOIN VM_食材分類別科目 WITH (NOLOCK) "
            xSql = xSql & "            ON [VM_食材分類別科目].[企業CD] = [G_振替F].[企業CD]"
            xSql = xSql & "           AND [VM_食材分類別科目].[店舗CD] = [G_振替F].[振替元店舗CD]"
            xSql = xSql & "           AND [VM_食材分類別科目].[部門CD] = [G_振替F].[振替元部門CD]"
            xSql = xSql & "           AND [VM_食材分類別科目].[大分類CD] = [M_企業食材].[大分類CD]"
            xSql = xSql & "           AND [VM_食材分類別科目].[中分類CD] = [M_企業食材].[中分類CD]"
            xSql = xSql & "         INNER JOIN M_科目 WITH (NOLOCK, INDEX(IDX_M_科目1)) "
            xSql = xSql & "            ON [M_科目].[企業CD] = [G_振替F].[企業CD]"
            xSql = xSql & "           AND [M_科目].[科目CD] = CASE WHEN [S_振替伝票HF].[振替元科目CD] = 0 THEN [M_大分類].[科目CD] ELSE ISNULL([S_振替伝票HF].[振替元科目CD], [G_振替F].[科目CD]) END"
            xSql = xSql & "           AND [M_科目].[経費区分] = 0"
        End If
        xSql = xSql & "         WHERE [G_振替F].[企業CD] = ?"
        Call xParameterList.AddNumeric(aplngSelKigyoCd, 8, 0)             '企業CD, numeric(8,0)
        xSql = xSql & "           AND [G_振替F].[振替日] BETWEEN ? AND ? "
        Call xParameterList.AddVarchar(apstrDateFromGatsudoFirstDate, 10) '指定期間From日の月度開始日, varchar(10)
        Call xParameterList.AddVarchar(apdateTargetDateTo, 10)            '指定期間To日, varchar(10)
        xSql = xSql & "         GROUP BY"
        xSql = xSql & "               [G_振替F].[企業CD]"
        xSql = xSql & "             , [G_振替F].[振替元店舗CD]"
        xSql = xSql & "             , [G_振替F].[振替元部門CD]"
        xSql = xSql & "             , [G_振替F].[企業食材CD]"
        xSql = xSql & "       ) AS TMP_振替出庫F"
        xSql = xSql & "    ON TMP_振替出庫F.[企業CD] = [WTG_在庫照会_実績_在庫回転期間].[企業CD]"
        xSql = xSql & "   AND TMP_振替出庫F.[店舗CD] = [WTG_在庫照会_実績_在庫回転期間].[店舗CD]"
        xSql = xSql & "   AND TMP_振替出庫F.[部門CD] = [WTG_在庫照会_実績_在庫回転期間].[部門CD]"
        xSql = xSql & "   AND TMP_振替出庫F.[企業食材CD] = [WTG_在庫照会_実績_在庫回転期間].[企業食材CD]"
        xSql = xSql & " WHERE [WTG_在庫照会_実績_在庫回転期間].[SESSIONID]  = ?"
        xSql = xSql & "   AND [WTG_在庫照会_実績_在庫回転期間].[作成日時]   = ?"
        xSql = xSql & "   AND [WTG_在庫照会_実績_在庫回転期間].[サーバー名] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)      'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)    '作成日時, varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)      'サーバー名, varchar(20)
        xSql = xSql & " OPTION(RECOMPILE)"
        xParameterList.CommandTimeout = P_CON_SQL_TIMEOUT
        'UPDATE実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCnt, "afInsertWork_MeisaiSearch_Jisseki(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set xParameterList = Nothing
            Exit Function    
        End If

        xParameterList.Clear
        
        
        '-----------------------------------------------------
        ' 振替入庫分更新
        '-----------------------------------------------------
        xStrSet = " SET "
        xSql = ""
        xSql = xSql & "UPDATE [WTG_在庫照会_実績_在庫回転期間]"
        If apblnCalcFlg_Jisseki Then
            xSql = xSql & "   SET 振替入庫数                 = ISNULL(TMP_振替入庫F.[数量],0)"
            xStrSet = ","
        End If
        If apblnCalcFlg_MaeRiron Then
            xSql = xSql & xStrSet & " 指定期間前理論在庫数       = 指定期間前理論在庫数 + ISNULL(TMP_振替入庫F.数量_開始,0)"
            xStrSet = ","
        End If
        If apblnCalcFlg_AtoRiron Then
            xSql = xSql & xStrSet & " 指定期間終了時理論在庫数   = 指定期間終了時理論在庫数 + ISNULL(TMP_振替入庫F.数量_終了,0)"
        End If
        xSql = xSql & "  FROM [WTG_在庫照会_実績_在庫回転期間]"
        xSql = xSql & " INNER JOIN ( "
        xSql = xSql & "        SELECT [G_振替F].[企業CD]"
        xSql = xSql & "             , [G_振替F].[振替先店舗CD] AS 店舗CD"
        xSql = xSql & "             , [G_振替F].[振替先部門CD] AS 部門CD"
        xSql = xSql & "             , [G_振替F].[企業食材CD]"
        If apintKeihiKamokuKbn = 0 Then
            If apblnCalcFlg_Jisseki Then
                xSql = xSql & "             , SUM(CASE WHEN [M_科目].[経費区分] = 0 AND G_振替F.振替日 >= ? THEN G_振替F.振替数量 ELSE 0 END) AS 数量"
                Call xParameterList.AddVarchar(apdateTargetDateFrom, 10)            '指定期間From日, varchar(10)
            End If
            If apblnCalcFlg_MaeRiron Then
                xSql = xSql & "             , SUM(CASE WHEN [M_科目].[経費区分] = 0 AND G_振替F.振替日 > ISNULL(WTG_在庫照会_実績_在庫回転期間.指定期間開始日直近棚卸日, ?) AND G_振替F.振替日 < ? THEN G_振替F.振替数量 ELSE 0 END) AS 数量_開始"
                Call xParameterList.AddVarchar(xstrDateFromZenGetsudoLastDate, 10)  '指定日付Fromの月度開始日-1, varchar(10)
                Call xParameterList.AddVarchar(apdateTargetDateFrom, 10)            '指定期間From日, varchar(10)
            End If
            If apblnCalcFlg_AtoRiron Then
                xSql = xSql & "             , SUM(CASE WHEN [M_科目].[経費区分] = 0 AND G_振替F.振替日 > ISNULL(WTG_在庫照会_実績_在庫回転期間.指定期間終了日直近棚卸日, ?) THEN G_振替F.振替数量 ELSE 0 END) AS 数量_終了"
                Call xParameterList.AddVarchar(xstrDateFromZenGetsudoLastDate, 10)  '指定日付Fromの月度開始日-1, varchar(10)
            End If
        Else
            If apblnCalcFlg_Jisseki Then
                xSql = xSql & "             , SUM(CASE WHEN G_振替F.振替日 >= ? THEN G_振替F.振替数量 ELSE 0 END) AS 数量"
                Call xParameterList.AddVarchar(apdateTargetDateFrom, 10)            '指定期間From日, varchar(10)
            End if
            If apblnCalcFlg_MaeRiron Then
                xSql = xSql & "             , SUM(CASE WHEN G_振替F.振替日 > ISNULL(WTG_在庫照会_実績_在庫回転期間.指定期間開始日直近棚卸日, ?) AND G_振替F.振替日 < ? THEN G_振替F.振替数量 ELSE 0 END) AS 数量_開始"
                Call xParameterList.AddVarchar(xstrDateFromZenGetsudoLastDate, 10)  '指定日付Fromの月度開始日-1, varchar(10)
                Call xParameterList.AddVarchar(apdateTargetDateFrom, 10)            '指定期間From日, varchar(10)
            End If
            If apblnCalcFlg_AtoRiron Then
                xSql = xSql & "             , SUM(CASE WHEN G_振替F.振替日 > ISNULL(WTG_在庫照会_実績_在庫回転期間.指定期間終了日直近棚卸日, ?) THEN G_振替F.振替数量 ELSE 0 END) AS 数量_終了"
                Call xParameterList.AddVarchar(xstrDateFromZenGetsudoLastDate, 10)  '指定日付Fromの月度開始日-1, varchar(10)
            End If
        End If
        xSql = xSql & "          FROM [G_振替F] WITH (NOLOCK, INDEX(IDX_G_振替F6))"
        xSql = xSql & "         INNER JOIN [WTG_在庫照会_実績_在庫回転期間] WITH(NOLOCK)"
        xSql = xSql & "            ON [WTG_在庫照会_実績_在庫回転期間].[SESSIONID] = ?"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[作成日時] = ?"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[サーバー名] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)           'サーバー名, varchar(20)
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[企業CD] = [G_振替F].[企業CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[店舗CD] = [G_振替F].[振替先店舗CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[部門CD] = [G_振替F].[振替先部門CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[企業食材CD] = [G_振替F].[企業食材CD]"
        If apintKeihiKamokuKbn = 0 Then
            xSql = xSql & "          LEFT JOIN M_科目 WITH (NOLOCK, INDEX(IDX_M_科目1)) "
            xSql = xSql & "            ON [M_科目].[企業CD] = [G_振替F].[企業CD]"
            xSql = xSql & "           AND [M_科目].[科目CD] = [G_振替F].[科目CD]"
        End If
        xSql = xSql & "         WHERE [G_振替F].[企業CD] = ?"
        xSql = xSql & "           AND [G_振替F].[振替日] BETWEEN ? AND ?"
        Call xParameterList.AddNumeric(aplngSelKigyoCd, 8, 0)             '企業CD, numeric(8,0)
        Call xParameterList.AddVarchar(apstrDateFromGatsudoFirstDate, 10) '指定期間From日の月度開始日, varchar(10)
        Call xParameterList.AddVarchar(apdateTargetDateTo, 10)            '指定期間To日, varchar(10)
        xSql = xSql & "         GROUP BY"
        xSql = xSql & "               [G_振替F].[企業CD]"
        xSql = xSql & "             , [G_振替F].[振替先店舗CD]"
        xSql = xSql & "             , [G_振替F].[振替先部門CD]"
        xSql = xSql & "             , [G_振替F].[企業食材CD]"
        xSql = xSql & "        ) AS TMP_振替入庫F"
        xSql = xSql & "    ON [TMP_振替入庫F].[企業CD] = [WTG_在庫照会_実績_在庫回転期間].[企業CD]"
        xSql = xSql & "   AND [TMP_振替入庫F].[店舗CD] = [WTG_在庫照会_実績_在庫回転期間].[店舗CD]"
        xSql = xSql & "   AND [TMP_振替入庫F].[部門CD] = [WTG_在庫照会_実績_在庫回転期間].[部門CD]"
        xSql = xSql & "   AND [TMP_振替入庫F].[企業食材CD] = [WTG_在庫照会_実績_在庫回転期間].[企業食材CD]"
        xSql = xSql & " WHERE [WTG_在庫照会_実績_在庫回転期間].[SESSIONID]  = ?"
        xSql = xSql & "   AND [WTG_在庫照会_実績_在庫回転期間].[作成日時]   = ?"
        xSql = xSql & "   AND [WTG_在庫照会_実績_在庫回転期間].[サーバー名] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)      'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)    '作成日時, varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)      'サーバー名, varchar(20)
        xSql = xSql & " OPTION(RECOMPILE)"
        xParameterList.CommandTimeout = P_CON_SQL_TIMEOUT
        'UPDATE実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCnt, "afInsertWork_MeisaiSearch_Jisseki(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set xParameterList = Nothing
            Exit Function    
        End If
        xParameterList.Clear
        
        
        '-----------------------------------------------------
        ' 仕入入庫分更新
        '-----------------------------------------------------
        xTempTableName = "#temp_tgf480_ShiireIN"
        xStrSet = " SET "
        xSql = ""
        xSql = xSql & "SELECT * INTO " & xTempTableName
        xSql = xSql & "  FROM (SELECT [S_仕入伝票HF].[企業CD]"
        xSql = xSql & "             , [S_仕入伝票HF].[店舗CD]"
        xSql = xSql & "             , [S_仕入伝票HF].[部門CD]" 
        xSql = xSql & "             , [S_仕入伝票MF].[企業食材CD]"
        If apblnCalcFlg_Jisseki Then
            xSql = xSql & "             , SUM(CASE WHEN S_仕入伝票HF.精算仕入日 >= ? THEN 係数 * S_仕入伝票MF.仕入数量     ELSE 0 END) AS 数量"
            Call xParameterList.AddVarchar(apdateTargetDateFrom, 10)            '指定期間From日, varchar(10)
        End If
        If apblnCalcFlg_MaeRiron Then
            xSql = xSql & "             , SUM(CASE WHEN S_仕入伝票HF.精算仕入日 > ISNULL(WTG_在庫照会_実績_在庫回転期間.指定期間開始日直近棚卸日, ?) AND S_仕入伝票HF.精算仕入日 < ? THEN 係数 * S_仕入伝票MF.仕入数量 ELSE 0 END) AS 数量_開始"
            Call xParameterList.AddVarchar(xstrDateFromZenGetsudoLastDate, 10)  '指定日付Fromの月度開始日-1, varchar(10)
            Call xParameterList.AddVarchar(apdateTargetDateFrom, 10)            '指定期間From日, varchar(10)
        End If
        If apblnCalcFlg_AtoRiron Then
            xSql = xSql & "             , SUM(CASE WHEN S_仕入伝票HF.精算仕入日 > ISNULL(WTG_在庫照会_実績_在庫回転期間.指定期間終了日直近棚卸日, ?) THEN 係数 * S_仕入伝票MF.仕入数量 ELSE 0 END) AS 数量_終了"
            Call xParameterList.AddVarchar(xstrDateFromZenGetsudoLastDate, 10)  '指定日付Fromの月度開始日-1, varchar(10)
        End If
        xSql = xSql & "          FROM (SELECT S_仕入伝票HF.企業CD"
        xSql = xSql & "                     , S_仕入伝票HF.店舗CD"
        xSql = xSql & "                     , S_仕入伝票HF.部門CD"
        xSql = xSql & "                     , S_仕入伝票HF.精算仕入日"
        xSql = xSql & "                     , S_仕入伝票HF.企業伝票番号"
        xSql = xSql & "                     , CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END AS 係数"
        xSql = xSql & "                  FROM S_仕入伝票HF WITH (NOLOCK, INDEX(IDX_S_仕入伝票HF8))"
        xSql = xSql & "                 INNER JOIN WTG_在庫照会_店舗部門 WITH (NOLOCK)"
        xSql = xSql & "                    ON WTG_在庫照会_店舗部門.SESSIONID  = ?"
        xSql = xSql & "                   AND WTG_在庫照会_店舗部門.作成日時   = ?"
        xSql = xSql & "                   AND WTG_在庫照会_店舗部門.サーバー名 = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)      'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)    '作成日時, varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)      'サーバー名, varchar(20)
        xSql = xSql & "                   AND WTG_在庫照会_店舗部門.企業CD     = S_仕入伝票HF.企業CD"
        xSql = xSql & "                   AND WTG_在庫照会_店舗部門.店舗CD     = S_仕入伝票HF.店舗CD"
        xSql = xSql & "                   AND WTG_在庫照会_店舗部門.部門CD     = S_仕入伝票HF.部門CD"
        If apintKeihiKamokuKbn = 0 Then
            xSql = xSql & "                 INNER JOIN M_科目 WITH (NOLOCK, INDEX(IDX_M_科目1))"
            xSql = xSql & "                    ON M_科目.企業CD   = S_仕入伝票HF.企業CD"
            xSql = xSql & "                   AND M_科目.科目CD   = S_仕入伝票HF.科目CD"
            xSql = xSql & "                   AND M_科目.経費区分 = 0"
        End If
        xSql = xSql & "                 WHERE S_仕入伝票HF.企業CD = ? "
        xSql = xSql & "                   AND S_仕入伝票HF.精算仕入日 between ? and ? "
        Call xParameterList.AddNumeric(aplngSelKigyoCd, 8, 0)   '企業CD, numeric(8,0)
        Call xParameterList.AddVarchar(apstrDateFromGatsudoFirstDate, 10)    '指定期間From日の月度開始日, varchar(10)
        Call xParameterList.AddVarchar(apdateTargetDateTo, 10)    '指定期間To日, varchar(10)
        xSql = xSql & "               ) S_仕入伝票HF"
        xSql = xSql & "          LEFT JOIN [S_仕入伝票MF] WITH (NOLOCK, INDEX(ID_1_S_仕入伝票MF))"
        xSql = xSql & "            ON S_仕入伝票MF.企業CD = S_仕入伝票HF.企業CD"
        xSql = xSql & "           AND S_仕入伝票MF.企業伝票番号 = S_仕入伝票HF.企業伝票番号"
        xSql = xSql & "         INNER JOIN WTG_在庫照会_食材 WITH (NOLOCK)"
        xSql = xSql & "            ON WTG_在庫照会_食材.SESSIONID  = ?"
        xSql = xSql & "           AND WTG_在庫照会_食材.作成日時   = ?"
        xSql = xSql & "           AND WTG_在庫照会_食材.サーバー名 = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)      'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)    '作成日時, varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)      'サーバー名, varchar(20)
        xSql = xSql & "           AND WTG_在庫照会_食材.企業CD     = S_仕入伝票MF.企業CD"
        xSql = xSql & "           AND WTG_在庫照会_食材.企業食材CD = S_仕入伝票MF.企業食材CD"
        xSql = xSql & "          LEFT JOIN [WTG_在庫照会_実績_在庫回転期間] WITH(NOLOCK)"
        xSql = xSql & "            ON [WTG_在庫照会_実績_在庫回転期間].[SESSIONID]  = ?"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[作成日時]   = ?"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[サーバー名] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)      'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)    '作成日時, varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)      'サーバー名, varchar(20)
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[企業CD]     = [S_仕入伝票HF].[企業CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[店舗CD]     = [S_仕入伝票HF].[店舗CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[部門CD]     = [S_仕入伝票HF].[部門CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[企業食材CD] = [S_仕入伝票MF].[企業食材CD]"
        xSql = xSql & "         GROUP BY"
        xSql = xSql & "               [S_仕入伝票HF].[企業CD]"
        xSql = xSql & "             , [S_仕入伝票HF].[店舗CD]"
        xSql = xSql & "             , [S_仕入伝票HF].[部門CD]"
        xSql = xSql & "             , [S_仕入伝票MF].[企業食材CD]"
        xSql = xSql & "       ) WK"
        xSql = xSql & " OPTION(RECOMPILE)"
        xSql = xSql & ";"
        xSql = xSql & "UPDATE [WTG_在庫照会_実績_在庫回転期間]"
        If apblnCalcFlg_Jisseki Then
            xSql = xSql & "   SET 仕入入庫数                 = ISNULL(TMP_仕入入庫F.[数量],0)"
            xStrSet = ","
        End If
        If apblnCalcFlg_MaeRiron Then
            xSql = xSql & xStrSet & " 指定期間前理論在庫数       = 指定期間前理論在庫数 + ISNULL(TMP_仕入入庫F.数量_開始,0)"
            xStrSet = ","
        End If
        If apblnCalcFlg_AtoRiron Then
            xSql = xSql & xStrSet & " 指定期間終了時理論在庫数   = 指定期間終了時理論在庫数 + ISNULL(TMP_仕入入庫F.数量_終了,0)"
        End If
        xSql = xSql & "  FROM [WTG_在庫照会_実績_在庫回転期間]"
        xSql = xSql & " INNER JOIN " & xTempTableName & " AS TMP_仕入入庫F"
        xSql = xSql & "    ON [TMP_仕入入庫F].[企業CD] = [WTG_在庫照会_実績_在庫回転期間].[企業CD]"
        xSql = xSql & "   AND [TMP_仕入入庫F].[店舗CD] = [WTG_在庫照会_実績_在庫回転期間].[店舗CD]"
        xSql = xSql & "   AND [TMP_仕入入庫F].[部門CD] = [WTG_在庫照会_実績_在庫回転期間].[部門CD]"
        xSql = xSql & "   AND [TMP_仕入入庫F].[企業食材CD] = [WTG_在庫照会_実績_在庫回転期間].[企業食材CD]"
        xSql = xSql & " WHERE [WTG_在庫照会_実績_在庫回転期間].[SESSIONID]  = ?"
        xSql = xSql & "   AND [WTG_在庫照会_実績_在庫回転期間].[作成日時]   = ?"
        xSql = xSql & "   AND [WTG_在庫照会_実績_在庫回転期間].[サーバー名] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)      'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)    '作成日時, varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)      'サーバー名, varchar(20)
        xSql = xSql & " OPTION(RECOMPILE)"
        xParameterList.CommandTimeout = P_CON_SQL_TIMEOUT
        'UPDATE実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCnt, "afInsertWork_MeisaiSearch_Jisseki(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set xParameterList = Nothing
            Exit Function    
        End If
        xParameterList.Clear
        
        
        '-----------------------------------------------------
        ' 生産入庫分更新
        '-----------------------------------------------------
        xTempTableName = "#temp_tgf480_SeisanIN"
        xStrSet = " SET "
        xSql = ""
        xSql = xSql & "SELECT * INTO " & xTempTableName
        xSql = xSql & "  FROM (SELECT [G_生産入庫F].[企業CD]"
        xSql = xSql & "             , [G_生産入庫F].[店舗CD]"
        xSql = xSql & "             , [G_生産入庫F].[部門CD]"
        xSql = xSql & "             , [G_生産入庫F].[企業食材CD]"
        If apblnCalcFlg_Jisseki Then
            xSql = xSql & "             , SUM(CASE WHEN G_生産入庫F.生産日 >= ? THEN G_生産入庫F.入庫数量 ELSE 0 END) AS 数量"
            Call xParameterList.AddVarchar(apdateTargetDateFrom, 10)            '指定期間From日, varchar(10)
        End If
        If apblnCalcFlg_MaeRiron Then
            xSql = xSql & "             , SUM(CASE WHEN G_生産入庫F.生産日 > ISNULL(WTG_在庫照会_実績_在庫回転期間.指定期間開始日直近棚卸日, ?) AND G_生産入庫F.生産日 < ? THEN G_生産入庫F.入庫数量 ELSE 0 END) AS 数量_開始"
            Call xParameterList.AddVarchar(xstrDateFromZenGetsudoLastDate, 10)  '指定日付Fromの月度開始日-1, varchar(10)
            Call xParameterList.AddVarchar(apdateTargetDateFrom, 10)            '指定期間From日, varchar(10)
        End If
        If apblnCalcFlg_AtoRiron Then
            xSql = xSql & "             , SUM(CASE WHEN G_生産入庫F.生産日 > ISNULL(WTG_在庫照会_実績_在庫回転期間.指定期間終了日直近棚卸日, ?) THEN G_生産入庫F.入庫数量 ELSE 0 END) AS 数量_終了"
            Call xParameterList.AddVarchar(xstrDateFromZenGetsudoLastDate, 10)  '指定日付Fromの月度開始日-1, varchar(10)
        End If
        xSql = xSql & "          FROM [G_生産入庫F] WITH (NOLOCK, INDEX(IDX_G_生産入庫F1))"
        xSql = xSql & "         INNER JOIN [WTG_在庫照会_実績_在庫回転期間] WITH(NOLOCK)"
        xSql = xSql & "            ON [WTG_在庫照会_実績_在庫回転期間].[SESSIONID] = ?"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[作成日時] = ?"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[サーバー名] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)           'サーバー名, varchar(20)
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[企業CD] = [G_生産入庫F].[企業CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[店舗CD] = [G_生産入庫F].[店舗CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[部門CD] = [G_生産入庫F].[部門CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[企業食材CD] = [G_生産入庫F].[企業食材CD]"
        xSql = xSql & "         WHERE [G_生産入庫F].[企業CD] = ?"
        xSql = xSql & "           AND [G_生産入庫F].[生産日] BETWEEN ? AND ? "
        Call xParameterList.AddNumeric(aplngSelKigyoCd, 8, 0)             '企業CD, numeric(8,0)
        Call xParameterList.AddVarchar(apstrDateFromGatsudoFirstDate, 10) '指定期間From日の月度開始日, varchar(10)
        Call xParameterList.AddVarchar(apdateTargetDateTo, 10)            '指定期間To日, varchar(10)
        xSql = xSql & "         GROUP BY"
        xSql = xSql & "               [G_生産入庫F].[企業CD]"
        xSql = xSql & "             , [G_生産入庫F].[店舗CD]"
        xSql = xSql & "             , [G_生産入庫F].[部門CD]"
        xSql = xSql & "             , [G_生産入庫F].[企業食材CD]"
        xSql = xSql & "       ) WK"
        xSql = xSql & " OPTION(RECOMPILE)"
        xSql = xSql & ";"
        xSql = xSql & "UPDATE [WTG_在庫照会_実績_在庫回転期間]"
        If apblnCalcFlg_Jisseki Then
            xSql = xSql & "   SET 生産入庫数                 = ISNULL(TMP_生産入庫F.[数量],0)"
            xStrSet = ","
        End If
        If apblnCalcFlg_MaeRiron Then
            xSql = xSql & xStrSet & " 指定期間前理論在庫数       = 指定期間前理論在庫数 + ISNULL(TMP_生産入庫F.数量_開始,0)"
        End If
        If apblnCalcFlg_AtoRiron Then
            xSql = xSql & xStrSet & " 指定期間終了時理論在庫数   = 指定期間終了時理論在庫数 + ISNULL(TMP_生産入庫F.数量_終了,0)"

        End If
        xSql = xSql & "  FROM [WTG_在庫照会_実績_在庫回転期間]"
        xSql = xSql & " INNER JOIN " & xTempTableName & " AS TMP_生産入庫F "
        xSql = xSql & "    ON [TMP_生産入庫F].[企業CD] = [WTG_在庫照会_実績_在庫回転期間].[企業CD]"
        xSql = xSql & "   AND [TMP_生産入庫F].[店舗CD] = [WTG_在庫照会_実績_在庫回転期間].[店舗CD]"
        xSql = xSql & "   AND [TMP_生産入庫F].[部門CD] = [WTG_在庫照会_実績_在庫回転期間].[部門CD]"
        xSql = xSql & "   AND [TMP_生産入庫F].[企業食材CD] = [WTG_在庫照会_実績_在庫回転期間].[企業食材CD]"
        xSql = xSql & " WHERE [WTG_在庫照会_実績_在庫回転期間].[SESSIONID]  = ?"
        xSql = xSql & "   AND [WTG_在庫照会_実績_在庫回転期間].[作成日時]   = ?"
        xSql = xSql & "   AND [WTG_在庫照会_実績_在庫回転期間].[サーバー名] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)      'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)    '作成日時, varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)      'サーバー名, varchar(20)
        xSql = xSql & " OPTION(RECOMPILE)"
        xParameterList.CommandTimeout = P_CON_SQL_TIMEOUT
        'UPDATE実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCnt, "afInsertWork_MeisaiSearch_Jisseki(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set xParameterList = Nothing
            Exit Function    
        End If
        xParameterList.Clear
        
        '-----------------------------------------------------
        ' 廃棄出庫分更新
        '-----------------------------------------------------
        xStrSet = " SET "
        xSql = ""
        xSql = xSql & "UPDATE [WTG_在庫照会_実績_在庫回転期間]"
        If apblnCalcFlg_Jisseki Then
            xSql = xSql & "   SET 廃棄出庫数                 = ISNULL(TMP_廃棄出庫F.[数量],0)"
            xStrSet = ","
        End If
        If apblnCalcFlg_MaeRiron Then
            xSql = xSql & xStrSet & " 指定期間前理論在庫数       = 指定期間前理論在庫数 - ISNULL(TMP_廃棄出庫F.数量_開始,0)"
            xStrSet = ","
        End If
        If apblnCalcFlg_AtoRiron Then
            xSql = xSql & xStrSet & " 指定期間終了時理論在庫数   = 指定期間終了時理論在庫数 - ISNULL(TMP_廃棄出庫F.数量_終了,0)"
        End If
        xSql = xSql & "  FROM [WTG_在庫照会_実績_在庫回転期間]"
        xSql = xSql & " INNER JOIN ( "
        xSql = xSql & "        SELECT [G_食材廃棄F].[企業CD]"
        xSql = xSql & "             , [G_食材廃棄F].[店舗CD]"
        xSql = xSql & "             , [G_食材廃棄F].[部門CD]"
        xSql = xSql & "             , [G_食材廃棄F].[企業食材CD]"
        If apblnCalcFlg_Jisseki Then
            xSql = xSql & "             , SUM(CASE WHEN G_食材廃棄F.廃棄日 >= ? THEN G_食材廃棄F.廃棄数量 ELSE 0 END) AS 数量"
            Call xParameterList.AddVarchar(apdateTargetDateFrom, 10)            '指定期間From日, varchar(10)
        End If
        If apblnCalcFlg_MaeRiron Then
            xSql = xSql & "             , SUM(CASE WHEN G_食材廃棄F.廃棄日 > ISNULL(WTG_在庫照会_実績_在庫回転期間.指定期間開始日直近棚卸日, ?) AND G_食材廃棄F.廃棄日 < ? THEN G_食材廃棄F.廃棄数量 ELSE 0 END) AS 数量_開始"
            Call xParameterList.AddVarchar(xstrDateFromZenGetsudoLastDate, 10)  '指定日付Fromの月度開始日-1, varchar(10)
            Call xParameterList.AddVarchar(apdateTargetDateFrom, 10)            '指定期間From日, varchar(10)
        End If
        If apblnCalcFlg_AtoRiron Then
            xSql = xSql & "             , SUM(CASE WHEN G_食材廃棄F.廃棄日 > ISNULL(WTG_在庫照会_実績_在庫回転期間.指定期間終了日直近棚卸日, ?) THEN G_食材廃棄F.廃棄数量 ELSE 0 END) AS 数量_終了"
            Call xParameterList.AddVarchar(xstrDateFromZenGetsudoLastDate, 10)  '指定日付Fromの月度開始日-1, varchar(10)
        End If
        xSql = xSql & "          FROM [G_食材廃棄F] WITH(NOLOCK, INDEX(IDX_G_食材廃棄F3))"
        xSql = xSql & "         INNER JOIN [WTG_在庫照会_実績_在庫回転期間] WITH(NOLOCK)"
        xSql = xSql & "            ON [WTG_在庫照会_実績_在庫回転期間].[SESSIONID] = ?"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[作成日時] = ?"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[サーバー名] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)           'サーバー名, varchar(20)
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[企業CD] = [G_食材廃棄F].[企業CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[店舗CD] = [G_食材廃棄F].[店舗CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[部門CD] = [G_食材廃棄F].[部門CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績_在庫回転期間].[企業食材CD] = [G_食材廃棄F].[企業食材CD]"
        xSql = xSql & "         WHERE [G_食材廃棄F].[企業CD] = ?"
        xSql = xSql & "           AND [G_食材廃棄F].[廃棄日] BETWEEN ? AND ?"
        Call xParameterList.AddNumeric(aplngSelKigyoCd, 8, 0)             '企業CD, numeric(8,0)
        Call xParameterList.AddVarchar(apstrDateFromGatsudoFirstDate, 10) '指定期間From日の月度開始日, varchar(10)
        Call xParameterList.AddVarchar(apdateTargetDateTo, 10)            '指定期間To日, varchar(10)
        xSql = xSql & "         GROUP BY"
        xSql = xSql & "               [G_食材廃棄F].[企業CD]"
        xSql = xSql & "             , [G_食材廃棄F].[店舗CD]"
        xSql = xSql & "             , [G_食材廃棄F].[部門CD]"
        xSql = xSql & "             , [G_食材廃棄F].[企業食材CD]"
        xSql = xSql & "       ) AS TMP_廃棄出庫F "
        xSql = xSql & "    ON [TMP_廃棄出庫F].[企業CD] = [WTG_在庫照会_実績_在庫回転期間].[企業CD]"
        xSql = xSql & "   AND [TMP_廃棄出庫F].[店舗CD] = [WTG_在庫照会_実績_在庫回転期間].[店舗CD]"
        xSql = xSql & "   AND [TMP_廃棄出庫F].[部門CD] = [WTG_在庫照会_実績_在庫回転期間].[部門CD]"
        xSql = xSql & "   AND [TMP_廃棄出庫F].[企業食材CD] = [WTG_在庫照会_実績_在庫回転期間].[企業食材CD]"
        xSql = xSql & " WHERE [WTG_在庫照会_実績_在庫回転期間].[SESSIONID]  = ?"
        xSql = xSql & "   AND [WTG_在庫照会_実績_在庫回転期間].[作成日時]   = ?"
        xSql = xSql & "   AND [WTG_在庫照会_実績_在庫回転期間].[サーバー名] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)      'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)    '作成日時, varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)      'サーバー名, varchar(20)
        xSql = xSql & " OPTION(RECOMPILE)"
        xParameterList.CommandTimeout = P_CON_SQL_TIMEOUT
        'UPDATE実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCnt, "afInsertWork_MeisaiSearch_Jisseki(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set xParameterList = Nothing
            Exit Function    
        End If
        xParameterList.Clear        
    End If
    
    
    '-----------------------------------------------------
    ' 理論在庫、棚卸金額更新
    '-----------------------------------------------------
    If apblnCalcFlg_MaeRiron Or apblnCalcFlg_AtoRiron Then
        xStrSet = " SET "
        xSql = ""
        xSql = xSql & "UPDATE [WTG_在庫照会_実績_在庫回転期間]"
        If apblnCalcFlg_MaeRiron Then
            xSql = xSql & "   SET 指定期間前理論在庫数   = 指定期間前理論在庫数   + IsNull(指定期間開始日直近棚卸数, 指定月度前月末棚卸数)"
            xStrSet = ","
        End If
        If apblnCalcFlg_AtoRiron Then
            xSql = xSql & xStrSet & " 指定期間終了時理論在庫数   = 指定期間終了時理論在庫数   + IsNull(指定期間終了日直近棚卸数, 指定月度前月末棚卸数)"
        End If
        xSql = xSql & " WHERE [WTG_在庫照会_実績_在庫回転期間].[SESSIONID]  = ?"
        xSql = xSql & "   AND [WTG_在庫照会_実績_在庫回転期間].[作成日時]   = ?"
        xSql = xSql & "   AND [WTG_在庫照会_実績_在庫回転期間].[サーバー名] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)      'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)    '作成日時, varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)      'サーバー名, varchar(20)
        xSql = xSql & " OPTION(RECOMPILE)"
        xParameterList.CommandTimeout = P_CON_SQL_TIMEOUT
        'UPDATE実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCnt, "afInsertWork_MeisaiSearch_Jisseki(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set xParameterList = Nothing
            Exit Function    
        End If
        xParameterList.Clear
    End If
    
    Set xParameterList = Nothing
    
    afUpdateWork_JissekiData_ZaikoKaitenKikan = True
End Function

Function afUpdateWork_MeisaiSearch_ZaikoKaitenKikan()
'************************************************************************
'*  関数名      : Function afUpdateWork_MeisaiSearch_ZaikoKaitenKikan
'*  機能概要    : 在庫回転期間検索実行時の更新処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'***********************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCnt
    Dim xResultCode
    Dim xNumOfDays
    afUpdateWork_MeisaiSearch_ZaikoKaitenKikan = False
    
    Set xParameterList = New ParameterList
    apdateTargetDateFrom        = apRequestDataMap.GetStr("hidTargetDateFrom")
    apdateTargetDateTo          = apRequestDataMap.GetStr("hidTargetDateTo")

    xNumOfDays = DateDiff("d", apdateTargetDateFrom, apdateTargetDateTo) + 1
    
    xSql = ""
    xSql = xSql & " UPDATE [WTG_在庫照会_実績]"
    xSql = xSql & " SET"
    xSql = xSql & " 在庫回転期間 = ISNULL( CASE WHEN [WTG_在庫照会_実績].[棚卸数] IS NULL THEN [WTG_在庫照会_実績].[指定期間終了時理論在庫数] ELSE [WTG_在庫照会_実績].[棚卸数] END / NULLIF("
    xSql = xSql & " (CASE WHEN [WTG_在庫照会_店舗部門].[店舗区分] <> 2"
    xSql = xSql & " THEN [WTG_在庫照会_実績_在庫回転期間].[売上出庫数]"
    xSql = xSql & " ELSE [WTG_在庫照会_実績_在庫回転期間].[振替出庫数]"
    xSql = xSql & " END + [WTG_在庫照会_実績_在庫回転期間].[生産出庫数] +" 
    xSql = xSql & " CASE WHEN WTG_在庫照会_実績_在庫回転期間.棚卸数 IS NULL"
    xSql = xSql & " THEN WTG_在庫照会_実績_在庫回転期間.指定期間前理論在庫数 + WTG_在庫照会_実績_在庫回転期間.仕入入庫数 + WTG_在庫照会_実績_在庫回転期間.振替入庫数 + WTG_在庫照会_実績_在庫回転期間.生産入庫数 - WTG_在庫照会_実績_在庫回転期間.振替出庫数 - WTG_在庫照会_実績_在庫回転期間.売上出庫数 - WTG_在庫照会_実績_在庫回転期間.生産出庫数 - WTG_在庫照会_実績_在庫回転期間.廃棄出庫数 - WTG_在庫照会_実績_在庫回転期間.指定期間終了時理論在庫数"
    xSql = xSql & " ELSE WTG_在庫照会_実績_在庫回転期間.指定期間終了時理論在庫数 - WTG_在庫照会_実績_在庫回転期間.棚卸数 END)"

    xSql = xSql & " / " & xNumOfDays & ",0),0)"

    'FROM 
    xSql = xSql & " FROM [WTG_在庫照会_実績]"

    'LEFT JOIN WTG_在庫照会_実績_在庫回転期間
    xSql = xSql & " LEFT JOIN WTG_在庫照会_実績_在庫回転期間"
    xSql = xSql & "    ON [WTG_在庫照会_実績_在庫回転期間].[SESSIONID] = [WTG_在庫照会_実績].[SESSIONID]"
    xSql = xSql & "   AND [WTG_在庫照会_実績_在庫回転期間].[作成日時] = [WTG_在庫照会_実績].[作成日時]"
    xSql = xSql & "   AND [WTG_在庫照会_実績_在庫回転期間].[サーバー名] = [WTG_在庫照会_実績].[サーバー名]"
    xSql = xSql & "   AND [WTG_在庫照会_実績_在庫回転期間].[企業CD] = [WTG_在庫照会_実績].[企業CD]"
    xSql = xSql & "   AND [WTG_在庫照会_実績_在庫回転期間].[店舗CD] = [WTG_在庫照会_実績].[店舗CD]"
    xSql = xSql & "   AND [WTG_在庫照会_実績_在庫回転期間].[部門CD] = [WTG_在庫照会_実績].[部門CD]"
    xSql = xSql & "   AND [WTG_在庫照会_実績_在庫回転期間].[企業食材CD] = [WTG_在庫照会_実績].[企業食材CD]"    

    'INNER JOIN WTG_在庫照会_店舗部門
    xSql = xSql & " INNER JOIN [WTG_在庫照会_店舗部門] WITH(NOLOCK, INDEX(PK_WTG_在庫照会_店舗部門)) "
    xSql = xSql & "    ON [WTG_在庫照会_店舗部門].[SESSIONID] = [WTG_在庫照会_実績].[SESSIONID]"
    xSql = xSql & "   AND [WTG_在庫照会_店舗部門].[作成日時] = [WTG_在庫照会_実績].[作成日時]"
    xSql = xSql & "   AND [WTG_在庫照会_店舗部門].[サーバー名] = [WTG_在庫照会_実績].[サーバー名]"
    xSql = xSql & "   AND [WTG_在庫照会_店舗部門].[企業CD] = [WTG_在庫照会_実績].[企業CD]"
    xSql = xSql & "   AND [WTG_在庫照会_店舗部門].[店舗CD] = [WTG_在庫照会_実績].[店舗CD]"
    xSql = xSql & "   AND [WTG_在庫照会_店舗部門].[部門CD] = [WTG_在庫照会_実績].[部門CD]"
    
    'WHERE句
    xSql = xSql & " WHERE [WTG_在庫照会_実績].[SESSIONID]  = ?"
    xSql = xSql & " AND [WTG_在庫照会_実績].[作成日時]   = ?"
    xSql = xSql & " AND [WTG_在庫照会_実績].[サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)           'サーバー名, varchar(20)

    xParameterList.CommandTimeout = P_CON_SQL_TIMEOUT
    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCnt, "afUpdateWork_MeisaiSearch_ZaikoKaitenKikan(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function    
    End If

    Set xParameterList = Nothing

    afUpdateWork_MeisaiSearch_ZaikoKaitenKikan = True
End Function

Function afExistZaikoControlMaster(xlngLogonKigyoCd)
'************************************************************************
'*  関数名      : Function afExistZaikoControlMaster()
'*  機能概要    : 在庫ｺﾝﾄﾛｰﾙマスタの存在チェック
'*  引数        : xlngLogonKigyoCd : ログオン企業CD
'*  戻り値      : True:存在する False:存在しない
'*  備考        : ﾃﾞｰﾀ移行済ﾌﾗｸﾞ=0の場合はFalse
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xParameterList
    Dim xSql
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode
        
    afExistZaikoControlMaster = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & "  [締年月]"
    xSql = xSql & " FROM [M_在庫ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM "
    xSql = xSql & "("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, xlngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, "0", "0", xParameterList)
    xSql = xSql & ") AS WK_店舗"
    xSql = xSql & " WHERE WK_店舗.企業CD = [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD]"
    xSql = xSql & ")"   
    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetZaikoControlMaster(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afExistZaikoControlMaster = True
    Case SQL_DATA_NONE
        apintDefault_ErrCd = 6
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

    Set xParameterList = Nothing

End Function

Function afGetZaikoControlMaster(vselKigyoCd)
'************************************************************************
'*  関数名      : Function afGetZaikoControlMaster()
'*  機能概要    : 在庫ｺﾝﾄﾛｰﾙマスタの棚卸実施区分取得処理
'*  引数        : vselKigyoCd : 選択企業CD
'*  戻り値      : True:存在する False:存在しない
'*  備考        : ﾃﾞｰﾀ移行済ﾌﾗｸﾞ=0の場合はFalse
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xParameterList
    Dim xSql
    Dim xIdx
    Dim xResultCode
    Dim xFrom
    Dim xTo
    Dim xintFcMode
    afGetZaikoControlMaster = False

    Set xParameterList = New ParameterList
    If vselKigyoCd = aplngLogonKigyoCd Then
        xintFcMode = apintFcMode
    Else 
        xintFcMode = G_CON_FC_MODE_NORMAL
    End If
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & "  [締年月]"
    xSql = xSql & ", [棚卸実施区分]"
    xSql = xSql & ", [経費科目在庫計上区分]"
    xSql = xSql & ", [ﾃﾞｰﾀ移行済ﾌﾗｸﾞ]"
    xSql = xSql & ", [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD]"
    xSql = xSql & ", [M_企業].[決算日]"
    xSql = xSql & ", [M_企業].[月度ﾌﾗｸﾞ]"
    xSql = xSql & ",LEFT(CONVERT(varchar, DATEADD(month, 2, [締年月] + '/01'), 111), 10)"
    xSql = xSql & ", MIN([表示順]) AS 表示順"
    xSql = xSql & ", '' AS 開始日"
    xSql = xSql & ", '' AS 終了日"  
    xSql = xSql & ", [M_在庫ｺﾝﾄﾛｰﾙ].[単価計算区分] "  
    xSql = xSql & " FROM [M_在庫ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN M_企業"
    xSql = xSql & " ON M_企業.企業CD = [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD]"
    xSql = xSql & " INNER JOIN "
    xSql = xSql & "("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintFcMode, vselKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, "0", "0", xParameterList)
    xSql = xSql & ") AS WK_店舗"
    xSql = xSql & " ON WK_店舗.企業CD = [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD]"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD]"
    xSql = xSql & ",[M_在庫ｺﾝﾄﾛｰﾙ].[締年月]"
    xSql = xSql & ",[M_在庫ｺﾝﾄﾛｰﾙ].[棚卸実施区分]"
    xSql = xSql & ",[M_在庫ｺﾝﾄﾛｰﾙ].[経費科目在庫計上区分]"
    xSql = xSql & ",[M_在庫ｺﾝﾄﾛｰﾙ].[ﾃﾞｰﾀ移行済ﾌﾗｸﾞ]"
    xSql = xSql & ",[M_在庫ｺﾝﾄﾛｰﾙ].[単価計算区分]"
    xSql = xSql & ",[M_企業].[決算日]"
    xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"

    xSql = xSql & " ORDER BY 表示順"
    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apintZaikoControlCnt, aparrZaikoControlTbl, "afGetZaikoControlMaster(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        If CInt(aparrZaikoControlTbl(3, 0)) <> 0 Then
            apstrShimeNengetsu       = aparrZaikoControlTbl(0, 0)
            apintTanaoroshiJisshiKbn = CInt(aparrZaikoControlTbl(1, 0))
            apintKeihiKamokuKbn      = CInt(aparrZaikoControlTbl(2, 0))
            '在庫回転期間From,To日を取得
            For xIdx = 0 To UBound(aparrZaikoControlTbl,2)
                Call csGetGetudoDate(aparrZaikoControlTbl(7, xIdx), aparrZaikoControlTbl(5, xIdx), aparrZaikoControlTbl(6, xIdx), xFrom, xTo)
                    
                aparrZaikoControlTbl(9, xIdx) = xFrom
                aparrZaikoControlTbl(10, xIdx) = xTo
            Next
            apintTankaKeisanKbn      = CInt(aparrZaikoControlTbl(11, 0))
            afGetZaikoControlMaster = True
        Else
            apintDefault_ErrCd = 6
        End If
    Case SQL_DATA_NONE
        apintDefault_ErrCd = 6
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

    Set xParameterList = Nothing

End Function

Function afWrapFunc(ByVal vColumeName, ByVal vWrapType)
'************************************************************************
'*  関数名      : Function afWrapSum
'*  機能概要    : vColumeNameをvWrapTypeに応じたＳＱＬ関数で囲んで返却する
'*  引数        : ByVal vColumeName : 項目名
'*              : ByVal vWrapType   : 囲み方指定
'*  戻り値      : SQL文字列
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
    Select Case vWrapType
    Case 1 '集計あり・四捨五入なしの場合
        afWrapFunc = "SUM(" & vColumeName & ")"
    Case 2 '集計あり・四捨五入（金額）ありの場合
        afWrapFunc = "ROUND(SUM(" & vColumeName & "), -3)"
    Case 3 '集計あり・四捨五入（数）ありの場合
        afWrapFunc = "ROUND(SUM(" & vColumeName & "), 0)"
    Case 4 '集計なし・四捨五入（金額）ありの場合
        afWrapFunc = "ROUND(" & vColumeName & ", -3)"
    Case 5 '集計なし・四捨五入（数）ありの場合
        afWrapFunc = "ROUND(" & vColumeName & ", 0)"
    Case Else
        afWrapFunc = vColumeName
    End Select
End Function

Function afFormatShiteiKikan(ByVal vintDateKbn, ByVal vstrDateFrom, ByVal vstrDateTo)
'************************************************************************
'*  関数名      : Function afFormatShiteiKikan
'*  機能概要    : 表示指定期間フォーマット
'*  引数        : vintDateKbn  : 対象期間指定範囲
'*              : vstrDateFrom : 対象期間From
'*              : vstrDateTo   : 対象期間To
'*  戻り値      : 指定期間
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'************************************************************************
    Dim xstrShiteiKikan

    Select Case vintDateKbn
    Case P_CON_KIKAN_SINGLE_MONTH
        xstrShiteiKikan = Left(vstrDateTo,4) & "年" & Mid(vstrDateTo,6,2) & "月度" & "(" 
        xstrShiteiKikan = xstrShiteiKikan & cfFormatDateNengappi(vstrDateFrom) & "(" & WeekDayName(Weekday(vstrDateFrom), True) & ")"
        xstrShiteiKikan = xstrShiteiKikan & "～" & cfFormatDateNengappi(vstrDateTo) & "(" & WeekDayName(Weekday(vstrDateTo), True) & ")"
        xstrShiteiKikan = xstrShiteiKikan & ")"
    Case P_CON_KIKAN_SINGLE_DATE
        xstrShiteiKikan = cfFormatDateNengappi(vstrDateFrom) & "(" & WeekDayName(Weekday(vstrDateFrom), True) & ")"
    Case P_CON_KIKAN_RANGE
        xstrShiteiKikan = cfFormatDateNengappi(vstrDateFrom) & "(" & WeekDayName(Weekday(vstrDateFrom), True) & ")"
       xstrShiteiKikan = xstrShiteiKikan & "～" & cfFormatDateNengappi(vstrDateTo) & "(" & WeekDayName(Weekday(vstrDateTo), True) & ")"
    End Select 
    
    afFormatShiteiKikan = xstrShiteiKikan
End Function
%>
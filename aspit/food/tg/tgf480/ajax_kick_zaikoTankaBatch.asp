<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->          <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"--> <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->   <% 'マルチデバイス対応 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tgf480/const.asp"-->
<!--#INCLUDE FILE="../tgf480/default_dim.asp"-->
<!--#INCLUDE FILE="../tgf480/default_vbs.asp"-->
<!--#INCLUDE FILE="../tgf480/default_vbsfunction.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : ajax_kick_zaikoTankaBatch.asp
'*  機能概要    : 在庫単価計算共通バッチを実行する。待ち合わせも担う。
'*  備考        : 以下の流れで処理する。
'*              : 【バッチ実行時】
'*              :   ①W_在庫単価計算対象 に登録
'*              :   ②W_バッチ実行経過 に登録
'*              :   ③在庫単価計算共通バッチ を実行
'*              : 【バッチ待ち合わせ時】
'*              :   ①W_バッチ実行経過 の処理ステータスを取得
'*              :   ②処理ステータスを返却
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************


    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName              = apRequestDataMap.GetStr("strLogName")
    apstrLogName              = apRequestDataMap.GetStr("strLogName")
    apintFcMode               = apRequestDataMap.GetInt("intFcMode", 0)
    apdateTargetDateFrom      = cfFormatDateYMD(apRequestDataMap.GetStr("hidTargetDateFrom"))
    apstrShimeNengetsu        = apRequestDataMap.GetStr("hidZaikoShimeNengetsu")
    apstrSelShokuzaiBunrui    = apRequestDataMap.GetStrNullToDefault("idDaiChuBunruiSelector","0")
    apintShokuzaiCodeMethod   = apRequestDataMap.GetInt("intShokuzaiCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrShokuzaiCode         = apRequestDataMap.GetStr("strShokuzaiCode")
    apstrShokuzaiCodeFrom     = apRequestDataMap.GetStr("strShokuzaiCodeFrom")
    apstrShokuzaiCodeTo       = apRequestDataMap.GetStr("strShokuzaiCodeTo")
    apstrShokuzaiName         = apRequestDataMap.GetStr("strShokuzaiName")
    apintHanseihinKbn         = apRequestDataMap.GetInt("rdoHanSeihinKubun", P_CON_HANSEIHIN_KBN_ALL)
    apintLossKbn              = apRequestDataMap.GetInt("rdoLossKubun", 0)
    apstrExeKickDateTime      = apRequestDataMap.GetStrNullToDefault("strExeKickDateTime", cfSetDatetimeMilliSec())

    '処理モード毎に異なる
    apintShoriMode            = apRequestDataMap.GetLng("intShoriMode", 0)
    Select Case apintShoriMode
    Case P_CON_SHORI_MODE_ZAIKOKAITEN  '在庫回転期間画面
        aplngSelKigyoCd           = apRequestDataMap.GetLng("idKigyoSelector",0)
        apstrTargetTenpoBumonList = apRequestDataMap.GetStr("strTenpoBumonList")
        apdateKijun               = apRequestDataMap.GetStr("hidKijunDate")
        If apRequestDataMap.GetInt("hidSenniFlg", 0) = 1 Then
            apintKijunTenpo           = apRequestDataMap.GetInt("hidKijunTenpo",0)
            apintKijunBumon           = apRequestDataMap.GetInt("hidKijunBumon",0)
        Else 
            apintKijunTenpo           = apRequestDataMap.GetInt("idTenpoSelector",0)
            apintKijunBumon           = apRequestDataMap.GetInt("idBumonSelector",0)
        End If

    Case P_CON_SHORI_MODE_LOSSRATE     'ロス率画面
        aplngSelKigyoCd       = apRequestDataMap.GetLng("idKigyoSelector", aplngLogonKigyoCd)
        apstrSelBumon         = apRequestDataMap.GetStrNullToDefault("idBumonSelector", "0")
        apstrSelChiku         = apRequestDataMap.GetStrNullToDefault("idChikuSelector","0")
        apstrSelGyotai        = apRequestDataMap.GetStrNullToDefault("idGyotaiSelector","0")
        apstrSelTenpo         = apRequestDataMap.GetStrNullToDefault("idTenpoSelector", "0")

    Case P_CON_SHORI_MODE_NYUSHUKKO    '入出庫画面
        aplngSelKigyoCd       = apRequestDataMap.GetLng("idKigyoSelector", aplngLogonKigyoCd)
        apstrSelBumon         = apRequestDataMap.GetStrNullToDefault("idBumonSelector", "0")
        apstrSelChiku         = apRequestDataMap.GetStrNullToDefault("idChikuSelector","0")
        apstrSelGyotai        = apRequestDataMap.GetStrNullToDefault("idGyotaiSelector","0")
        apstrSelTenpo         = apRequestDataMap.GetStrNullToDefault("idTenpoSelector", "0")
        apintPreShoriMode     = apRequestDataMap.GetInt("intPreShoriMode", 0)

    End Select
     

    '--------------------------------------------------------
    ' 初期値設定
    '--------------------------------------------------------
    apstrShimeNextNengetsu    = Left(FormatDateTime(DateAdd("m", 1, apstrShimeNengetsu)),7)

    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL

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
        apintResultCode = G_CON_RESULT_CODE_NG
    End If

    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Call asCreateJSON()
    Set apRequestDataMap = Nothing

Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xCount          'W_在庫単価計算対象 登録件数
    
    '・引継パラメータ
    Dim xblnIsKick     'true：バッチ実行、false：待ち合わせ
    
    '--------------------------------------------------------
    ' 初期値
    '--------------------------------------------------------
    xCount = 0

    '--------------------------------------------------------
    ' 引継値取得
    '--------------------------------------------------------
    xblnIsKick            = apRequestDataMap.GetBool("blnIsKick")


    If xblnIsKick Then
        'バッチ実行
        

        '--------------------------------------------------------
        ' W_在庫単価計算対象 登録
        '--------------------------------------------------------
        If Not afInsertWork_ZaikoTankaWorkData(xCount) Then
            Exit Sub
        End If
        
        If xCount > 0  Then
            '--------------------------------------------------------
            ' W_バッチ実行経過 登録
            '--------------------------------------------------------
            If Not afInsertWBatchExecutionProgress() Then
                Exit Sub
            End If
        
            '--------------------------------------------------------
            ' バッチ起動
            '--------------------------------------------------------
            If Not afKickZaikoTankaBatch() Then
                Exit Sub
            End If
        
            apintResultCode = P_CON_RESULT_CODE_BATCH_PROCESSING_WAIT
    
        End If
    Else
        '待ち合わせ
    
        '--------------------------------------------------------
        ' W_バッチ実行経過 取得
        '--------------------------------------------------------
        If Not afGetShoriStatus() Then
            Exit Sub
        End If

    End If

End Sub


Function afInsertWork_ZaikoTankaWorkData(ByRef rWorkCount)
'************************************************************************
'*  関数名      : Function afInsertWork_ZaikoTankaWorkData
'*  機能概要    : 検索結果を[W_在庫単価計算対象]に登録
'*  引数        : ByRef rWorkCount [W_在庫単価計算対象]登録件数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ★ コピー元：afInsertWork_MeisaiSearch
'*              : ★ 以下の点以外、コピー元とロジックが変わらないこと！！
'*              :    ・ワーク登録先   ：[W_在庫単価計算対象]
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************

    afInsertWork_ZaikoTankaWorkData = False
    
    '事前削除処理
    If Not afDeleteWZaikoTankaCalculateTarget() Then
        Exit Function
    End If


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
    apstrKijunGatsudoFirstDate   = apstrDateFromGatsudoFirstDate

    If Not afGetZaikoControlMaster(aplngSelKigyoCd) Then
        Exit Function
    End If
    
    ' ★コピー元差分★ 単価計算区分＝月別総平均単価 または 先入先出法単価 の場合
    If apintTankaKeisanKbn = 1 Or apintTankaKeisanKbn = 3 Then 
    
        ' ★コピー元差分★ 当月または翌月の参照の場合
        If apstrShimeNengetsu < apstrGatsudoDateFrom Then 

            '★コピー元差分★ WTG_在庫照会_店舗部門への登録なし

            '★コピー元差分★ WTG_在庫照会_食材への登録なし

            '★コピー元差分★ W_在庫単価計算対象に登録（afInsertWork_MeisaiSearch_Jissekiで参照されるデータを登録）
            If Not afInsertWork_ZaikoTankaWorkData_Jisseki(rWorkCount) Then
                Exit Function
            End If

        End If
    End If
    
    afInsertWork_ZaikoTankaWorkData = True
    
End Function


Function afDeleteWZaikoTankaCalculateTarget()
'************************************************************************
'*  関数名      : Function afDeleteWZaikoTankaCalculateTarget()
'*  機能概要    : [W_在庫単価計算対象]事前削除処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWZaikoTankaCalculateTarget = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [W_在庫単価計算対象]"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    Call xParameterList.AddVarchar(apstrExeKickDateTime, 26)    '作成日時, varchar(26)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID, varchar(60)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWZaikoTankaCalculateTarget(ajax_kick_zaikoTankaBatch.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    afDeleteWZaikoTankaCalculateTarget = True

End Function


Function afInsertWork_ZaikoTankaWorkData_Jisseki(ByRef rWorkCount)
'************************************************************************
'*  関数名      : Function afInsertWork_ZaikoTankaWorkData_Jisseki()
'*  機能概要    : [W_在庫単価計算対象]登録処理
'*  引数        : rWorkCount       : [W_在庫単価計算対象]登録件数(OUT)
'*  備考        : ★ 参考：afInsertWork_MeisaiSearch -> afInsertWork_MeisaiSearch_Jisseki
'*              :    ・WTG_在庫照会_店舗部門 と WTG_在庫照会_食材 に登録予定の店舗を絞り込む
'*              :    ・vbs_vbscript_zaikoshokai.asp -> cfCalcRironZanRange にて参照されるG_在庫Fを絞り込む
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    Dim xarrTenpoBumonTbl
    Dim xIdx
    Dim xSelChikuTbl
    Dim xSelGyotaiTbl
    Dim xSelTenpoTbl
    Dim xSelBumonTbl
    Dim xSelDaiChuBunruiTbl
    Dim xTemp
    Dim xTempTbl
    Dim xstrArrTemp
    Dim xTenpoCd
    Dim xObjArgument

    afInsertWork_ZaikoTankaWorkData_Jisseki = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [W_在庫単価計算対象] ("
    xSql = xSql & "  [作成日時]"
    xSql = xSql & "  , [AspitID]"
    xSql = xSql & "  , [企業CD]"
    xSql = xSql & "  , [店舗CD]"
    xSql = xSql & "  , [部門CD]"
    xSql = xSql & "  , [企業食材CD]"
    xSql = xSql & "  , [当月翌月フラグ]"
    xSql = xSql & "  , [計算対象区分]"
    xSql = xSql & " ) "
    xSql = xSql & " SELECT ? AS [作成日時] "
    xSql = xSql & "      , ? AS [AspitID] "
    Call xParameterList.AddVarchar(apstrExeKickDateTime, 26)    '作成日時, varchar(26)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID, varchar(60)
    xSql = xSql & "      ,[G_在庫F].[企業CD]"
    xSql = xSql & "      ,[G_在庫F].[店舗CD]"
    xSql = xSql & "      ,[G_在庫F].[部門CD]"
    xSql = xSql & "      ,[G_在庫F].[企業食材CD]"
    If apstrShimeNextNengetsu >= apstrGatsudoDateFrom Then
        xSql = xSql & "  ,0 AS [当月翌月フラグ]"
    Else
        xSql = xSql & "  ,1 AS [当月翌月フラグ]"
    End If
    If apintTankaKeisanKbn = 1 Then
        xSql = xSql & "  ,1 AS [計算対象区分]"
    Else
        xSql = xSql & "  ,2 AS [計算対象区分]"
    End If
    xSql = xSql & " FROM [G_在庫F] WITH(NOLOCK) "

    '★参考★ INNER JOIN：afInsertWork_MeisaiSearch_TenpoBumon の登録予定データ
    xSql = xSql & " INNER JOIN ("

    If apintShoriMode = P_CON_SHORI_MODE_ZAIKOKAITEN Then
        '在庫回転期間検索実行時
        xarrTenpoBumonTbl = Split(apstrTargetTenpoBumonList, ",")
 
         If apintKijunTenpo <> 0 Then
            
            xSql = xSql & "  SELECT DISTINCT"
            xSql = xSql & "    [M_店舗].[企業CD] "
            xSql = xSql & "  , [M_店舗].[店舗CD] "
            If apintKijunBumon > 0 Then
                xSql = xSql & ", [M_部門].[部門CD]"
            Else
                xSql = xSql & ", 0 AS 部門CD"
            End If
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
            If apintKijunTenpo <> 0 Then
                xSql = xSql & " UNION "
            End If
            xSql = xSql & "SELECT DISTINCT"
            xSql = xSql & "  [M_店舗].[企業CD]"
            xSql = xSql & ", [M_店舗].[店舗CD]"
            xSql = xSql & ", 0 AS 部門CD"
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
            
        End If

        If apstrTargetTenpoBumonList <> "" Then
            If xTemp <> "" Or apintKijunTenpo <> 0 Then
                xSql = xSql & " UNION "
            End If
            xSql = xSql & "SELECT DISTINCT"
            xSql = xSql & "  [M_部門].[企業CD]"
            xSql = xSql & ", [M_店舗].[店舗CD]"
            xSql = xSql & ", [M_部門].[部門CD]"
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

        End If

    Else

        'WTG_在庫照会_店舗部門登録(ロス率、入出庫一覧)
        xSql = xSql & "SELECT DISTINCT"
        xSql = xSql & "  [TMP_在庫情報].[企業CD]"
        xSql = xSql & ", [TMP_在庫情報].[店舗CD]"
        xSql = xSql & ", [TMP_在庫情報].[部門CD]"
        xSql = xSql & "  FROM [G_在庫F] AS TMP_在庫情報 WITH (NOLOCK)"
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

    End If

    xSql = xSql & " ) AS 在庫照会_店舗部門"
    xSql = xSql & "   ON 在庫照会_店舗部門.[企業CD] = [G_在庫F].[企業CD]"
    xSql = xSql & "  AND 在庫照会_店舗部門.[店舗CD] = [G_在庫F].[店舗CD]"
    xSql = xSql & "  AND 在庫照会_店舗部門.[部門CD] = [G_在庫F].[部門CD]"


    '★参考★ INNER JOIN：afInsertWork_MeisaiSearch_Shokuzai の登録予定データ
    xSql = xSql & " INNER JOIN ("

    xSql = xSql & "   SELECT DISTINCT"
    xSql = xSql & "     TMP_在庫情報.[企業CD]"
    xSql = xSql & "   , TMP_在庫情報.[企業食材CD]"
    xSql = xSql & "     FROM [G_在庫F] AS TMP_在庫情報 WITH(NOLOCK)"
    If (apintShoriMode = P_CON_SHORI_MODE_ZAIKOKAITEN) And (apintKijunTenpo <> 0) Then
        '在庫回転期間 かつ 基準店舗が選択されている場合 ⇒ 基準店舗で利用可能な食材のみを抽出
        Set xObjArgument = New Argument_TenpoShiyoShokuzai
        xObjArgument.Select_KigyoItem = True
        xObjArgument.Select_ShiiresakiItem = True
        xTenpoCd = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", aplngSelKigyoCd, apintKijunTenpo, apblnConst_DebugMode)
        
        xSql = xSql & "  INNER JOIN (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument)
        xSql = xSql & "      ) AS SHYOKUZAI"
        xSql = xSql & "     ON SHYOKUZAI.企業CD = TMP_在庫情報.[企業CD]"
        xSql = xSql & "    AND SHYOKUZAI.店舗CD = ?"
        xSql = xSql & "    AND SHYOKUZAI.企業食材CD = TMP_在庫情報.[企業食材CD]"
        xSql = xSql & "    AND SHYOKUZAI.開始日 <= ?"
        xSql = xSql & "    AND SHYOKUZAI.終了日 > ?"
        xSql = xSql & "    AND SHYOKUZAI.取扱終了日_在庫 >= ?"
        Call xParameterList.AddNumeric(xTenpoCd, 4, 0)          '店舗CD, numeric(4,0)
        Call xParameterList.AddVarchar(apdateKijun, 10)         '基準日, varchar(10)
        Call xParameterList.AddVarchar(apdateKijun, 10)         '基準日, varchar(10)
        Call xParameterList.AddVarchar(apdateKijun, 10)         '基準日, varchar(10)
    End If
    xSql = xSql & "   INNER JOIN M_企業食材 WITH (NOLOCK)"
    xSql = xSql & "      ON [M_企業食材].[企業CD] = TMP_在庫情報.[企業CD]"
    xSql = xSql & "     AND [M_企業食材].[企業食材CD] = TMP_在庫情報.[企業食材CD]"
    xSql = xSql & "   WHERE TMP_在庫情報.[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngSelKigyoCd, 8, 0)         '企業CD, numeric(8,0)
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

    xSql = xSql & " ) AS 在庫照会_食材"
    xSql = xSql & "   ON 在庫照会_食材.[企業CD]     = [G_在庫F].[企業CD]"
    xSql = xSql & "  AND 在庫照会_食材.[企業食材CD] = [G_在庫F].[企業食材CD]"

    'WHERE句
    xSql = xSql & " WHERE [G_在庫F].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngSelKigyoCd, 8, 0)   '企業CD, numeric(8,0)
    '動きがあるデータのみ登録
    If apstrShimeNextNengetsu >= apstrGatsudoDateFrom Then
        xSql = xSql & "   AND (   [G_在庫F].前月末棚卸数 <> 0"
        xSql = xSql & "        OR [G_在庫F].当月仕入入庫数 <> 0"
        xSql = xSql & "        OR [G_在庫F].当月本部移動入庫数 <> 0"
        xSql = xSql & "        OR [G_在庫F].当月移動入庫数 <> 0"
        xSql = xSql & "        OR [G_在庫F].当月生産入庫数 <> 0"
        xSql = xSql & "        OR [G_在庫F].当月移動出庫数 <> 0"
        xSql = xSql & "        OR [G_在庫F].当月売上出庫数 <> 0"
        xSql = xSql & "        OR [G_在庫F].当月入力出庫数 <> 0"
        xSql = xSql & "        OR [G_在庫F].当月ﾒﾆｭｰ廃棄数 <> 0"
        xSql = xSql & "        OR [G_在庫F].当月食材廃棄数 <> 0"
        xSql = xSql & "        OR [G_在庫F].当月棚卸出庫数 <> 0"
        xSql = xSql & "        OR [G_在庫F].当月生産出庫数 <> 0"
        xSql = xSql & "       )"
    Else
        xSql = xSql & "   AND (  ([G_在庫F].前月末棚卸数 "
        xSql = xSql & "           + [G_在庫F].当月仕入入庫数 "
        xSql = xSql & "           + [G_在庫F].当月本部移動入庫数 "
        xSql = xSql & "           + [G_在庫F].当月移動入庫数 "
        xSql = xSql & "           + [G_在庫F].当月生産入庫数 "
        xSql = xSql & "           + [G_在庫F].当月移動出庫数 "
        xSql = xSql & "           + [G_在庫F].当月売上出庫数 "
        xSql = xSql & "           + [G_在庫F].当月入力出庫数 "
        xSql = xSql & "           + [G_在庫F].当月ﾒﾆｭｰ廃棄数 "
        xSql = xSql & "           + [G_在庫F].当月食材廃棄数 "
        xSql = xSql & "           + [G_在庫F].当月棚卸出庫数 "
        xSql = xSql & "           + [G_在庫F].当月生産出庫数 ) <> 0"
        xSql = xSql & "        OR [G_在庫F].翌月仕入入庫数 <> 0"
        xSql = xSql & "        OR [G_在庫F].翌月本部移動入庫数 <> 0"
        xSql = xSql & "        OR [G_在庫F].翌月移動入庫数 <> 0"
        xSql = xSql & "        OR [G_在庫F].翌月生産入庫数 <> 0"
        xSql = xSql & "        OR [G_在庫F].翌月移動出庫数 <> 0"
        xSql = xSql & "        OR [G_在庫F].翌月売上出庫数 <> 0"
        xSql = xSql & "        OR [G_在庫F].翌月入力出庫数 <> 0"
        xSql = xSql & "        OR [G_在庫F].翌月ﾒﾆｭｰ廃棄数 <> 0"
        xSql = xSql & "        OR [G_在庫F].翌月食材廃棄数 <> 0"
        xSql = xSql & "        OR [G_在庫F].翌月棚卸出庫数 <> 0"
        xSql = xSql & "        OR [G_在庫F].翌月生産出庫数 <> 0"
        xSql = xSql & "       )"
    End If

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_ZaikoTankaWorkData_Jisseki(ajax_kick_zaikoTankaBatch.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rWorkCount = xDBResult.RecordCnt
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afInsertWork_ZaikoTankaWorkData_Jisseki = True

End Function


Function afDeleteWBatchExecutionProgress()
'************************************************************************
'*  関数名      : Function afDeleteWBatchExecutionProgress()
'*  機能概要    : [W_バッチ実行経過]事前削除処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWBatchExecutionProgress = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [W_バッチ実行経過]"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    Call xParameterList.AddVarchar(apstrExeKickDateTime, 26)    '作成日時, varchar(26)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID, varchar(60)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWBatchExecutionProgress(ajax_kick_zaikoTankaBatch.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    afDeleteWBatchExecutionProgress = True

End Function


Function afInsertWBatchExecutionProgress()
'************************************************************************
'*  関数名      : Function afInsertWBatchExecutionProgress()
'*  機能概要    : [W_バッチ実行経過]登録処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWBatchExecutionProgress = False

    ' ワーク事前削除
    If Not afDeleteWBatchExecutionProgress() Then
        Exit Function
    End If

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [W_バッチ実行経過] ("
    xSql = xSql & "  [作成日時]"
    xSql = xSql & " ,[AspitId]"
    xSql = xSql & " ,[実行ユーザID]"
    xSql = xSql & " ,[ログオン利用者区分]"
    xSql = xSql & " ,[作業ユーザ企業CD]"
    xSql = xSql & " ,[作業ユーザ店舗CD]"
    xSql = xSql & ") VALUES ( "
    xSql = xSql & "   ? "
    Call xParameterList.AddVarchar(apstrExeKickDateTime, 26)    '作成日時, varchar(26)
    xSql = xSql & " , ? "
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID, varchar(60)
    xSql = xSql & " , ? "
    Call xParameterList.AddVarchar(SESSION("LogonId"), 8)       '実行ユーザID, varchar(8)
    xSql = xSql & " , ? "
    Call xParameterList.AddNumeric(SESSION("ComType"), 1, 0)    'ログオン利用者区分, numeric(1,0)
    xSql = xSql & " , ? "
    Call xParameterList.AddNumeric(SESSION("WK_ComCD"), 8, 0)   '作業ユーザ企業CD, numeric(8,0)
    xSql = xSql & " , ? "
    Call xParameterList.AddNumeric(SESSION("WK_BrcCD"), 4, 0)   '作業ユーザ店舗CD, numeric(4,0)
    xSql = xSql & " )"
        
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWBatchExecutionProgress(ajax_kick_zaikoTankaBatch.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afInsertWBatchExecutionProgress = True

End Function


Function afGetShoriStatus()
'************************************************************************
'*  関数名      : Function afGetShoriStatus()
'*  機能概要    : W_バッチ実行経過の[処理ステータス]を取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xlngShoriStatus
    
    afGetShoriStatus = False

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT 処理ステータス "
    xSql = xSql & " FROM [W_バッチ実行経過] WITH(NOLOCK)"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & "   AND [AspitId] = ?"
    Call xParameterList.AddVarchar(apstrExeKickDateTime, 26)    '作成日時, varchar(26)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID , varchar(60)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetShoriStatus(ajax_kick_zaikoTankaBatch.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '[バッチ処理進捗率]よりメッセージの判断を行う
        xlngShoriStatus = CLng(xDBResult.FirstData)
        If xlngShoriStatus < 100 Then
            apintResultCode = P_CON_RESULT_CODE_BATCH_PROCESSING_WAIT
        ElseIf xlngShoriStatus = 100 Then
            apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afGetShoriStatus = True
    
End Function


Function afKickZaikoTankaBatch()
'************************************************************************
'*  関数名      : Sub afKickZaikoTankaBatch()
'*  機能概要    : 在庫単価計算共通バッチ起動処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xExe        '実行するバッチコマンドのフルパス＋引数
    Dim xWshShell   'WScript.Shellオブジェクト
    
    afKickZaikoTankaBatch = False

    'ZaikoTanka_Batch.exe (作成日時) (AspitId)
    xExe = ""
    xExe = xExe & SERVER_EXEPATH & "\BATCH\ZaikoTanka_Batch\ZaikoTanka_Batch.exe"
    xExe = xExe & " """ & apstrExeKickDateTime & """"
    xExe = xExe & " """ & SESSION("AspitID") & """"
    If agblnDebugMode Then
        Call csWriteDebugLog("afKickZaikoTankaBatch(ajax_kick_zaikoTankaBatch.asp)", "xExe=" & xExe)
    End If
    
On Error Resume Next 'Require For ExecuteBatch : バッチ起動の為に必要
    
    'EXE実行
    Set xWshShell = Server.CreateObject("WScript.Shell")
    xWshShell.Run xExe
    Set xWshShell = Nothing
    If err <> 0 Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Call csWriteErrorLog("afKickZaikoTankaBatch(ajax_kick_zaikoTankaBatch.asp)", "バッチ起動エラー:" & err.Description)
        Exit Function
    End If

On Error GoTo 0

    afKickZaikoTankaBatch = True

End Function 


Sub asCreateJSON()
'************************************************************************
'*  関数名      : Sub asCreateJSON()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xMessage
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL , P_CON_RESULT_CODE_BATCH_PROCESSING_WAIT
        xMessage = ""
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"データの取得に失敗しました。<br>再度実行してください。<br>問題が解決しない場合は、お手数ですがアスピットまでお問い合わせください。"
        xMessage = MSG_ERR057
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "intResultCode"      : <% cwStr(apintResultCode) %>
,"strResultMessage"   : "<% Response.Write xMessage %>"
,"strExeKickDateTime" : "<% cwStr(apstrExeKickDateTime) %>"
}
<%
End Sub
%>